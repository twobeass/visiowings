"""Document Manager for handling multiple Visio documents and stencils

Supports:
- Main drawing files (.vsdx, .vsdm)
- Stencil files (.vssm, .vssx)
- Template files (.vstm, .vstx)

Auto-detects all open documents and organizes VBA code by document.
"""

import re
import threading
from pathlib import Path

import pythoncom
import win32com.client

from ._retry import retry_with_backoff
from .exceptions import VisioNotRunningError

# Seconds to wait for a graceful ``Application.Quit()`` before giving up.
_DEFAULT_QUIT_TIMEOUT = 10.0

# COM "server is busy" HRESULTs. Visio raises these for a few seconds right
# after launch / while it processes document-load events; the call should
# simply be retried rather than treated as a hard failure.
_RPC_E_CALL_REJECTED = -2147418111  # 0x80010001
_RPC_E_SERVERCALL_RETRYLATER = -2147417843  # 0x8001010A


def _com_hresult(exc):
    """Best-effort extraction of the HRESULT from a pythoncom.com_error."""
    hresult = getattr(exc, "hresult", None)
    if hresult is not None:
        return hresult
    args = getattr(exc, "args", None)
    if args:
        return args[0]
    return None


def _is_transient_com_error(exc):
    """True if the COM error means "Visio is busy, retry" rather than "gone"."""
    return _com_hresult(exc) in (_RPC_E_CALL_REJECTED, _RPC_E_SERVERCALL_RETRYLATER)


def _safe_quit(app, timeout=_DEFAULT_QUIT_TIMEOUT):
    """Close a Visio Application via ``Quit()`` without ever hanging or killing.

    Visio refuses to quit — and may pop a modal "you can't quit Visio now"
    dialog that blocks the COM call indefinitely — when its VBA project is in
    break/run mode. We therefore run ``Quit()`` on a daemon thread and give up
    after ``timeout`` seconds. We never force-kill the process: if the quit does
    not complete, Visio is simply left running for the user.

    The connected ``app`` reference is marshalled for the caller's STA thread
    and cannot legally be called from the worker (``RPC_E_WRONG_THREAD``), so
    the worker re-attaches to the running Visio via ``GetActiveObject`` and
    quits that thread-local proxy. visiowings only ever attaches to the single
    active instance, so this targets the same Visio we connected to.

    Returns True if ``Quit()`` completed cleanly, False if it timed out or
    raised (e.g. break-mode refusal, an unsaved-changes prompt, or no instance).
    """
    if app is None:
        return True
    result = {"ok": False}

    def _worker():
        # The worker runs in its own thread, so initialise COM for it before
        # touching any (STA-owned) COM object.
        try:
            pythoncom.CoInitialize()
        except pythoncom.com_error:
            pass
        try:
            # Re-attach on this thread: the caller's `app` was marshalled for a
            # different apartment and would raise RPC_E_WRONG_THREAD here.
            local = win32com.client.GetActiveObject("Visio.Application")
            local.Quit()
            result["ok"] = True
        except Exception:
            result["ok"] = False

    worker = threading.Thread(target=_worker, name="visiowings-visio-quit", daemon=True)
    worker.start()
    worker.join(timeout)
    return result["ok"] and not worker.is_alive()


class VisioDocumentType:
    """Visio document type constants"""

    DRAWING = 1  # visTypeDrawing
    STENCIL = 2  # visTypeStencil
    TEMPLATE = 3  # visTypeTemplate


def sanitize_document_name(name):
    """Sanitize document name for use as folder name"""
    # Use full name first to avoid path splitting issues on special chars
    # Remove extension manually or use Path if safe
    # On Windows paths, special chars like | or ? are invalid in filenames anyway,
    # but if we get a raw string, we should handle it robustly.

    # Just strip extension first
    if "." in name:
        name = name.rsplit(".", 1)[0]

    # Replace invalid characters with underscore
    name = re.sub(r'[<>:"/\\|?*]', "_", name)

    # Remove spaces
    name = name.replace(" ", "_").lower()

    # Remove consecutive underscores
    name = re.sub(r"_+", "_", name)

    # Remove leading/trailing underscores
    name = name.strip("_")

    return name or "document"


class VisioDocumentInfo:
    """Information about a Visio document"""

    def __init__(self, doc, debug=False):
        self.doc = doc
        self.debug = debug
        self.name = doc.Name
        self.full_name = doc.FullName
        self.type = doc.Type
        # Set to True when the VBA object model could not be read because Visio
        # blocked programmatic access (Trust Center), as opposed to the document
        # genuinely containing no VBA.
        self.vba_access_blocked = False
        self.has_vba = self._check_has_vba()
        self.folder_name = sanitize_document_name(self.name)

    def _check_has_vba(self):
        """Check if document has VBA code"""
        try:
            vb_project = self.doc.VBProject
            if vb_project and vb_project.VBComponents.Count > 0:
                return True
        except AttributeError as e:
            # VBProject is not exposed at all for this document type.
            if self.debug:
                print(f"[DEBUG] No VBProject for {self.name}: {type(e).__name__}: {e}")
        except pythoncom.com_error as e:
            # A COM error (rather than a clean Count == 0) almost always means
            # the VBA object model is locked: Trust Center → "Trust access to
            # the VBA project object model" is disabled. Flag it so the manager
            # can give an actionable hint instead of a misleading "no VBA".
            self.vba_access_blocked = True
            if self.debug:
                print(f"[DEBUG] VBProject access blocked for {self.name}: {e}")
        return False

    def get_type_name(self):
        """Get human-readable document type name"""
        type_names = {
            VisioDocumentType.DRAWING: "Drawing",
            VisioDocumentType.STENCIL: "Stencil",
            VisioDocumentType.TEMPLATE: "Template",
        }
        return type_names.get(self.type, "Unknown")

    def __repr__(self):
        return f"VisioDocumentInfo(name='{self.name}', type={self.get_type_name()}, has_vba={self.has_vba})"


class VisioDocumentManager:
    """Manages multiple Visio documents and stencils"""

    def __init__(self, main_file_path, debug=False):
        self.main_file_path = Path(main_file_path)
        self.debug = debug
        self.visio_app = None
        self.main_doc = None
        self.documents = []  # List of VisioDocumentInfo
        # Set during discovery when at least one open document blocked VBA
        # object-model access (Trust Center), so callers can hint the user.
        self.vba_access_blocked = False

    @retry_with_backoff(
        exceptions=(pythoncom.com_error,),
        max_attempts=4,
        initial_delay=0.3,
        max_delay=4.0,
    )
    def _documents_snapshot(self):
        """Return a list snapshot of the open documents, retrying while busy.

        Visio commonly rejects calls with RPC_E_CALL_REJECTED for a few seconds
        after a document opens (load events still firing). Iterating the live
        ``Documents`` collection unguarded would abort the command on such a
        transient rejection; the retry decorator rides it out and only raises
        COMConnectionError once attempts are exhausted. Returning a Python list
        also lets callers reuse the snapshot without re-hitting COM.
        """
        assert self.visio_app is not None  # connect_to_visio guarantees this
        return list(self.visio_app.Documents)

    @retry_with_backoff(
        exceptions=(pythoncom.com_error,),
        max_attempts=4,
        initial_delay=0.3,
        max_delay=4.0,
    )
    def _dispatch_visio(self):
        """Attach to the user's running Visio and verify the instance is usable.

        We use ``GetActiveObject`` rather than ``Dispatch`` so visiowings never
        launches Visio itself — it attaches to the instance the user already has
        open. Three real-world failure modes are handled explicitly:

        - **Busy server** (``RPC_E_CALL_REJECTED`` / ``RPC_E_SERVERCALL_RETRYLATER``):
          Visio rejects calls for a few seconds after launch / while loading
          documents. These are re-raised so the ``retry_with_backoff`` decorator
          retries; once attempts are exhausted it raises ``COMConnectionError``.
        - **No running instance**: ``GetActiveObject`` raises when no Visio is
          registered in the ROT. We surface an actionable ``VisioNotRunningError``
          ("open Visio first") instead of silently spawning a headless instance.
        - **Unreachable attach**: a background / UWP-protected Visio can answer
          the attach but raise from its ``Documents`` collection. We probe it
          immediately and surface ``VisioNotRunningError`` rather than letting the
          opaque COM error bubble up later.
        """
        try:
            app = win32com.client.GetActiveObject("Visio.Application")
        except pythoncom.com_error as e:
            if _is_transient_com_error(e):
                raise  # let the decorator retry
            raise VisioNotRunningError(
                "Visio is not running, or no Visio document is open. "
                "Open your document in Visio first, then re-run the command."
            ) from e
        try:
            # Force a real cross-process call so a dead/zombie attach fails here.
            _ = app.Documents.Count
        except pythoncom.com_error as e:
            if _is_transient_com_error(e):
                raise  # let the decorator retry
            raise VisioNotRunningError(
                "A Visio process is running but is not reachable for automation "
                "(possibly a background or UWP-protected instance). Close hidden "
                "Visio instances, reopen your document, then retry."
            ) from e
        return app

    def quit_visio(self):
        """Cleanly close the connected Visio application (opt-in; never kills).

        Used by the one-shot commands when ``--quit`` is passed. Returns True on
        a clean quit, False if Visio refused or timed out (in which case it is
        left running). A no-op returning True when nothing is connected.
        """
        app = self.visio_app
        if app is None:
            return True
        self.visio_app = None
        self.main_doc = None
        return _safe_quit(app)

    def connect_to_visio(self):
        """Connect to Visio and discover all open documents"""
        # Ensure COM is initialized in this thread.
        # CoInitialize raises com_error if the apartment is already set
        # to a conflicting threading model (RPC_E_CHANGED_MODE); that's
        # fine - it just means somebody initialised it ahead of us.
        try:
            pythoncom.CoInitialize()
            if self.debug:
                print("[DEBUG] COM initialized in document_manager")
        except pythoncom.com_error as e:
            if self.debug:
                print(f"[DEBUG] COM already initialized in document_manager ({e})")

        # Connection failures surface as typed VisiowingsError subclasses
        # (VisioNotRunningError / COMConnectionError); the CLI catches those at
        # the top level and prints an actionable message.
        self.visio_app = self._dispatch_visio()

        # Find main document
        main_doc_found = False
        main_file_name = self.main_file_path.name.lower()

        # Snapshot the open documents once (retries through Visio "busy"
        # rejections) and reuse it for matching + diagnostics.
        open_documents = self._documents_snapshot()

        # Debug: Show all open documents
        if self.debug:
            print(f"[DEBUG] Looking for: {self.main_file_path!s}")
            print(f"[DEBUG] Filename: {main_file_name}")
            print("[DEBUG] Open documents in Visio:")

        for doc in open_documents:
            doc_full_path = doc.FullName.lower()
            doc_name = Path(doc_full_path).name.lower()

            if self.debug:
                print(f"[DEBUG]   - {doc.Name}")
                print(f"[DEBUG]     Path: {doc_full_path}")

            # Strategy 1: Exact path match
            if doc_full_path == str(self.main_file_path).lower():
                self.main_doc = doc
                main_doc_found = True
                if self.debug:
                    print("[DEBUG]     ✓ MATCHED (exact path)")
                break

            # Strategy 2: Filename match (for OneDrive, SharePoint, etc.)
            if doc_name == main_file_name:
                self.main_doc = doc
                main_doc_found = True
                if self.debug:
                    print("[DEBUG]     ✓ MATCHED (by filename)")
                    print("[DEBUG]     Note: Using filename match because paths differ")
                    print(f"[DEBUG]     Expected: {self.main_file_path!s}")
                    print(f"[DEBUG]     Actual:   {doc_full_path}")
                break

        if not main_doc_found:
            print(f"⚠️  Document not found: {self.main_file_path.name}")
            print("\n   Open documents in Visio:")
            for doc in open_documents:
                print(f"     - {doc.Name}")
            print("\n   Tip: Make sure the document is open in Visio")
            return False

        # Discover all open documents
        self._discover_documents()

        if self.debug:
            print(f"[DEBUG] Documents found: {len(self.documents)}")
            for doc_info in self.documents:
                print(f"[DEBUG]   - {doc_info}")

        return True

    def _discover_documents(self):
        """Discover all open documents with VBA code"""
        self.documents = []
        self.vba_access_blocked = False

        try:
            for doc in self._documents_snapshot():
                doc_info = VisioDocumentInfo(doc, debug=self.debug)

                if doc_info.vba_access_blocked:
                    self.vba_access_blocked = True

                # Only include documents with VBA code
                if doc_info.has_vba:
                    self.documents.append(doc_info)

                    if self.debug:
                        print(f"[DEBUG] VBA found in: {doc_info.name} ({doc_info.get_type_name()})")

        except Exception as e:
            if self.debug:
                print(f"[DEBUG] Error during document discovery: {e}")

    def get_main_document(self):
        """Get main document info"""
        for doc_info in self.documents:
            if doc_info.doc == self.main_doc:
                return doc_info
        return None

    def get_stencils(self):
        """Get all stencil documents"""
        return [d for d in self.documents if d.type == VisioDocumentType.STENCIL]

    def get_all_documents_with_vba(self):
        """Get all documents that contain VBA code"""
        return self.documents

    def is_multi_document(self):
        """Check if multiple documents with VBA are open"""
        return len(self.documents) > 1

    def print_summary(self):
        """Print summary of discovered documents"""
        if not self.documents:
            print("⚠️  No documents with VBA code found")
            if self.vba_access_blocked:
                print(
                    "   Note: Visio blocked programmatic access to the VBA project.\n"
                    "   Enable it via: File → Options → Trust Center → Trust Center\n"
                    "   Settings → Macro Settings → 'Trust access to the VBA project\n"
                    "   object model', then re-run."
                )
            return

        print(f"\n📚 Documents with VBA found: {len(self.documents)}")

        main_doc_info = self.get_main_document()
        if main_doc_info:
            print(f"   📄 Main document: {main_doc_info.name} ({main_doc_info.get_type_name()})")

        stencils = self.get_stencils()
        if stencils:
            print(f"   📋 Stencils: {len(stencils)}")
            for stencil in stencils:
                print(f"      - {stencil.name}")

        print()

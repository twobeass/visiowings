"""Internal helpers in visiowings.document_manager.

Covers ``sanitize_document_name`` (pure function) and ``VisioDocumentInfo``
construction against the spec-based fakes from ``tests/_visio_mocks.py``.
"""

from __future__ import annotations

import time

import pytest
import pythoncom
import win32com.client

from tests._visio_mocks import (
    FakeVBComponent,
    FakeVisioDocument,
    VBComponentType,
    make_visio_app,
)
from visiowings.document_manager import (
    _RPC_E_CALL_REJECTED,
    _RPC_E_SERVERCALL_RETRYLATER,
    VisioDocumentInfo,
    VisioDocumentManager,
    VisioDocumentType,
    _com_hresult,
    _is_transient_com_error,
    _safe_quit,
    sanitize_document_name,
)
from visiowings.exceptions import COMConnectionError, VisioNotRunningError

# A non-transient COM error: MK_E_UNAVAILABLE (operation unavailable).
_MK_E_UNAVAILABLE = -2147221021


# --------------------------------------------------------------------------- #
# sanitize_document_name
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize(
    "raw,expected",
    [
        ("Drawing1.vsdm", "drawing1"),
        ("My Drawing.vsdx", "my_drawing"),
        ("Test Drawing", "test_drawing"),
        ("UPPER.vsdm", "upper"),
        # Only the last `.<ext>` is stripped; intermediate dots are preserved.
        ("file.with.dots.vsdm", "file.with.dots"),
        ("Multi   Spaces.vsdm", "multi_spaces"),
        ("Bad/Path?.vsdm", "bad_path"),
        ("trim___underscores___.vsdm", "trim_underscores"),
        # Edge cases that fall through to the "document" sentinel
        ("", "document"),
        (".", "document"),  # rsplit eats the last "."
        ("/\\?*<>", "document"),  # all chars become "_" then get stripped
        ("a", "a"),
        ("a.b", "a"),
    ],
)
def test_sanitize_document_name(raw, expected):
    assert sanitize_document_name(raw) == expected


def test_sanitize_collapses_consecutive_underscores():
    assert sanitize_document_name("a___b") == "a_b"


def test_sanitize_strips_leading_and_trailing_underscores():
    assert sanitize_document_name("___abc___.vsdm") == "abc"


def test_sanitize_lowercases_unicode():
    # Visio docs from non-ASCII locales should still produce a usable folder
    # name. The function delegates to ``str.lower``, so the result keeps the
    # underlying characters lowercased.
    assert sanitize_document_name("ÄÖÜ.vsdm") == "äöü"


# --------------------------------------------------------------------------- #
# VisioDocumentInfo
# --------------------------------------------------------------------------- #
class TestVisioDocumentInfo:
    def test_basic_attributes_from_fake_doc(self):
        doc = FakeVisioDocument(
            name="Drawing1.vsdm",
            full_name="C:\\Docs\\Drawing1.vsdm",
            doc_type=VisioDocumentType.DRAWING,
            components=[
                FakeVBComponent("Module1", VBComponentType.STD_MODULE, "Sub Foo()\nEnd Sub")
            ],
        )
        info = VisioDocumentInfo(doc)
        assert info.name == "Drawing1.vsdm"
        assert info.full_name == "C:\\Docs\\Drawing1.vsdm"
        assert info.type == VisioDocumentType.DRAWING
        assert info.has_vba is True
        assert info.folder_name == "drawing1"

    def test_has_vba_false_when_no_components(self):
        doc = FakeVisioDocument(name="Empty.vsdm", full_name="C:\\Empty.vsdm", components=[])
        info = VisioDocumentInfo(doc)
        assert info.has_vba is False

    def test_has_vba_false_when_vbproject_missing(self):
        doc = FakeVisioDocument(name="NoVBA.vsdx", full_name="C:\\NoVBA.vsdx", has_vba=False)
        info = VisioDocumentInfo(doc)
        assert info.has_vba is False

    def test_get_type_name_drawing(self):
        doc = FakeVisioDocument(name="d.vsdm", doc_type=VisioDocumentType.DRAWING)
        info = VisioDocumentInfo(doc)
        assert info.get_type_name() == "Drawing"

    def test_get_type_name_stencil(self):
        doc = FakeVisioDocument(
            name="s.vssm",
            doc_type=VisioDocumentType.STENCIL,
            components=[FakeVBComponent("Helpers", text="Sub H()\nEnd Sub")],
        )
        info = VisioDocumentInfo(doc)
        assert info.get_type_name() == "Stencil"

    def test_get_type_name_unknown(self):
        doc = FakeVisioDocument(name="x.tmp", doc_type=999, components=[FakeVBComponent("M")])
        info = VisioDocumentInfo(doc)
        assert info.get_type_name() == "Unknown"

    def test_repr_includes_key_attributes(self):
        doc = FakeVisioDocument(
            name="Drawing1.vsdm",
            components=[FakeVBComponent("M")],
        )
        info = VisioDocumentInfo(doc)
        rendered = repr(info)
        assert "Drawing1.vsdm" in rendered
        assert "Drawing" in rendered
        assert "True" in rendered


# --------------------------------------------------------------------------- #
# COM error classification helpers
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize(
    "hresult,expected",
    [
        (_RPC_E_CALL_REJECTED, True),
        (_RPC_E_SERVERCALL_RETRYLATER, True),
        (_MK_E_UNAVAILABLE, False),
        (0, False),
    ],
)
def test_is_transient_com_error(hresult, expected):
    assert _is_transient_com_error(pythoncom.com_error(hresult)) is expected


def test_com_hresult_prefers_attribute():
    assert _com_hresult(pythoncom.com_error(_RPC_E_CALL_REJECTED)) == _RPC_E_CALL_REJECTED


def test_com_hresult_falls_back_to_args():
    # A bare exception with no .hresult attribute still yields its first arg.
    assert _com_hresult(Exception(123, "boom")) == 123


def test_com_hresult_none_when_no_info():
    assert _com_hresult(Exception()) is None


# --------------------------------------------------------------------------- #
# _dispatch_visio — attach to the user's Visio (never launches; retry on busy,
# probe for zombie instances)
# --------------------------------------------------------------------------- #
@pytest.fixture
def no_sleep(monkeypatch):
    """Make retry_with_backoff's backoff instant."""
    monkeypatch.setattr("visiowings._retry.time.sleep", lambda *_: None)


def _manager():
    return VisioDocumentManager("C:\\Docs\\Drawing1.vsdm")


def test_dispatch_visio_retries_on_busy_then_succeeds(monkeypatch, no_sleep):
    app = make_visio_app(FakeVisioDocument(name="Drawing1.vsdm"))
    calls = {"n": 0}

    def fake_attach(progid):
        calls["n"] += 1
        if calls["n"] < 3:
            raise pythoncom.com_error(_RPC_E_CALL_REJECTED)
        return app

    monkeypatch.setattr(win32com.client, "GetActiveObject", fake_attach)
    assert _manager()._dispatch_visio() is app
    assert calls["n"] == 3


def test_dispatch_visio_retries_on_transient_probe(monkeypatch, no_sleep):
    good = make_visio_app(FakeVisioDocument(name="Drawing1.vsdm"))
    probes = {"n": 0}

    class _Flaky:
        @property
        def Documents(self):
            probes["n"] += 1
            if probes["n"] == 1:
                raise pythoncom.com_error(_RPC_E_SERVERCALL_RETRYLATER)
            return good.Documents

    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda progid: _Flaky())
    result = _manager()._dispatch_visio()
    assert result is not None
    assert probes["n"] == 2  # first probe rejected, retried, second succeeded


def test_dispatch_visio_exhausts_to_com_connection_error(monkeypatch, no_sleep):
    def always_busy(progid):
        raise pythoncom.com_error(_RPC_E_SERVERCALL_RETRYLATER)

    monkeypatch.setattr(win32com.client, "GetActiveObject", always_busy)
    with pytest.raises(COMConnectionError):
        _manager()._dispatch_visio()


def test_dispatch_visio_not_running_raises_not_running(monkeypatch, no_sleep):
    # GetActiveObject raises when no Visio is registered: visiowings must NOT
    # spawn one — it surfaces an actionable "open Visio first" error.
    def nothing_registered(progid):
        raise pythoncom.com_error(_MK_E_UNAVAILABLE)

    monkeypatch.setattr(win32com.client, "GetActiveObject", nothing_registered)
    with pytest.raises(VisioNotRunningError):
        _manager()._dispatch_visio()


def test_dispatch_visio_zombie_attach_raises_not_running(monkeypatch, no_sleep):
    class _Zombie:
        @property
        def Documents(self):
            raise pythoncom.com_error(_MK_E_UNAVAILABLE)

    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda progid: _Zombie())
    with pytest.raises(VisioNotRunningError):
        _manager()._dispatch_visio()


# --------------------------------------------------------------------------- #
# _safe_quit / quit_visio — graceful close, never force-kills
# --------------------------------------------------------------------------- #
class _QuitApp:
    def __init__(self, behaviour="ok", delay=0.0):
        self.behaviour = behaviour
        self.delay = delay
        self.quit_called = False

    def Quit(self):
        self.quit_called = True
        if self.delay:
            time.sleep(self.delay)
        if self.behaviour == "raise":
            raise pythoncom.com_error(_MK_E_UNAVAILABLE)


def test_safe_quit_returns_true_on_clean_quit(monkeypatch):
    # The worker re-attaches via GetActiveObject (the passed ref is bound to
    # another apartment), so that is what we stub.
    app = _QuitApp("ok")
    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda progid: app)
    assert _safe_quit(object()) is True
    assert app.quit_called is True


def test_safe_quit_returns_false_when_quit_raises(monkeypatch):
    app = _QuitApp("raise")
    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda progid: app)
    assert _safe_quit(object()) is False


def test_safe_quit_returns_false_on_timeout(monkeypatch):
    app = _QuitApp("ok", delay=5.0)
    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda progid: app)
    assert _safe_quit(object(), timeout=0.1) is False


def test_safe_quit_returns_false_when_reattach_fails(monkeypatch):
    def gone(progid):
        raise pythoncom.com_error(_MK_E_UNAVAILABLE)

    monkeypatch.setattr(win32com.client, "GetActiveObject", gone)
    assert _safe_quit(object()) is False


def test_safe_quit_noop_when_app_is_none():
    assert _safe_quit(None) is True


def test_quit_visio_noop_when_not_connected():
    mgr = _manager()
    assert mgr.visio_app is None
    assert mgr.quit_visio() is True


def test_quit_visio_closes_connected_app_and_clears_state(monkeypatch):
    mgr = _manager()
    app = _QuitApp("ok")
    mgr.visio_app = object()  # marshalled ref; worker re-attaches below
    mgr.main_doc = object()
    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda progid: app)
    assert mgr.quit_visio() is True
    assert app.quit_called is True
    assert mgr.visio_app is None
    assert mgr.main_doc is None


# --------------------------------------------------------------------------- #
# _documents_snapshot — retry the Documents enumeration while Visio is busy
# --------------------------------------------------------------------------- #
def test_documents_snapshot_retries_on_busy_then_returns_list(no_sleep):
    good = make_visio_app(
        FakeVisioDocument(name="A.vsdm"), FakeVisioDocument(name="B.vsdm")
    )
    calls = {"n": 0}

    class _BusyApp:
        @property
        def Documents(self):
            calls["n"] += 1
            if calls["n"] < 3:
                raise pythoncom.com_error(_RPC_E_CALL_REJECTED)
            return good.Documents

    mgr = _manager()
    mgr.visio_app = _BusyApp()
    docs = mgr._documents_snapshot()
    assert [d.Name for d in docs] == ["A.vsdm", "B.vsdm"]
    assert calls["n"] == 3


# --------------------------------------------------------------------------- #
# Trust Center: VBA-object-model access blocked is flagged, not silently dropped
# --------------------------------------------------------------------------- #
class _VbaBlockedDoc:
    """A Visio doc whose VBProject access raises (Trust Center locked)."""

    def __init__(self, name="Locked.vsdm"):
        self.Name = name
        self.FullName = "C:\\Docs\\" + name
        self.Type = VisioDocumentType.DRAWING

    @property
    def VBProject(self):
        raise pythoncom.com_error(
            -2147352567, "Programmatic access to Visual Basic Project is not trusted"
        )


def test_vba_access_blocked_flag_set_on_com_error():
    info = VisioDocumentInfo(_VbaBlockedDoc())
    assert info.has_vba is False
    assert info.vba_access_blocked is True


def test_no_vba_does_not_set_access_blocked():
    doc = FakeVisioDocument(name="Empty.vsdm", components=[])
    info = VisioDocumentInfo(doc)
    assert info.has_vba is False
    assert info.vba_access_blocked is False


def test_discover_aggregates_blocked_and_summary_hints(capsys):
    mgr = _manager()
    mgr.visio_app = make_visio_app(_VbaBlockedDoc())
    mgr._discover_documents()
    assert mgr.vba_access_blocked is True
    assert mgr.documents == []
    mgr.print_summary()
    out = capsys.readouterr().out
    assert "Trust access to the VBA project" in out
    assert "Trust Center" in out

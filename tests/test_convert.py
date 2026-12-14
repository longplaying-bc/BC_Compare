import subprocess
from pathlib import Path
from types import SimpleNamespace

import pytest

from bc_compare import convert
from bc_compare.convert import ConversionError, ensure_docx

WORD_MSG = "Microsoft Word instalado"


@pytest.fixture(autouse=True)
def pretend_windows(monkeypatch):
    monkeypatch.setattr(convert, "_is_windows", lambda: True)


def ok_runner(calls):
    def run(cmd, **kw):
        calls.append((cmd, kw))
        Path(kw["env"]["BC_OUT"]).write_bytes(b"PK")
        return SimpleNamespace(returncode=0, stdout="", stderr="")
    return run


def test_docx_passthrough(tmp_path):
    p = tmp_path / "a.docx"
    assert ensure_docx(p, tmp_path, runner=lambda *a, **k: pytest.fail("ran")) == p
    assert ensure_docx(tmp_path / "B.DOCX", tmp_path, runner=None) == tmp_path / "B.DOCX"


def test_unsupported_extension(tmp_path):
    with pytest.raises(ConversionError, match="Formato não suportado"):
        ensure_docx(tmp_path / "a.txt", tmp_path)


def test_doc_invokes_powershell_with_env_paths(tmp_path):
    src = tmp_path / "Contrato 'v2' ção.DOC"
    work = tmp_path / "w"
    work.mkdir()
    calls = []
    out = ensure_docx(src, work, runner=ok_runner(calls))
    assert out == work / "Contrato 'v2' ção.docx"
    cmd, kw = calls[0]
    assert cmd[0].lower().startswith("powershell")
    assert "-NoProfile" in cmd and "-NonInteractive" in cmd
    assert kw["env"]["BC_IN"] == str(src)
    assert kw["env"]["BC_OUT"] == str(out)
    assert "Contrato" not in " ".join(cmd)
    assert str(tmp_path) not in " ".join(cmd)
    script = cmd[-1]
    for needle in ("$env:BC_IN", "$env:BC_OUT", "Word.Application", "SaveAs2", "Quit()", "finally"):
        assert needle in script


def test_pdf_uppercase_extension(tmp_path):
    calls = []
    out = ensure_docx(tmp_path / "x.Pdf", tmp_path, runner=ok_runner(calls))
    assert out == tmp_path / "x.docx"


def test_word_missing_message(tmp_path):
    def run(cmd, **kw):
        return SimpleNamespace(returncode=1, stdout="", stderr="Retrieving the COM class factory ... 80040154")
    with pytest.raises(ConversionError, match=WORD_MSG):
        ensure_docx(tmp_path / "a.doc", tmp_path, runner=run)


def test_non_windows_does_not_call_runner(tmp_path, monkeypatch):
    monkeypatch.setattr(convert, "_is_windows", lambda: False)
    with pytest.raises(ConversionError, match=WORD_MSG):
        ensure_docx(tmp_path / "a.pdf", tmp_path, runner=lambda *a, **k: pytest.fail("ran"))


def test_timeout_message(tmp_path):
    def run(cmd, **kw):
        raise subprocess.TimeoutExpired(cmd, 1)
    with pytest.raises(ConversionError, match="demorou"):
        ensure_docx(tmp_path / "a.doc", tmp_path, runner=run)


def test_other_failure_includes_detail(tmp_path):
    def run(cmd, **kw):
        return SimpleNamespace(returncode=1, stdout="", stderr="boom")
    with pytest.raises(ConversionError, match="boom"):
        ensure_docx(tmp_path / "a.doc", tmp_path, runner=run)


def test_missing_output_file(tmp_path):
    def run(cmd, **kw):
        return SimpleNamespace(returncode=0, stdout="", stderr="")
    with pytest.raises(ConversionError, match="não gerou"):
        ensure_docx(tmp_path / "a.doc", tmp_path, runner=run)


def test_runner_hides_console_window(tmp_path):
    calls = []
    ensure_docx(tmp_path / "a.doc", tmp_path, runner=ok_runner(calls))
    _, kw = calls[0]
    assert kw["creationflags"] == getattr(subprocess, "CREATE_NO_WINDOW", 0)


def test_undecodable_stderr_is_replaced_not_raised(tmp_path):
    def run(cmd, **kw):
        return SimpleNamespace(returncode=1, stdout=b"",
                               stderr="Arquivo inválido".encode("cp850") + b"\xff\xfe")
    with pytest.raises(ConversionError, match="Arquivo inv"):
        ensure_docx(tmp_path / "a.doc", tmp_path, runner=run)


def test_bytes_stderr_word_missing(tmp_path):
    def run(cmd, **kw):
        return SimpleNamespace(returncode=1, stdout=None,
                               stderr=b"COM class factory ... 80040154")
    with pytest.raises(ConversionError, match=WORD_MSG):
        ensure_docx(tmp_path / "a.doc", tmp_path, runner=run)

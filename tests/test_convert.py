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


def test_open_passes_dummy_passwords_and_no_encoding_dialog(tmp_path):
    calls = []
    ensure_docx(tmp_path / "a.doc", tmp_path, runner=ok_runner(calls))
    script = calls[0][0][-1]
    # FileName, ConfirmConversions, ReadOnly, AddToRecentFiles,
    # PasswordDocument, PasswordTemplate, Revert, WritePasswordDocument,
    # WritePasswordTemplate, Format, Encoding, Visible, OpenAndRepair,
    # DocumentDirection, NoEncodingDialog
    assert ("Documents.Open($env:BC_IN, $false, $true, $false, 'x', 'x', "
            "$false, 'x', 'x', 0, [Type]::Missing, $false, $false, 0, "
            "$true)") in script
    assert "BC_WORD_PID=" in script


def test_timeout_kills_the_word_process_it_started(tmp_path):
    calls = []

    def run(cmd, **kw):
        calls.append((cmd, kw))
        if cmd[0] == "powershell":
            raise subprocess.TimeoutExpired(
                cmd, 1, output=b"BC_WORD_PID=4242\r\n")
        return SimpleNamespace(returncode=0, stdout=b"", stderr=b"")
    with pytest.raises(ConversionError, match="demorou"):
        ensure_docx(tmp_path / "a.doc", tmp_path, runner=run)
    kill, kw = calls[1]
    assert kill == ["taskkill", "/PID", "4242", "/F"]
    assert kw["creationflags"] == getattr(subprocess, "CREATE_NO_WINDOW", 0)


@pytest.mark.parametrize("output", [None, b"", b"BC_WORD_PID=\r\n",
                                    b"BC_WORD_PID=abc\r\n"])
def test_timeout_without_word_pid_kills_nothing(tmp_path, output):
    calls = []

    def run(cmd, **kw):
        calls.append(cmd)
        raise subprocess.TimeoutExpired(cmd, 1, output=output)
    with pytest.raises(ConversionError, match="demorou"):
        ensure_docx(tmp_path / "a.doc", tmp_path, runner=run)
    assert len(calls) == 1


def test_failed_kill_still_reports_timeout(tmp_path):
    def run(cmd, **kw):
        if cmd[0] == "powershell":
            raise subprocess.TimeoutExpired(cmd, 1, output="BC_WORD_PID=7\n")
        raise OSError("sem taskkill")
    with pytest.raises(ConversionError, match="demorou"):
        ensure_docx(tmp_path / "a.doc", tmp_path, runner=run)


@pytest.mark.parametrize("err", [
    "The password is incorrect. Word cannot open the document.",
    "A senha está incorreta. O Word não pode abrir o documento.",
    "Exception from HRESULT: 0x800A1520 (5408)"])
def test_password_protected_document(tmp_path, err):
    def run(cmd, **kw):
        return SimpleNamespace(returncode=1, stdout="BC_WORD_PID=1\n",
                               stderr=err)
    with pytest.raises(ConversionError, match="protegido por senha"):
        ensure_docx(tmp_path / "a.doc", tmp_path, runner=run)

"""Command-line interface and LibreOffice round-trip."""
from __future__ import annotations

import shutil
import subprocess
import zipfile

import pytest

from bc_compare.__main__ import main
from bc_compare.differ import anchor_uid, compare
from bc_compare.docx_reader import read_docx
from bc_compare.model import Comment
from bc_compare.redline_writer import write_redline
from tests.docx_factory import make_docx
from tests.test_writer import (A, B, B2, C, D, FN_M, FN_O, H_M, H_O, NUM, R1,
                               R2, R3, RX, X, _fn, _table, num)


def _docs(tmp_path, orig, mod):
    return (make_docx(tmp_path / "o.docx", orig),
            make_docx(tmp_path / "m.docx", mod))


def test_cli_writes_redline(tmp_path, capsys):
    o, m = _docs(tmp_path, [A, B, C], [A, X, C])
    out = tmp_path / "out.docx"
    assert main([str(o), str(m), "-o", str(out), "--autor", "Fulana"]) == 0
    assert out.exists()
    stdout = capsys.readouterr().out
    assert "alterações" in stdout and str(out) in stdout
    with zipfile.ZipFile(out) as z:
        assert b'w:author="Fulana"' in z.read("word/document.xml")


def test_cli_singular(tmp_path, capsys):
    o, m = _docs(tmp_path, [A, B], [A, B + " Mais."])
    assert main([str(o), str(m), "-o", str(tmp_path / "out.docx")]) == 0
    assert "1 alteração\n" in capsys.readouterr().out


def test_cli_identical_docs(tmp_path, capsys):
    o, m = _docs(tmp_path, [A, B], [A, B])
    out = tmp_path / "out.docx"
    assert main([str(o), str(m), "-o", str(out)]) == 0
    assert "0 alterações" in capsys.readouterr().out
    with zipfile.ZipFile(out) as z:
        xml = z.read("word/document.xml").decode()
    assert "<w:ins " not in xml and "<w:del " not in xml


@pytest.mark.parametrize("kind", ["text", "zip_no_document", "missing"])
def test_cli_bad_file(tmp_path, capsys, kind):
    good, _ = _docs(tmp_path, [A], [A])
    bad = tmp_path / "ruim.docx"
    if kind == "text":
        bad.write_text("isto não é um docx")
    elif kind == "zip_no_document":
        with zipfile.ZipFile(bad, "w") as z:
            z.writestr("x.txt", "x")
    out = tmp_path / "out.docx"
    assert main([str(good), str(bad), "-o", str(out)]) == 2
    err = capsys.readouterr().err
    assert "não foi possível ler" in err and "ruim.docx" in err
    assert "Traceback" not in err and not out.exists()


def test_cli_keep_numbering_flag(tmp_path):
    o = make_docx(tmp_path / "o.docx", [num(A), num(B)], numbering=NUM["numbering"])
    m = make_docx(tmp_path / "m.docx", [num(A), num(X), num(B)],
                  numbering=NUM["numbering"])
    out = tmp_path / "out.docx"
    assert main([str(o), str(m), "-o", str(out), "--manter-numeracao"]) == 0
    with zipfile.ZipFile(out) as z:
        assert b"<w:numPr>" in z.read("word/document.xml")


@pytest.mark.skipif(shutil.which("soffice") is None, reason="no LibreOffice")
def test_libreoffice_opens_redline(tmp_path):
    kw_o = {**H_O, **FN_O, **NUM}
    kw_m = {**H_M, **FN_M, **NUM}
    orig = [num(A), num(B), num(C), num(D), _fn(X, 1), _fn(B, 2),
            _table(R1, R2, R3)]
    mod = [num(A), num(C), num(D), num(B2), _fn(X, 1), B,
           _table(R1, RX, R3)]
    o = make_docx(tmp_path / "o.docx", orig, **kw_o)
    m = make_docx(tmp_path / "m.docx", mod, **kw_m)
    cmp = compare(read_docx(o), read_docx(m))
    op = next(op for op in cmp.stories["body"] if op.op == "modify")
    out = write_redline(cmp, tmp_path / "out.docx",
                        comments=[Comment(1, anchor_uid(op), 0, 5, "Revisar")])
    with zipfile.ZipFile(out) as z:
        xml = z.read("word/document.xml").decode()
    for tag in ("w:moveFrom", "w:moveTo", "w:ins ", "w:del ",
                "w:commentRangeStart"):
        assert f"<{tag}" in xml, tag
    profile = tmp_path / "profile"
    outdir = tmp_path / "pdf"
    res = subprocess.run(
        ["soffice", f"-env:UserInstallation={profile.as_uri()}", "--headless",
         "--convert-to", "pdf", "--outdir", str(outdir), str(out)],
        capture_output=True, text=True, timeout=120)
    assert res.returncode == 0, res.stderr
    pdf = outdir / "out.pdf"
    assert pdf.exists() and pdf.stat().st_size > 0

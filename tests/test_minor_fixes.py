"""Smaller robustness fixes: unreadable packages, odd characters, temp
files, atomic saves, final paragraph marks, comment style and errors."""
from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from lxml import etree

from bc_compare import app
from bc_compare.__main__ import main
from bc_compare.app import Api
from bc_compare.differ import compare
from bc_compare.docx_reader import READ_ERRORS, DocxReadError, read_docx
from bc_compare.model import Comment
from bc_compare.ooxml import load_package, qn, save_package
from bc_compare.redline_writer import CommentError, write_redline
from tests.docx_factory import make_docx
from tests.test_writer import (A, B, C, D, _row, _table, accepted_text,
                               read_back, rejected_text)

STRICT_W = "http://purl.oclc.org/ooxml/wordprocessingml/main"


def _strict(path: Path) -> Path:
    make_docx(path, [A])
    parts = load_package(path)
    parts["word/document.xml"] = (
        f'<w:document xmlns:w="{STRICT_W}"><w:body><w:p><w:r><w:t>x</w:t>'
        "</w:r></w:p></w:body></w:document>").encode()
    save_package(parts, path)
    return path


# --- 1. packages without a body -------------------------------------------------

def test_strict_ooxml_is_a_read_error(tmp_path):
    with pytest.raises(DocxReadError, match=r"Documento do Word \(\.docx\)"):
        read_docx(_strict(tmp_path / "strict.docx"))
    assert issubclass(DocxReadError, READ_ERRORS)
    assert AttributeError not in READ_ERRORS


def test_strict_ooxml_message_in_api_and_cli(tmp_path, capsys, monkeypatch):
    monkeypatch.setenv("APPDATA", str(tmp_path / "appdata"))
    strict = _strict(tmp_path / "strict.docx")
    good = make_docx(tmp_path / "good.docx", [A])
    res = Api().comparar(str(strict), str(good), False)
    assert res["ok"] is False and "Documento do Word (.docx)" in res["erro"]
    assert main([str(strict), str(good), "-o", str(tmp_path / "o.docx")]) == 2
    err = capsys.readouterr().err
    assert "Documento do Word (.docx)" in err and "Traceback" not in err


# --- 2. characters XML cannot hold ----------------------------------------------

def test_control_characters_in_comment_and_author(tmp_path):
    o = make_docx(tmp_path / "o.docx", [A, B])
    m = make_docx(tmp_path / "m.docx", [A, B + " Mais."])
    cmp_ = compare(read_docx(o), read_docx(m))
    op = cmp_.stories["body"][1]
    c = Comment(id=1, uid="m:" + op.mod.uid, start=0, end=5,
                text="linha\x0bseguinte\x00 fim\x1f")
    out = write_redline(cmp_, tmp_path / "out.docx", author="Ful\x0bana\x01",
                        comments=[c])
    comments = read_back(out, "word/comments.xml")
    texts = "".join(t.text for t in comments.iter(qn("w:t")))
    assert texts == "linhaseguinte fim"
    assert {el.get(qn("w:author")) for el in read_back(out).iter(
        qn("w:ins"))} == {"Fulana"}


# --- 3. temporary copies --------------------------------------------------------

def test_converted_copies_are_deleted_after_reading(tmp_path, monkeypatch):
    monkeypatch.setenv("APPDATA", str(tmp_path / "appdata"))
    seen = []

    def fake_ensure(path, workdir, **kw):
        seen.append(Path(workdir))
        copy = Path(workdir) / "copia.docx"
        copy.write_bytes(Path(path).read_bytes())
        return copy
    monkeypatch.setattr(app, "ensure_docx", fake_ensure)
    o = make_docx(tmp_path / "o.docx", [A, B])
    m = make_docx(tmp_path / "m.docx", [A, C])
    api = Api()
    res = api.comparar(str(o), str(m), False)
    assert res["ok"]
    assert seen and not any(d.exists() for d in seen)
    assert not seen[0].parent.exists()
    monkeypatch.setattr(api, "_save_dialog",
                        lambda name, folder: str(tmp_path / "r.docx"))
    assert api.exportar("", False, [])["ok"]


# --- 4. atomic save -------------------------------------------------------------

def test_save_package_keeps_destination_on_failure(tmp_path):
    dest = tmp_path / "saida.docx"
    dest.write_bytes(b"conteudo anterior")
    with pytest.raises(TypeError):
        save_package({"[Content_Types].xml": b"<x/>", "a.xml": object()},
                     dest)
    assert dest.read_bytes() == b"conteudo anterior"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["saida.docx"]
    save_package({"[Content_Types].xml": b"<x/>"}, dest)
    assert zipfile.ZipFile(dest).namelist() == ["[Content_Types].xml"]


# --- 5./6. final paragraph marks ------------------------------------------------

SECT = ('<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>'
        '</w:pPr><w:r><w:t>Fim da primeira seção.</w:t></w:r></w:p>')


def test_deletion_mark_never_moves_onto_section_break(tmp_path):
    o = make_docx(tmp_path / "o.docx", [A, SECT, B])
    m = make_docx(tmp_path / "m.docx", [A, SECT])
    out = write_redline(compare(read_docx(o), read_docx(m)),
                        tmp_path / "out.docx")
    for p in read_back(out).iter(qn("w:p")):
        if p.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None:
            assert p.find(f"{qn('w:pPr')}/{qn('w:rPr')}/{qn('w:del')}") is None
    assert rejected_text(out) == accepted_text(o)


def test_deleted_table_and_final_paragraph(tmp_path):
    o = make_docx(tmp_path / "o.docx", [A, _table(_row("x", "y")), D])
    m = make_docx(tmp_path / "m.docx", [A])
    out = write_redline(compare(read_docx(o), read_docx(m)),
                        tmp_path / "out.docx")
    assert accepted_text(out) == accepted_text(m) == [A]
    assert rejected_text(out) == accepted_text(o)


# --- 7. comment reference style -------------------------------------------------

LOCAL_STYLE = ('<w:style w:type="character" w:styleId="Refdecomentrio">'
               '<w:name w:val="Annotation Reference"/></w:style>')


def test_localized_comment_style_is_reused(tmp_path):
    o = make_docx(tmp_path / "o.docx", [A, B], styles=LOCAL_STYLE)
    m = make_docx(tmp_path / "m.docx", [A, B + " Mais."], styles=LOCAL_STYLE)
    cmp_ = compare(read_docx(o), read_docx(m))
    op = cmp_.stories["body"][1]
    c = Comment(id=1, uid="m:" + op.mod.uid, start=0, end=3, text="Ver")
    out = write_redline(cmp_, tmp_path / "out.docx", comments=[c])
    styles = read_back(out, "word/styles.xml")
    ids = [s.get(qn("w:styleId")) for s in styles.iter(qn("w:style"))]
    assert "CommentReference" not in ids
    refs = [r for r in read_back(out).iter(qn("w:r"))
            if r.find(qn("w:commentReference")) is not None]
    assert refs and all(r.find(f"{qn('w:rPr')}/{qn('w:rStyle')}").get(
        qn("w:val")) == "Refdecomentrio" for r in refs)


# --- 8. CLI errors --------------------------------------------------------------

def test_cli_reports_compare_errors_in_portuguese(tmp_path, capsys,
                                                  monkeypatch):
    import bc_compare.__main__ as cli

    def boom(*a, **k):
        raise ValueError("runs of body:3 do not match its XML")
    monkeypatch.setattr(cli, "compare", boom)
    o = make_docx(tmp_path / "o.docx", [A])
    assert main([str(o), str(o), "-o", str(tmp_path / "out.docx")]) == 2
    err = capsys.readouterr().err
    assert "não foi possível comparar" in err and "Traceback" not in err

    monkeypatch.setattr(cli, "compare", compare)
    monkeypatch.setattr(cli, "write_redline", boom)
    assert main([str(o), str(o), "-o", str(tmp_path / "out.docx")]) == 2
    assert "não foi possível gerar" in capsys.readouterr().err


# --- 9. the comment that cannot be placed is named -------------------------------

def test_comment_error_names_the_comment(tmp_path):
    o = make_docx(tmp_path / "o.docx", [A, B])
    m = make_docx(tmp_path / "m.docx", [A, B + " Mais."])
    cmp_ = compare(read_docx(o), read_docx(m))
    op = cmp_.stories["body"][1]
    bad = Comment(id=2, uid="m:" + op.mod.uid, start=0, end=10_000,
                  text="Rever a multa contratual com o jurídico")
    with pytest.raises(CommentError, match="Rever a multa"):
        write_redline(cmp_, tmp_path / "out.docx", comments=[bad])
    gone = Comment(id=3, uid="m:nao-existe", start=0, end=1, text="Sumiu")
    with pytest.raises(CommentError, match="Sumiu"):
        write_redline(cmp_, tmp_path / "out.docx", comments=[gone])

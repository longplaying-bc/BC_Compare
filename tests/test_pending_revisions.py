"""Input documents that still hold tracked changes (e.g. the counterparty's
pending revisions) are read as if every revision were accepted."""
from __future__ import annotations

import pytest

from bc_compare.differ import compare
from bc_compare.docx_reader import read_docx
from bc_compare.model import Table
from bc_compare.redline_writer import write_redline
from tests.docx_factory import make_docx
from tests.test_writer import (NUMBERING, _row, _table, _txt, accepted_text,
                               numbered_text, rejected_text)

REV = 'w:author="Contraparte" w:date="2026-01-01T00:00:00Z"'
NUMPR = ('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')

OBJETO = "Objeto: prestação de serviços de manutenção predial."
PRECO = "Preço: o valor mensal será de R$ 1.000,00."
PRAZO = "Prazo: o contrato vigorará por doze meses."
FORO = "Foro: fica eleito o foro da comarca de São Paulo."


def _num(text: str) -> dict:
    return {"num": (1, 0), "runs": [(text, None)]}


def _deleted_num(text: str, rid: int = 900) -> str:
    """A numbered paragraph deleted whole as a pending tracked change."""
    return (f'<w:p><w:pPr>{NUMPR}<w:rPr><w:del w:id="{rid}" {REV}/></w:rPr>'
            f'</w:pPr><w:del w:id="{rid + 1}" {REV}><w:r><w:delText>{text}'
            '</w:delText></w:r></w:del></w:p>')


def _deleted_row(*cells: str, rid: int = 950) -> str:
    return (f'<w:tr><w:trPr><w:del w:id="{rid}" {REV}/></w:trPr>'
            + "".join(f'<w:tc><w:p><w:pPr><w:rPr><w:del w:id="{rid + 1 + k}" '
                      f'{REV}/></w:rPr></w:pPr><w:del w:id="{rid + 10 + k}" '
                      f'{REV}><w:r><w:delText>{c}</w:delText></w:r></w:del>'
                      '</w:p></w:tc>' for k, c in enumerate(cells))
            + "</w:tr>")


R1 = _row("Item", "Valor")
R2 = _row("Limpeza", "R$ 1.000,00")
R3 = _row("Vigilância", "R$ 2.000,00")

CLAUSES = [_num(OBJETO), _num(PRECO), _num(PRAZO), _num(FORO)]
PENDING = [_num(OBJETO), _deleted_num(PRECO), _num(PRAZO), _num(FORO)]


def _redline(tmp_path, orig, mod, **kw):
    o = make_docx(tmp_path / "o.docx", orig, numbering=NUMBERING)
    m = make_docx(tmp_path / "m.docx", mod, numbering=NUMBERING)
    out = write_redline(compare(read_docx(o), read_docx(m)),
                        tmp_path / "out.docx", **kw)
    return o, m, out


# --- reader --------------------------------------------------------------------

def test_reader_drops_paragraph_deleted_whole(tmp_path):
    doc = read_docx(make_docx(tmp_path / "a.docx", PENDING,
                              numbering=NUMBERING))
    blocks = doc.stories["body"].blocks
    assert [(b.number, b.text) for b in blocks] == [
        ("1.", OBJETO), ("2.", PRAZO), ("3.", FORO)]


def test_reader_merges_paragraph_whose_mark_is_deleted(tmp_path):
    first = (f'<w:p><w:pPr><w:rPr><w:del w:id="5" {REV}/></w:rPr></w:pPr>'
             + _txt("Primeira parte ") + "</w:p>")
    doc = read_docx(make_docx(tmp_path / "a.docx",
                              [first, "segunda parte.", "Outro."]))
    assert [b.text for b in doc.stories["body"].blocks] == [
        "Primeira parte segunda parte.", "Outro."]


def test_reader_drops_moved_from_paragraph(tmp_path):
    moved = (f'<w:p><w:pPr><w:rPr><w:moveFrom w:id="7" {REV}/></w:rPr>'
             f'</w:pPr><w:moveFrom w:id="8" {REV}>' + _txt(PRECO)
             + "</w:moveFrom></w:p>")
    arrived = (f'<w:p><w:pPr><w:rPr><w:moveTo w:id="9" {REV}/></w:rPr>'
               f'</w:pPr><w:moveTo w:id="10" {REV}>' + _txt(PRECO)
               + "</w:moveTo></w:p>")
    doc = read_docx(make_docx(tmp_path / "a.docx",
                              [OBJETO, moved, PRAZO, arrived]))
    assert [b.text for b in doc.stories["body"].blocks] == [
        OBJETO, PRAZO, PRECO]


def test_reader_drops_deleted_row(tmp_path):
    doc = read_docx(make_docx(
        tmp_path / "a.docx", [_table(R1, _deleted_row("Limpeza", "R$ 1"), R3)]))
    table = doc.stories["body"].blocks[0]
    assert isinstance(table, Table)
    assert [[p.text for c in r.cells for p in c] for r in table.rows] == [
        ["Item", "Valor"], ["Vigilância", "R$ 2.000,00"]]


def test_reader_ignores_section_properties_change(tmp_path):
    # The old section properties inside w:sectPrChange are not a section.
    old_sect = (f'<w:sectPrChange w:id="3" {REV}><w:sectPr>'
                '<w:pgSz w:w="11906"/></w:sectPr></w:sectPrChange>')
    o = make_docx(tmp_path / "a.docx", [OBJETO],
                  headers=[["Cabeçalho do contrato"]])
    # Put the change into the final section properties.
    import zipfile
    from bc_compare.ooxml import load_package, save_package
    parts = load_package(o)
    xml = parts["word/document.xml"].decode()
    xml = xml.replace("</w:sectPr></w:body>", old_sect + "</w:sectPr></w:body>")
    parts["word/document.xml"] = xml.encode()
    save_package(parts, o)
    assert zipfile.is_zipfile(o)
    doc = read_docx(o)
    assert [k for k in doc.stories if k.startswith("header")] == [
        "header:default:0"]


# --- redline -------------------------------------------------------------------

@pytest.mark.parametrize("side", ["modified", "original"])
def test_pending_deleted_numbered_clause(tmp_path, side):
    orig, mod = (CLAUSES, PENDING) if side == "modified" else (PENDING,
                                                               CLAUSES)
    o, m, out = _redline(tmp_path, orig, mod)
    expected_m, expected_o = numbered_text(m), numbered_text(o)
    short = [OBJETO, PRAZO, FORO]
    full = [OBJETO, PRECO, PRAZO, FORO]
    assert (expected_m if side == "modified" else expected_o) == [
        f"{k}.\t{t}" for k, t in enumerate(short, 1)]
    assert (expected_o if side == "modified" else expected_m) == [
        f"{k}.\t{t}" for k, t in enumerate(full, 1)]
    assert accepted_text(out) == expected_m
    assert rejected_text(out) == expected_o


@pytest.mark.parametrize("side", ["modified", "original"])
def test_pending_deleted_row(tmp_path, side):
    pending = [OBJETO, _table(R1, _deleted_row("Limpeza", "R$ 1.000,00"), R3)]
    plain = [OBJETO, _table(R1, R2, R3)]
    orig, mod = (plain, pending) if side == "modified" else (pending, plain)
    o, m, out = _redline(tmp_path, orig, mod)
    assert accepted_text(out) == numbered_text(m)
    assert rejected_text(out) == numbered_text(o)
    shorter = numbered_text(m if side == "modified" else o)
    assert "Limpeza" not in shorter


@pytest.mark.parametrize("keep", [False, True])
def test_pending_revisions_keep_numbering(tmp_path, keep):
    o, m, out = _redline(tmp_path, CLAUSES, PENDING, keep_auto_numbering=keep)
    if keep:
        assert accepted_text(out) == accepted_text(m)
        assert rejected_text(out) == accepted_text(o)
    else:
        assert accepted_text(out) == numbered_text(m)

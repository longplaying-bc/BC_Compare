"""Redline writer tests.

``accepted_text`` / ``rejected_text`` simulate Word's Accept All / Reject All
on the exported XML. They are the core invariant checks and are reused by the
move, numbering, table, note and comment tests.
"""
from __future__ import annotations

import copy
import re
import zipfile
from datetime import datetime
from pathlib import Path

import pytest
from lxml import etree

from bc_compare.differ import compare
from bc_compare.docx_reader import read_docx
from bc_compare.ooxml import NS, qn
from bc_compare.redline_writer import write_redline
from tests.docx_factory import make_docx

W = NS["w"]

# --- Accept All / Reject All simulation --------------------------------------

_MARK_PARENTS = (qn("w:rPr"), qn("w:trPr"))
# Siblings that sit between blocks but are not blocks themselves.
_RANGE_MARKS = {qn(f"w:{t}") for t in (
    "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd",
    "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart",
    "moveToRangeEnd", "permStart", "permEnd", "proofErr")}


def read_back(path, part: str = "word/document.xml") -> etree._Element:
    """The parsed root of one XML part of a .docx."""
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read(part))


def _next_block(el: etree._Element) -> etree._Element | None:
    nxt = el.getnext()
    while nxt is not None and (not isinstance(nxt.tag, str)
                               or nxt.tag in _RANGE_MARKS):
        nxt = nxt.getnext()
    return nxt


def _mark(p: etree._Element, tags: tuple[str, ...]) -> bool:
    """Whether the paragraph mark of ``p`` carries one of the revisions."""
    rpr = p.find(f"{qn('w:pPr')}/{qn('w:rPr')}")
    return rpr is not None and any(rpr.find(qn(t)) is not None for t in tags)


def _resolve(root: etree._Element, keep: tuple[str, str],
             drop: tuple[str, str]) -> etree._Element:
    """Apply one side of every revision to a copy of ``root``.

    ``keep``: revision kinds whose content stays (unwrapped);
    ``drop``: kinds whose content goes away. A paragraph whose mark is in
    ``drop`` merges with the following paragraph (when one follows directly);
    a table row marked with a ``drop`` kind is removed, and a table left
    without rows with it.
    """
    root = copy.deepcopy(root)
    for tr in list(root.iter(qn("w:tr"))):
        trpr = tr.find(qn("w:trPr"))
        if trpr is not None and any(trpr.find(qn(t)) is not None for t in drop):
            tr.getparent().remove(tr)
    for tbl in list(root.iter(qn("w:tbl"))):
        if tbl.find(f".//{qn('w:tr')}") is None:  # every row went
            tbl.getparent().remove(tbl)
    for el in list(root.iter(*(qn(t) for t in drop))):
        if el.getparent() is not None and el.getparent().tag not in _MARK_PARENTS:
            el.getparent().remove(el)
    for el in list(root.iter(*(qn(t) for t in keep))):
        parent = el.getparent()
        if parent is None or parent.tag in _MARK_PARENTS:
            continue
        idx = parent.index(el)
        for child in reversed(list(el)):
            parent.insert(idx, child)
        parent.remove(el)
    for p in list(root.iter(qn("w:p"))):
        if not _mark(p, drop):
            continue
        nxt = _next_block(p)
        if nxt is None or nxt.tag == qn("w:sectPr"):
            continue  # the last mark of a body or cell always stays
        if nxt.tag != qn("w:p"):
            # Before a table: a paragraph whose content went with its mark
            # is removed whole; otherwise Word cannot merge it away.
            # (a run holding only a comment reference is no content)
            if all(r.find(qn("w:commentReference")) is not None
                   for r in p.iter(qn("w:r"))):
                p.getparent().remove(p)
            continue
        ppr = nxt.find(qn("w:pPr"))
        at = 1 if ppr is not None else 0
        for child in reversed([c for c in p if c.tag != qn("w:pPr")]):
            nxt.insert(at, child)
        p.getparent().remove(p)
    return root


def _para_text(p: etree._Element) -> str:
    out = []
    # Field codes count as text, so a lost or untracked code shows up.
    for el in p.iter(qn("w:t"), qn("w:delText"), qn("w:instrText"),
                     qn("w:delInstrText"), qn("w:tab"), qn("w:br"),
                     qn("w:cr")):
        if el.tag == qn("w:instrText") or el.tag == qn("w:delInstrText"):
            out.append("{" + (el.text or "") + "}")
        elif el.tag in (qn("w:t"), qn("w:delText")):
            out.append(el.text or "")
        elif el.tag == qn("w:tab"):
            out.append("\t")
        else:
            out.append("\n")
    return "".join(out)


def _body_texts(root: etree._Element) -> list[str]:
    return [_para_text(p) for p in root.find(qn("w:body")).iter(qn("w:p"))]


def accepted_text(path) -> list[str]:
    """Body paragraph texts after Accept All (document order, cells included)."""
    return _body_texts(_resolve(read_back(path), ("w:ins", "w:moveTo"),
                                ("w:del", "w:moveFrom")))


def rejected_text(path) -> list[str]:
    """Body paragraph texts after Reject All (document order, cells included)."""
    return _body_texts(_resolve(read_back(path), ("w:del", "w:moveFrom"),
                                ("w:ins", "w:moveTo")))


ACCEPT = (("w:ins", "w:moveTo"), ("w:del", "w:moveFrom"))
REJECT = (("w:del", "w:moveFrom"), ("w:ins", "w:moveTo"))


def _body_paras(blocks) -> list:
    out = []
    for b in blocks:
        if hasattr(b, "rows"):
            out += [p for r in b.rows for cell in r.cells for p in cell]
        else:
            out.append(b)
    return out


def numbered_text(path) -> list[str]:
    """Body paragraph texts as Word shows them: automatic numbers rendered
    as "label<tab>" (for input documents, which have no revisions)."""
    labels = [p.number for p in
              _body_paras(read_docx(path).stories["body"].blocks)]
    texts = accepted_text(path)
    assert len(labels) == len(texts)
    return [f"{n}\t{t}" if n else t for n, t in zip(labels, texts)]


def _parts(path) -> list[str]:
    with zipfile.ZipFile(path) as z:
        return z.namelist()


def notes_view(path, side=ACCEPT) -> list[tuple[str, list[str]]]:
    """(kind, paragraph texts) of the note behind every footnote/endnote
    reference left in the body after Accept/Reject All, in body order."""
    body = _resolve(read_back(path), *side)
    roots = {}
    for kind in ("footnote", "endnote"):
        name = f"word/{kind}s.xml"
        if name in _parts(path):
            roots[kind] = _resolve(read_back(path, name), *side)
    out = []
    for ref in body.iter(qn("w:footnoteReference"), qn("w:endnoteReference")):
        kind = etree.QName(ref).localname[:-len("Reference")]
        note = next(n for n in roots[kind].findall(qn(f"w:{kind}"))
                    if n.get(qn("w:id")) == ref.get(qn("w:id")))
        out.append((kind, [_para_text(p) for p in note.iter(qn("w:p"))]))
    return out


def part_text(path, part, side=ACCEPT) -> list[str]:
    """Paragraph texts of one part (header, footer...) after Accept/Reject."""
    return [_para_text(p) for p in
            _resolve(read_back(path, part), *side).iter(qn("w:p"))]


def headers_view(path, side=ACCEPT) -> dict[str, list[str]]:
    return {n: part_text(path, n, side) for n in _parts(path)
            if re.fullmatch(r"word/(header|footer)\d+\.xml", n)}


# --- Fixtures ----------------------------------------------------------------

A = "Cláusula primeira: o objeto do contrato é a prestação de serviços."
B = "Cláusula segunda: o preço será pago em parcelas mensais e sucessivas."
C = "Cláusula terceira: o contrato vigorará por doze meses."
D = "Cláusula quarta: fica eleito o foro da comarca de São Paulo."
X = "Disposição nova sobre confidencialidade das informações trocadas."
Y = "Seguro obrigatório contra incêndio."

TAB_O = '<w:p><w:r><w:t>Prazo</w:t><w:tab/><w:t>30 dias corridos</w:t></w:r></w:p>'
TAB_M = '<w:p><w:r><w:t>Prazo</w:t><w:tab/><w:t>45 dias úteis</w:t></w:r></w:p>'
LINK_O = ('<w:p><w:r><w:t xml:space="preserve">Ver </w:t></w:r>'
          '<w:hyperlink r:id="rIdX"><w:r><w:t>anexo um do contrato</w:t></w:r>'
          '</w:hyperlink><w:r><w:t xml:space="preserve"> agora.</w:t></w:r></w:p>')
LINK_M = LINK_O.replace("anexo um", "anexo dois")
TABLE = ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
         '<w:tr><w:tc><w:p><w:r><w:t>Célula igual</w:t></w:r></w:p></w:tc>'
         '</w:tr></w:tbl>')

def _fld(code: str, result: str, rpr: str = "") -> str:
    """A complex field (begin, code, separate, result, end) as runs."""
    def r(inner):
        return f"<w:r>{rpr}{inner}</w:r>"
    return (r('<w:fldChar w:fldCharType="begin"/>')
            + r(f'<w:instrText xml:space="preserve">{code}</w:instrText>')
            + r('<w:fldChar w:fldCharType="separate"/>')
            + r(f"<w:t>{result}</w:t>")
            + r('<w:fldChar w:fldCharType="end"/>'))


def _txt(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


PAGE_P = f"<w:p>{_txt('Página ')}{_fld(' PAGE ', '1')}{_txt(' do contrato')}</w:p>"
REF = _fld(r" REF _Ref5 \h ", "Cláusula 5")
REF_P = f"<w:p>{_txt('Conforme a ')}{REF}{_txt(' acima, o prazo é de 30 dias.')}</w:p>"
REF_P2 = REF_P.replace("30 dias", "45 dias")
REF_PLAIN = f"<w:p>{_txt('Conforme a cláusula acima, o prazo é de 30 dias.')}</w:p>"
# Field begin and its code in one w:r, inside a modified paragraph.
SHARED_O = ('<w:p><w:r><w:t xml:space="preserve">Valor total </w:t>'
            '<w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve">'
            ' MERGEFIELD Valor </w:instrText></w:r><w:r><w:fldChar '
            'w:fldCharType="separate"/><w:t>R$ 10</w:t><w:fldChar '
            'w:fldCharType="end"/></w:r>' + _txt(" por mês corrido.") + "</w:p>")
SHARED_M = SHARED_O.replace("Valor total ", "Valor global ").replace(
    "por mês corrido", "por mês útil")

BOLD_O = {"runs": [("O valor é ", None), ("importante", {"b": True}),
                   (" e antigo.", None)]}
BOLD_M = {"runs": [("O valor é ", None), ("importante", {"b": True}),
                   (" e novo.", None)]}
BOLD_SAME = {"runs": [("Texto em ", None), ("negrito", {"b": True}),
                      (" mantido.", None)]}

# Numbered clauses: level 0 "%1." and level 1 "%1.%2" of list 1.
NUMBERING = (
    '<w:abstractNum w:abstractNumId="0">'
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
    '<w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/>'
    '</w:pPr></w:lvl>'
    '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
    '<w:lvlText w:val="%1.%2"/><w:pPr><w:ind w:left="1440" w:hanging="720"/>'
    '</w:pPr></w:lvl></w:abstractNum>'
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>')
NUM = {"numbering": NUMBERING}


def num(text: str, ilvl: int = 0) -> dict:
    return {"num": (1, ilvl), "runs": [(text, None)]}


B2 = B.replace("mensais e sucessivas", "mensais sucessivas")  # a moved edit


def _row(*cells: str) -> str:
    return "<w:tr>" + "".join(
        f"<w:tc><w:p>{_txt(c)}</w:p></w:tc>" for c in cells) + "</w:tr>"


def _table(*rows: str) -> str:
    return ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/>'
            '<w:gridCol w:w="2000"/></w:tblGrid>' + "".join(rows) + "</w:tbl>")


R1 = _row("Item", "Valor mensal")
R2 = _row("Serviço de limpeza", "R$ 1.000,00")
R3 = _row("Serviço de vigilância", "R$ 2.000,00")
RX = _row("Seguro adicional", "R$ 300,00")
R2M = _row("Serviço de limpeza", "R$ 1.200,00")
CELL2_O = ("<w:tr><w:tc><w:p>" + _txt("Observações") + "</w:p></w:tc><w:tc>"
           "<w:p>" + _txt("Primeira linha da célula.") + "</w:p><w:p>"
           + _txt("Segunda linha da célula.") + "</w:p></w:tc></w:tr>")
CELL2_M = ("<w:tr><w:tc><w:p>" + _txt("Observações") + "</w:p></w:tc><w:tc>"
           "<w:p>" + _txt("Primeira linha da célula.") + "</w:p></w:tc></w:tr>")
NUM_CELL = ('<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/>'
            '</w:numPr></w:pPr>' + _txt("{}") + "</w:p>")


def _cell_num_row(text: str) -> str:
    return ("<w:tr><w:tc>" + NUM_CELL.format(text) + "</w:tc><w:tc><w:p>"
            + _txt("Anexo") + "</w:p></w:tc></w:tr>")


def _fn(text: str, nid: int, kind: str = "footnote") -> str:
    return (f'<w:p>{_txt(text)}<w:r><w:rPr><w:rStyle w:val="Ref"/></w:rPr>'
            f'<w:{kind}Reference w:id="{nid}"/></w:r></w:p>')


NOTE_1 = "Nota sobre o reajuste anual pelo IPCA."
NOTE_1M = "Nota sobre o reajuste anual pelo IGP-M."
NOTE_2 = "Nota sobre a multa por atraso no pagamento."
NOTE_REPLACED = "Prazo de garantia de doze meses contados da entrega."
FN_O = {"footnotes": {"1": [NOTE_1], "2": [NOTE_2]}}
FN_M = {"footnotes": {"1": [NOTE_1M]}}
EN_O = {"endnotes": {"1": [NOTE_1], "2": [NOTE_2]}}
EN_M = {"endnotes": {"1": [NOTE_1]}}
H_O = {"headers": [["Contrato de prestação de serviços - versão 1"]],
       "footers": [["Página de rodapé do contrato"]]}
H_M = {"headers": [["Contrato de prestação de serviços - versão 2"]],
       "footers": [["Página de rodapé do contrato"]]}

PAIRS = {
    "mixed": ([A, B, "prazo de 30 (trinta) dias", BOLD_SAME, D],
              [A, "prazo de 45 (quarenta e cinco) dias", X, BOLD_SAME, D]),
    "trailing_delete": ([A, B, D], [A]),
    "trailing_insert": ([A], [A, X, Y]),
    "trailing_mixed": ([A, B], [A, X]),
    "all_replaced": ([B, C], [X, Y]),
    "leading": ([B, A, D], [X, A, D]),
    "specials_and_links": ([TAB_O, LINK_O, A], [TAB_M, LINK_M, A]),
    "blank_paragraphs": ([A, "", B, C], [A, C, "", D]),
    "word_edges": (["Antigo começo do texto igual com final removido aqui",
                    "Texto todo removido"],
                   ["Novo começo do texto igual com final",
                    "Texto todo removido"]),
    "around_table": ([A, B, TABLE, C], [A, TABLE, X, C]),
    "lead_del_table": ([B, TABLE, C], [TABLE, C]),
    "lead_ins_table": ([TABLE, C], [X, TABLE, C]),
    "field_insert": ([A], [A, PAGE_P]),
    "field_delete": ([A, REF_P, C], [A, C]),
    "field_modify_result": ([A, REF_P], [A, REF_P2]),
    "field_added_in_para": ([REF_PLAIN, C], [REF_P, C]),
    "field_removed_in_para": ([REF_P, C], [REF_PLAIN, C]),
    "field_shared_run": ([SHARED_O, A], [SHARED_M, A]),
    # Moves (value 3/4: make_docx keywords of the original / modified).
    "move_down": ([A, B, C, D], [A, C, D, B]),
    "move_up": ([A, B, C, D], [D, A, B, C]),
    "move_edited": ([A, B, C, D], [A, C, D, B2]),
    "move_and_edits": ([A, B, C, D], [X, C, A, D.replace("quarta", "5ª"), B2]),
    # Numbering as text.
    "num_insert": ([num(A), num(B), num(C)], [num(A), num(X), num(B), num(C)],
                   NUM),
    "num_delete": ([num(A), num(B), num(C)], [num(A), num(C)], NUM),
    "num_trailing_delete": ([num(A), num(B)], [num(A)], NUM),
    "num_modify_renumber": ([num(A), num(B), num(C)],
                            [num(X), num(A), num(B2), num(C)], NUM),
    "num_move": ([num(A), num(B), num(C), num(D)],
                 [num(A), num(C), num(D), num(B2)], NUM),
    "num_levels": ([num(A), num(B, 1), num(C, 1), num(D)],
                   [num(A), num(X, 1), num(B, 1), num(D)], NUM),
    "num_lost": ([num(A), num(B), C], [num(A), B, C], NUM),
    "num_gained": ([A, B, C], [A, num(B), C], NUM),
    "typed_renumber_edits": (
        ["14. Prazo", "14.1. Os pagamentos serão mensais, sem multa.",
         "14.2. Fica eleito o foro."],
        ["14. Garantias", "15. Prazo",
         "15.1. Os pagamentos serão mensais.", "15.2. Fica eleito o foro."]),
    "typed_label_neighbours": (
        ["14.1. Os pagamentos serão mensais.", "14.2. Nota: o foro é SP.",
         "14.3.Texto colado ao número."],
        ["15.1. Nota: Os pagamentos serão mensais.", "15.2. O foro é SP.",
         "15.3.Texto colado ao número novo."]),
    # Tables.
    "table_row_insert": ([A, _table(R1, R2, R3), C],
                         [A, _table(R1, R2, RX, R3), C]),
    "table_row_delete": ([A, _table(R1, R2, R3), C], [A, _table(R1, R3), C]),
    "table_cell_modify": ([A, _table(R1, R2, R3), C],
                          [A, _table(R1, R2M, R3), C]),
    "table_cell_para_delete": ([A, _table(R1, CELL2_O), C],
                               [A, _table(R1, CELL2_M), C]),
    "table_deleted": ([A, _table(R1, R2), C], [A, C]),
    "table_inserted": ([A, C], [A, _table(R1, R2), C]),
    "table_first_rows": ([A, _table(R2, R3), C], [A, _table(RX, R3), C]),
    "table_numbered_cells": (
        [A, _table(_cell_num_row(B), _cell_num_row(C)), D],
        [A, _table(_cell_num_row(X), _cell_num_row(B), _cell_num_row(C)), D],
        NUM),
    # Headers, footers and notes.
    "header_change": ([A], [A], H_O, H_M),
    "footnote_change_and_removal": ([_fn(A, 1), _fn(B, 2), C],
                                    [_fn(A, 1), B, C], FN_O, FN_M),
    "endnote_removal": ([_fn(A, 1, "endnote"), _fn(B, 2, "endnote")],
                        [_fn(A, 1, "endnote"), B], EN_O, EN_M),
    "footnote_paragraph_deleted": ([A, _fn(B, 2), C], [A, C],
                                   {"footnotes": {"2": [NOTE_2]}}, {}),
    "note_replaced_same_ref": ([_fn(A, 1), C], [_fn(A, 1), C],
                               {"footnotes": {"1": [NOTE_1]}},
                               {"footnotes": {"1": [NOTE_REPLACED]}}),
    "footnote_ref_moved": ([_fn(A, 1), B, C], [A, B, _fn(C, 1)],
                           {"footnotes": {"1": [NOTE_1]}}),
}


def _redline(tmp_path, orig_body, mod_body, kw_o=None, kw_m=None, **kw
             ) -> tuple[Path, Path, Path]:
    """Write orig/mod documents (``kw_o``/``kw_m``: make_docx keywords;
    ``kw_m`` defaults to ``kw_o``) and their redline (``kw``)."""
    kw_o = kw_o or {}
    o = make_docx(tmp_path / "o.docx", orig_body, **kw_o)
    m = make_docx(tmp_path / "m.docx", mod_body,
                  **(kw_o if kw_m is None else kw_m))
    out = write_redline(compare(read_docx(o), read_docx(m)),
                        tmp_path / "out.docx", **kw)
    return o, m, out


def _common_headers(out, doc, side) -> tuple[dict, dict]:
    mine, theirs = headers_view(out, side), headers_view(doc)
    keys = mine.keys() & theirs.keys()
    return ({k: mine[k] for k in keys}, {k: theirs[k] for k in keys})


# --- Tests -------------------------------------------------------------------

@pytest.mark.parametrize("case", sorted(PAIRS))
def test_accept_all_equals_modified(tmp_path, case):
    o, m, out = _redline(tmp_path, *PAIRS[case])
    assert accepted_text(out) == numbered_text(m)
    assert notes_view(out, ACCEPT) == notes_view(m)
    mine, theirs = _common_headers(out, m, ACCEPT)
    assert mine == theirs


@pytest.mark.parametrize("case", sorted(PAIRS))
def test_reject_all_equals_original(tmp_path, case):
    o, m, out = _redline(tmp_path, *PAIRS[case])
    assert rejected_text(out) == numbered_text(o)
    assert notes_view(out, REJECT) == notes_view(o)
    mine, theirs = _common_headers(out, o, REJECT)
    assert mine == theirs


def test_helpers_read_plain_documents(tmp_path):
    m = make_docx(tmp_path / "m.docx", [A, TAB_O, "", B, PAGE_P])
    assert accepted_text(m) == rejected_text(m) == [
        A, "Prazo\t30 dias corridos", "", B, "Página { PAGE }1 do contrato"]


def test_write_redline_returns_path_and_marks_changes(tmp_path):
    o, m, out = _redline(tmp_path, *PAIRS["mixed"])
    assert out == tmp_path / "out.docx" and out.exists()
    root = read_back(out)
    assert root.find(f".//{qn('w:ins')}") is not None
    assert root.find(f".//{qn('w:del')}") is not None
    # Unchanged paragraphs stay untouched.
    assert accepted_text(out)[0] == A and rejected_text(out)[0] == A


def test_identical_documents_have_no_revisions(tmp_path):
    o, m, out = _redline(tmp_path, [A, BOLD_SAME, D], [A, BOLD_SAME, D])
    root = read_back(out)
    for tag in ("w:ins", "w:del", "w:moveFrom", "w:moveTo"):
        assert root.find(f".//{qn(tag)}") is None
    assert accepted_text(out) == [A, "Texto em negrito mantido.", D]


def test_revision_attributes(tmp_path):
    o, m, out = _redline(tmp_path, *PAIRS["mixed"])
    revs = list(read_back(out).iter(qn("w:ins"), qn("w:del")))
    assert len(revs) >= 4
    ids = [r.get(qn("w:id")) for r in revs]
    assert all(re.fullmatch(r"\d+", i) for i in ids)
    assert len(set(ids)) == len(ids)
    for r in revs:
        assert r.get(qn("w:author")) == "BC Compare"
        assert re.fullmatch(r"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d",
                            r.get(qn("w:date")))


def test_author_and_date_arguments(tmp_path):
    when = datetime(2026, 12, 13, 14, 25, 37, 123456)
    o, m, out = _redline(tmp_path, *PAIRS["mixed"], author="Fulana",
                         date=when, keep_auto_numbering=True, comments=[])
    revs = list(read_back(out).iter(qn("w:ins"), qn("w:del")))
    assert {r.get(qn("w:author")) for r in revs} == {"Fulana"}
    assert {r.get(qn("w:date")) for r in revs} == {"2026-12-13T14:25:37"}


def test_deleted_paragraph_mark(tmp_path):
    o, m, out = _redline(tmp_path, [A, B, D], [A, D])
    body = read_back(out).find(qn("w:body"))
    paras = body.findall(qn("w:p"))
    deleted = [p for p in paras if _para_text(p) == B]
    assert len(deleted) == 1
    p = deleted[0]
    assert p.find(f"{qn('w:pPr')}/{qn('w:rPr')}/{qn('w:del')}") is not None
    assert p.find(f".//{qn('w:t')}") is None
    assert "".join(t.text for t in p.iter(qn("w:delText"))) == B
    for dt in p.iter(qn("w:delText")):
        assert any(a.tag == qn("w:del") for a in dt.iterancestors())
    assert [_para_text(x) for x in paras] == [A, B, D]


def test_inserted_paragraph_mark(tmp_path):
    o, m, out = _redline(tmp_path, [A, D], [A, X, D])
    paras = read_back(out).find(qn("w:body")).findall(qn("w:p"))
    assert [_para_text(x) for x in paras] == [A, X, D]
    p = paras[1]
    assert p.find(f"{qn('w:pPr')}/{qn('w:rPr')}/{qn('w:ins')}") is not None
    for r in p.findall(f".//{qn('w:r')}"):
        assert r.getparent().tag == qn("w:ins")


def test_paragraph_mark_revision_order(tmp_path):
    # A deleted and an inserted paragraph at the end share the mark that
    # cannot be deleted: its revisions move to the paragraph before.
    o, m, out = _redline(tmp_path, [A, B], [A, X])
    for p in read_back(out).iter(qn("w:p")):
        rpr = p.find(f"{qn('w:pPr')}/{qn('w:rPr')}")
        if rpr is None:
            continue
        tags = [etree.QName(c).localname for c in rpr]
        marks = [t for t in tags if t in ("ins", "del", "moveFrom", "moveTo")]
        assert tags[:len(marks)] == marks  # revisions come first in w:rPr
        assert marks == sorted(marks, key=["ins", "del", "moveFrom",
                                           "moveTo"].index)


def test_formatting_preserved(tmp_path):
    o, m, out = _redline(tmp_path, [BOLD_SAME, BOLD_O], [BOLD_SAME, BOLD_M])
    root = read_back(out)
    bold_texts = ["".join(t.text for t in r.iter(qn("w:t"), qn("w:delText")))
                  for r in root.iter(qn("w:r"))
                  if r.find(f"{qn('w:rPr')}/{qn('w:b')}") is not None]
    assert bold_texts == ["negrito", "importante"]
    plain = [r for r in root.iter(qn("w:r"))
             if "antigo" in "".join(t.text for t in r.iter(qn("w:delText")))]
    assert plain and all(r.find(f"{qn('w:rPr')}/{qn('w:b')}") is None
                         for r in plain)


def test_modified_with_existing_revisions_is_flattened(tmp_path):
    rev = 'w:author="Outra Pessoa" w:date="2025-01-01T00:00:00Z"'
    mod_p = (f'<w:p><w:ins w:id="1" {rev}><w:r><w:t xml:space="preserve">'
             'Texto inserido antes </w:t></w:r></w:ins>'
             '<w:r><w:rPr><w:b/><w:rPrChange w:id="2" ' + rev + '><w:rPr/>'
             '</w:rPrChange></w:rPr><w:t>e base</w:t></w:r>'
             f'<w:del w:id="3" {rev}><w:r><w:delText> apagado</w:delText>'
             '</w:r></w:del></w:p>')
    mod_q = (f'<w:p><w:pPr><w:rPr><w:ins w:id="4" {rev}/></w:rPr></w:pPr>'
             f'<w:ins w:id="5" {rev}><w:r><w:t>{X}</w:t></w:r></w:ins></w:p>')
    o, m, out = _redline(tmp_path, ["Texto base e apagado", A],
                         [mod_p, mod_q, A])
    root = read_back(out)
    assert root.xpath("//w:ins//w:ins", namespaces={"w": W}) == []
    assert root.xpath("//w:del//w:del", namespaces={"w": W}) == []
    assert root.xpath("//w:rPrChange", namespaces={"w": W}) == []
    for r in root.iter(qn("w:ins"), qn("w:del")):
        assert r.get(qn("w:author")) == "BC Compare"
    assert accepted_text(out) == accepted_text(m) == [
        "Texto inserido antes e base", X, A]
    assert rejected_text(out) == accepted_text(o)


def test_comparison_is_not_mutated(tmp_path):
    o = make_docx(tmp_path / "o.docx", PAIRS["mixed"][0])
    m = make_docx(tmp_path / "m.docx", PAIRS["mixed"][1])
    cmp = compare(read_docx(o), read_docx(m))
    first = write_redline(cmp, tmp_path / "a.docx")
    second = write_redline(cmp, tmp_path / "b.docx")
    assert read_back(first) is not None
    assert (etree.tostring(read_back(first)) == etree.tostring(
        read_back(second)))
    assert accepted_text(second) == accepted_text(m)


def test_output_is_valid_zip_and_xml(tmp_path):
    o, m, out = _redline(tmp_path, *PAIRS["mixed"])
    with zipfile.ZipFile(out) as z:
        assert z.testzip() is None
        names = z.namelist()
        assert names[0] == "[Content_Types].xml"
        assert set(names) == set(zipfile.ZipFile(m).namelist())
        for name in names:
            if name.endswith((".xml", ".rels")):
                etree.fromstring(z.read(name))


def test_deleted_note_references_point_to_modified_notes(tmp_path):
    # A deleted reference to a note that still exists in the modified
    # document points at the modified note's id, inside w:del.
    fn = ('<w:p><w:r><w:t xml:space="preserve">{} </w:t></w:r>'
          '<w:r><w:footnoteReference w:id="{}"/></w:r></w:p>')
    o = make_docx(tmp_path / "o.docx", [A, fn.format(B, 1), fn.format(C, 1)],
                  footnotes={"1": ["Nota do original."]})
    m = make_docx(tmp_path / "m.docx", [A, fn.format(C + " Alterada.", 4)],
                  footnotes={"4": ["Nota do original."]})
    out = write_redline(compare(read_docx(o), read_docx(m)),
                        tmp_path / "out.docx")
    refs = list(read_back(out).iter(qn("w:footnoteReference")))
    assert [r.get(qn("w:id")) for r in refs] == ["4", "4"]
    deleted = [any(a.tag == qn("w:del") for a in r.iterancestors())
               for r in refs]
    assert deleted == [True, False]
    assert rejected_text(out) == accepted_text(o)
    assert accepted_text(out) == accepted_text(m)
    assert notes_view(out, REJECT) == notes_view(o)
    assert notes_view(out, ACCEPT) == notes_view(m)


def _style(style: str, text: str, num: bool = False) -> str:
    numpr = ('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>'
             if num else "")
    return (f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{numpr}</w:pPr>'
            f"{_txt(text)}</w:p>")


@pytest.mark.parametrize("orig,mod", [
    ([_style("Heading1", A), _style("ListNum", B, num=True),
      _style("Sig", D)], [_style("Heading1", A)]),
    ([_style("Heading1", A), _style("Sig", B, num=True), TABLE, C],
     [_style("Heading1", A), TABLE, C]),
    ([_style("Heading1", A), _style("Sig", B, num=True)],
     [_style("Heading1", A), _style("Body", X)]),
])
def test_accept_all_keeps_modified_paragraph_properties(tmp_path, orig, mod):
    o, m, out = _redline(tmp_path, orig, mod)
    assert accepted_text(out) == accepted_text(m)

    def props(root):
        out = []
        for p in root.find(qn("w:body")).iter(qn("w:p")):
            style = p.find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
            out.append((None if style is None else style.get(qn("w:val")),
                        p.find(f"{qn('w:pPr')}/{qn('w:numPr')}") is not None))
        return out

    accepted = _resolve(read_back(out), ("w:ins", "w:moveTo"),
                        ("w:del", "w:moveFrom"))
    assert props(accepted) == props(read_back(m))


# --- Task 7: moves, numbering, tables, headers/footers, notes -----------------

def _wrapped_in(el: etree._Element, tag: str) -> bool:
    return el.getparent().tag == qn(tag)


def test_move_markup(tmp_path):
    o, m, out = _redline(tmp_path, [A, B, C, D], [A, C, B2, D])
    root = read_back(out)
    ns = {"w": W}
    starts = {k: root.xpath(f"//w:{k}RangeStart", namespaces=ns)
              for k in ("moveFrom", "moveTo")}
    ends = {k: root.xpath(f"//w:{k}RangeEnd", namespaces=ns)
            for k in ("moveFrom", "moveTo")}
    assert len(starts["moveFrom"]) == len(starts["moveTo"]) == 1
    name = starts["moveFrom"][0].get(qn("w:name"))
    assert re.fullmatch(r"move\d+", name)
    assert starts["moveTo"][0].get(qn("w:name")) == name
    for k in ("moveFrom", "moveTo"):
        start, end = starts[k][0], ends[k]
        assert len(end) == 1 and end[0].get(qn("w:id")) == start.get(qn("w:id"))
        assert start.get(qn("w:author")) == "BC Compare"
        # Range markers sit in the moved paragraph, around its content.
        p = start.getparent()
        assert p.tag == qn("w:p") and end[0].getparent() is p
        assert p.find(f"{qn('w:pPr')}/{qn('w:rPr')}/{qn('w:' + k)}") \
            is not None
    assert starts["moveFrom"][0].get(qn("w:id")) != \
        starts["moveTo"][0].get(qn("w:id"))
    src = starts["moveFrom"][0].getparent()
    dst = starts["moveTo"][0].getparent()
    assert _para_text(src) == B
    assert _para_text(dst) == B2  # only the modified text (ruling R6)
    # Source: all runs in w:moveFrom, as deleted text.
    for r in src.iter(qn("w:r")):
        assert _wrapped_in(r, "w:moveFrom")
    assert src.find(f".//{qn('w:t')}") is None
    # Destination: kept text in w:moveTo; deleted words are not repeated
    # there (the w:moveFrom origin shows them).
    kept = "".join(t.text for w in dst.findall(qn("w:moveTo"))
                   for t in w.iter(qn("w:t")))
    assert kept == B2
    assert dst.find(f".//{qn('w:del')}") is None
    assert dst.find(f".//{qn('w:delText')}") is None
    assert root.xpath("//w:moveTo//w:del | //w:moveTo//w:ins",
                      namespaces=ns) == []
    revs = list(root.iter(qn("w:ins"), qn("w:del"), qn("w:moveFrom"),
                          qn("w:moveTo"), qn("w:moveFromRangeStart"),
                          qn("w:moveToRangeStart")))
    ids = [r.get(qn("w:id")) for r in revs]
    assert len(ids) == len(set(ids))
    assert accepted_text(out) == accepted_text(m)
    assert rejected_text(out) == accepted_text(o)


def _numbered(n: int) -> list:
    return [num(f"Cláusula número {k} do contrato de serviços.")
            for k in range(1, n + 1)]


def _ppr_child(p, tag):
    return p.find(f"{qn('w:pPr')}/{qn(tag)}")


def test_numbering_as_text_default(tmp_path):
    o, m, out = _redline(tmp_path, _numbered(13) + [num(C)],
                         _numbered(13) + [num(X), num(C)], NUM)
    paras = read_back(out).find(qn("w:body")).findall(qn("w:p"))
    assert all(_ppr_child(p, "w:numPr") is None for p in paras)
    for p in paras:
        ind = _ppr_child(p, "w:ind")
        assert ind is not None
        assert (ind.get(qn("w:left")), ind.get(qn("w:hanging"))) == \
            ("720", "360")
    first = paras[0]
    runs = [c for c in first if c.tag == qn("w:r")]
    assert runs[0].findtext(qn("w:t")) == "1."
    assert runs[1].find(qn("w:tab")) is not None or \
        runs[0].find(qn("w:tab")) is not None
    assert first.find(f".//{qn('w:ins')}") is None
    assert _para_text(first).startswith("1.\t")
    renumbered = next(p for p in paras if C in _para_text(p))
    kids = [c for c in renumbered if c.tag != qn("w:pPr")]
    assert kids[0].tag == qn("w:del")
    assert "".join(t.text for t in kids[0].iter(qn("w:delText"))) == "14."
    assert kids[1].tag == qn("w:ins")
    assert "".join(t.text for t in kids[1].iter(qn("w:t"))) == "15."
    assert kids[2].tag == qn("w:r") and kids[2].find(qn("w:tab")) is not None
    inserted = next(p for p in paras if X in _para_text(p))
    assert _para_text(inserted) == "14.\t" + X
    assert accepted_text(out) == numbered_text(m)
    assert rejected_text(out) == numbered_text(o)


def test_numbering_own_indent_wins(tmp_path):
    own = ('<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/>'
           '</w:numPr><w:ind w:left="1000"/></w:pPr>' + _txt(A) + "</w:p>")
    o, m, out = _redline(tmp_path, [own, num(B)], [own, num(C)], NUM)
    p = read_back(out).find(qn("w:body")).find(qn("w:p"))
    ind = _ppr_child(p, "w:ind")
    assert (ind.get(qn("w:left")), ind.get(qn("w:hanging"))) == ("1000", "360")
    tags = [etree.QName(c).localname for c in p.find(qn("w:pPr"))]
    assert tags.count("ind") == 1


def test_numbering_from_style_is_switched_off(tmp_path):
    styles = ('<w:style w:type="paragraph" w:styleId="Clausula"><w:name '
              'w:val="Clausula"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr>'
              '</w:pPr></w:style>')
    item = {"style": "Clausula", "runs": [(A, None)]}
    o, m, out = _redline(tmp_path, [item, B], [item, C],
                         {"numbering": NUMBERING, "styles": styles})
    p = read_back(out).find(qn("w:body")).find(qn("w:p"))
    numpr = _ppr_child(p, "w:numPr")
    assert numpr is not None
    assert numpr.find(qn("w:numId")).get(qn("w:val")) == "0"
    assert _para_text(p) == "1.\t" + A
    tags = [etree.QName(c).localname for c in p.find(qn("w:pPr"))]
    assert tags.index("pStyle") < tags.index("numPr") < tags.index("ind")


def test_numbered_accept_keeps_modified_properties(tmp_path):
    o, m, out = _redline(tmp_path, [num(A), num(B), num(C, 1)],
                         [num(A), num(C, 1)], NUM)
    accepted = _resolve(read_back(out), *ACCEPT)
    inds = [(p.find(f"{qn('w:pPr')}/{qn('w:ind')}").get(qn("w:left")),
             _ppr_child(p, "w:numPr"))
            for p in accepted.find(qn("w:body")).iter(qn("w:p"))]
    assert inds == [("720", None), ("1440", None)]


def test_keep_auto_numbering(tmp_path):
    o, m, out = _redline(tmp_path, _numbered(2) + [num(C)],
                         _numbered(2) + [num(X), num(C)], NUM,
                         keep_auto_numbering=True)
    paras = read_back(out).find(qn("w:body")).findall(qn("w:p"))
    assert all(_ppr_child(p, "w:numPr") is not None for p in paras)
    texts = [_para_text(p) for p in paras]
    assert texts == [f"Cláusula número {k} do contrato de serviços."
                     for k in (1, 2)] + [X, C]
    assert accepted_text(out) == accepted_text(m)
    assert rejected_text(out) == accepted_text(o)


def test_keep_auto_numbering_drops_missing_list(tmp_path):
    other = NUMBERING.replace('w:numId="1"', 'w:numId="9"')
    o_item = {"num": (1, 0), "runs": [(B, None)]}
    o, m, out = _redline(tmp_path, [A, o_item, C], [A, C],
                         {"numbering": NUMBERING}, {"numbering": other},
                         keep_auto_numbering=True)
    deleted = [p for p in read_back(out).iter(qn("w:p"))
               if _para_text(p) == B]
    assert len(deleted) == 1
    assert _ppr_child(deleted[0], "w:numPr") is None
    assert _ppr_child(deleted[0], "w:ind").get(qn("w:left")) == "720"


def test_deleted_paragraph_with_missing_list_as_text(tmp_path):
    other = NUMBERING.replace('w:numId="1"', 'w:numId="9"')
    o, m, out = _redline(tmp_path, [A, num(B), C], [A, C],
                         {"numbering": NUMBERING}, {"numbering": other})
    deleted = [p for p in read_back(out).iter(qn("w:p"))
               if B in _para_text(p)]
    assert _para_text(deleted[0]) == "1.\t" + B
    assert _ppr_child(deleted[0], "w:numPr") is None


def test_table_row_insert_delete(tmp_path):
    o, m, out = _redline(tmp_path, [A, _table(R1, R2, R3), C],
                         [A, _table(R1, R3, RX), C])
    rows = read_back(out).find(qn("w:body")).find(qn("w:tbl")).findall(
        qn("w:tr"))
    texts = ["|".join(_para_text(p) for p in r.iter(qn("w:p"))) for r in rows]
    assert texts == ["Item|Valor mensal", "Serviço de limpeza|R$ 1.000,00",
                     "Serviço de vigilância|R$ 2.000,00",
                     "Seguro adicional|R$ 300,00"]
    deleted, inserted = rows[1], rows[3]
    assert deleted.find(f"{qn('w:trPr')}/{qn('w:del')}") is not None
    assert deleted.find(f".//{qn('w:t')}") is None
    assert deleted.find(f".//{qn('w:delText')}") is not None
    assert inserted.find(f"{qn('w:trPr')}/{qn('w:ins')}") is not None
    for r in inserted.iter(qn("w:r")):
        assert _wrapped_in(r, "w:ins")
    assert rows[0].find(qn("w:trPr")) is None
    assert accepted_text(out) == accepted_text(m)
    assert rejected_text(out) == accepted_text(o)


def test_table_only_in_original_is_deleted(tmp_path):
    o, m, out = _redline(tmp_path, [A, _table(R1, R2), C], [A, C])
    body = read_back(out).find(qn("w:body"))
    tbl = body.find(qn("w:tbl"))
    assert tbl is not None
    assert [etree.QName(c).localname for c in body][:3] == ["p", "tbl", "p"]
    for tr in tbl.findall(qn("w:tr")):
        assert tr.find(f"{qn('w:trPr')}/{qn('w:del')}") is not None
    assert tbl.find(f".//{qn('w:t')}") is None
    assert tbl.find(qn("w:tblGrid")) is not None


def test_header_change_written(tmp_path):
    o, m, out = _redline(tmp_path, [A], [A], H_O, H_M)
    hdr = read_back(out, "word/header1.xml")
    assert hdr.find(f".//{qn('w:del')}") is not None
    assert hdr.find(f".//{qn('w:ins')}") is not None
    assert part_text(out, "word/header1.xml", ACCEPT) == \
        ["Contrato de prestação de serviços - versão 2"]
    assert part_text(out, "word/header1.xml", REJECT) == \
        ["Contrato de prestação de serviços - versão 1"]
    ftr = read_back(out, "word/footer1.xml")
    assert ftr.find(f".//{qn('w:ins')}") is None


def test_header_existing_revisions_are_flattened(tmp_path):
    rev = 'w:author="Outra Pessoa" w:date="2025-01-01T00:00:00Z"'
    old_h = (f'<w:p><w:ins w:id="1" {rev}>' + _txt("Cabeçalho antigo")
             + f'</w:ins><w:del w:id="2" {rev}><w:r><w:delText>x</w:delText>'
             '</w:r></w:del></w:p>')
    o, m, out = _redline(tmp_path, [A], [A], {"headers": [["Cabeçalho"]]},
                         {"headers": [[old_h]]})
    hdr = read_back(out, "word/header1.xml")
    for r in hdr.iter(qn("w:ins"), qn("w:del")):
        assert r.get(qn("w:author")) == "BC Compare"
    assert part_text(out, "word/header1.xml", ACCEPT) == ["Cabeçalho antigo"]
    assert part_text(out, "word/header1.xml", REJECT) == ["Cabeçalho"]


def test_revision_ids_start_above_untouched_parts():
    # Ids of parts the writer does not rewrite count, *PrChange and cell
    # revisions included.
    from bc_compare.redline_writer import _max_revision_id
    rev = 'w:author="P" w:date="2025-01-01T00:00:00Z"'
    root = etree.fromstring(
        f'<w:comments xmlns:w="{W}"><w:p><w:pPr><w:pPrChange w:id="40" {rev}>'
        '<w:pPr/></w:pPrChange></w:pPr><w:r><w:rPr><w:rPrChange w:id="41" '
        f'{rev}><w:rPr/></w:rPrChange></w:rPr></w:r></w:p>'
        f'<w:tbl><w:tr><w:tc><w:tcPr><w:cellIns w:id="57" {rev}/></w:tcPr>'
        '</w:tc></w:tr></w:tbl></w:comments>')
    assert _max_revision_id([root]) == 57


def test_footnote_change_written(tmp_path):
    o, m, out = _redline(tmp_path, [_fn(A, 1), _fn(B, 2), C],
                         [_fn(A, 1), B, C], FN_O, FN_M)
    notes = read_back(out, "word/footnotes.xml")
    by_id = {n.get(qn("w:id")): n for n in notes.findall(qn("w:footnote"))}
    changed = by_id["1"]
    assert changed.find(f".//{qn('w:del')}") is not None
    assert changed.find(f".//{qn('w:ins')}") is not None
    # The removed note is re-added under a fresh id, all content deleted.
    assert set(by_id) == {"1", "2"}
    readded = by_id["2"]
    assert readded.find(f".//{qn('w:t')}") is None
    assert "".join(t.text for t in readded.iter(qn("w:delText"))) == NOTE_2
    # Its reference in the body is deleted text pointing at it.
    refs = {r.get(qn("w:id")): r
            for r in read_back(out).iter(qn("w:footnoteReference"))}
    assert set(refs) == {"1", "2"}
    assert any(a.tag == qn("w:del") for a in refs["2"].iterancestors())
    assert not any(a.tag == qn("w:del") for a in refs["1"].iterancestors())
    assert notes_view(out, ACCEPT) == notes_view(m)
    assert notes_view(out, REJECT) == notes_view(o)


def test_readded_note_gets_fresh_id(tmp_path):
    # The modified doc reuses id 2 for another note: the re-added one must
    # not collide.
    o, m, out = _redline(tmp_path, [_fn(A, 1), _fn(B, 2)],
                         [_fn(A, 2), B],
                         {"footnotes": {"1": [NOTE_1], "2": [NOTE_2]}},
                         {"footnotes": {"2": [NOTE_1]}})
    ids = [n.get(qn("w:id")) for n in
           read_back(out, "word/footnotes.xml").findall(qn("w:footnote"))]
    assert len(ids) == len(set(ids)) == 2
    assert notes_view(out, REJECT) == notes_view(o)
    assert notes_view(out, ACCEPT) == notes_view(m)


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
def test_removed_note_without_notes_part(tmp_path, kind):
    o, m, out = _redline(tmp_path, [_fn(A, 1, kind), C], [A, C],
                         {f"{kind}s": {"1": [NOTE_1]}}, {})
    part = f"word/{kind}s.xml"
    names = zipfile.ZipFile(out).namelist()
    assert part in names
    ct = read_back(out, "[Content_Types].xml")
    assert any(e.get("PartName") == f"/{part}" for e in ct)
    rels = read_back(out, "word/_rels/document.xml.rels")
    assert any(r.get("Target") == f"{kind}s.xml"
               and r.get("Type").endswith(f"/{kind}s") for r in rels)
    assert len({r.get("Id") for r in rels}) == len(rels)
    assert notes_view(out, REJECT) == notes_view(o)
    assert notes_view(out, ACCEPT) == notes_view(m) == []
    assert read_docx(out).stories  # still readable


def test_moved_numbered_paragraph_shows_old_label_only_at_origin(tmp_path):
    o, m, out = _redline(tmp_path, [num(A), num(B), num(C), num(D)],
                         [num(A), num(C), num(B2), num(D)], NUM)
    root = read_back(out)
    dst = root.find(f".//{qn('w:moveToRangeStart')}").getparent()
    src = root.find(f".//{qn('w:moveFromRangeStart')}").getparent()
    assert dst.find(f".//{qn('w:del')}") is None
    assert _para_text(dst) == "3.\t" + B2
    assert _para_text(src) == "2.\t" + B
    labels = [w for w in dst if w.tag == qn("w:ins")]
    assert "".join(t.text for t in labels[0].iter(qn("w:t"))) == "3."


def test_note_replaced_under_same_reference(tmp_path):
    o, m, out = _redline(tmp_path, *PAIRS["note_replaced_same_ref"])
    refs = list(read_back(out).iter(qn("w:footnoteReference")))
    assert len(refs) == 2
    kinds = [next(a.tag for a in r.iterancestors(qn("w:ins"), qn("w:del")))
             for r in refs]
    assert kinds == [qn("w:del"), qn("w:ins")]
    assert refs[0].get(qn("w:id")) != refs[1].get(qn("w:id"))
    assert notes_view(out, REJECT) == notes_view(o) == [
        ("footnote", [NOTE_1])]
    assert notes_view(out, ACCEPT) == notes_view(m)


def test_notes_part_name_clash_uses_free_name(tmp_path):
    o = make_docx(tmp_path / "o.docx", [_fn(A, 1), C],
                  footnotes={"1": [NOTE_1]})
    m = make_docx(tmp_path / "m.docx", [A, C])
    # An unrelated part already called word/footnotes.xml (not a notes part
    # of the body).
    with zipfile.ZipFile(m, "a") as z:
        z.writestr("word/footnotes.xml", f'<x xmlns:w="{W}"/>')
    out = write_redline(compare(read_docx(o), read_docx(m)),
                        tmp_path / "out.docx")
    names = zipfile.ZipFile(out).namelist()
    assert read_back(out, "word/footnotes.xml").tag == "x"  # untouched
    assert "word/footnotes1.xml" in names
    rels = read_back(out, "word/_rels/document.xml.rels")
    assert any(r.get("Target") == "footnotes1.xml" for r in rels)
    ct = read_back(out, "[Content_Types].xml")
    assert any(e.get("PartName") == "/word/footnotes1.xml" for e in ct)
    deleted_refs = [r for r in read_back(out).iter(qn("w:footnoteReference"))
                    if any(a.tag == qn("w:del") for a in r.iterancestors())]
    assert len(deleted_refs) == 1
    assert read_docx(out).stories  # still readable


def test_relocated_move_mark_becomes_plain(tmp_path):
    # The last paragraph's mark cannot be removed; a moved paragraph's mark
    # lands on the paragraph before it (not moved text) as w:ins / w:del.
    o, m, out = _redline(tmp_path, [A, B, C, D], [A, C, D, B2])
    paras = read_back(out).find(qn("w:body")).findall(qn("w:p"))
    marks = [[etree.QName(c).localname for c in
              p.find(f"{qn('w:pPr')}/{qn('w:rPr')}")]
             if p.find(f"{qn('w:pPr')}/{qn('w:rPr')}") is not None else []
             for p in paras]
    assert marks[-1] == []
    assert "ins" in marks[-2] and "moveTo" not in marks[-2]
    assert accepted_text(out) == accepted_text(m)
    assert rejected_text(out) == accepted_text(o)


# --- Rows and cells inside content controls ------------------------------------

def _sdt(inner: str) -> str:
    return ("<w:sdt><w:sdtPr><w:alias w:val=\"Itens\"/></w:sdtPr>"
            f"<w:sdtContent>{inner}</w:sdtContent></w:sdt>")


def _sdt_cell_row(a: str, b: str) -> str:
    return (f"<w:tr><w:tc><w:p>{_txt(a)}</w:p></w:tc>"
            + _sdt(f"<w:tc><w:p>{_txt(b)}</w:p></w:tc>") + "</w:tr>")


@pytest.mark.parametrize("wrap", [
    lambda r: _sdt(r),
    lambda r: f'<w:customXml w:element="linha">{r}</w:customXml>',
    lambda r: _sdt(_sdt(r))])
def test_rows_inside_content_controls_are_compared(tmp_path, wrap):
    price_o = _row("Preço", "R$ 1.000,00")
    price_m = _row("Preço", "R$ 9.000,00")
    o, m, out = _redline(tmp_path, [A, _table(R1, wrap(price_o)), C],
                         [A, _table(R1, wrap(price_m)), C])
    cmp_ = compare(read_docx(o), read_docx(m))
    assert len(cmp_.changes) == 1
    assert accepted_text(out) == accepted_text(m)
    assert rejected_text(out) == accepted_text(o)
    assert "R$ 1.000,00" in rejected_text(out)


def test_rows_inside_content_controls_insert_delete(tmp_path):
    o, m, out = _redline(tmp_path, [A, _table(R1, _sdt(R2 + R3))],
                         [A, _table(R1, _sdt(R3 + RX))])
    assert accepted_text(out) == accepted_text(m)
    assert rejected_text(out) == accepted_text(o)


def test_cells_inside_content_controls_are_compared(tmp_path):
    o, m, out = _redline(
        tmp_path, [A, _table(R1, _sdt_cell_row("Preço", "R$ 1.000,00"))],
        [A, _table(R1, _sdt_cell_row("Preço", "R$ 9.000,00"))])
    assert accepted_text(out) == accepted_text(m)
    assert rejected_text(out) == accepted_text(o)
    assert "R$ 1.000,00" in rejected_text(out)
    o, m, out = _redline(
        tmp_path, [A, _table(R1, _sdt_cell_row("Preço", "R$ 1.000,00"))],
        [A, _table(R1)])
    assert rejected_text(out) == accepted_text(o)


def test_unresolved_list_keeps_automatic_numbering(tmp_path):
    numbering = NUMBERING.replace('w:val="decimal"/><w:lvlText w:val="%1.%2"',
                                  'w:val="ordinalText"/><w:lvlText w:val="%2"')
    o, m, out = _redline(tmp_path, [num(A), num(B, 1), num(C)],
                         [num(A), num(C), num(X, 1)], {"numbering": numbering})
    assert accepted_text(out) == numbered_text(m) == [A, C, X]
    assert rejected_text(out) == numbered_text(o) == [A, B, C]
    for p in read_back(out).iter(qn("w:p")):
        assert p.find(f"{qn('w:pPr')}/{qn('w:numPr')}") is not None

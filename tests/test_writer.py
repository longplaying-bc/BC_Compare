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
    a table row marked with a ``drop`` kind is removed.
    """
    root = copy.deepcopy(root)
    for tr in list(root.iter(qn("w:tr"))):
        trpr = tr.find(qn("w:trPr"))
        if trpr is not None and any(trpr.find(qn(t)) is not None for t in drop):
            tr.getparent().remove(tr)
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
            if p.find(f".//{qn('w:r')}") is None:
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
}


def _redline(tmp_path, orig_body, mod_body, **kw) -> tuple[Path, Path, Path]:
    o = make_docx(tmp_path / "o.docx", orig_body)
    m = make_docx(tmp_path / "m.docx", mod_body)
    out = write_redline(compare(read_docx(o), read_docx(m)),
                        tmp_path / "out.docx", **kw)
    return o, m, out


# --- Tests -------------------------------------------------------------------

@pytest.mark.parametrize("case", sorted(PAIRS))
def test_accept_all_equals_modified(tmp_path, case):
    o, m, out = _redline(tmp_path, *PAIRS[case])
    assert accepted_text(out) == accepted_text(m)


@pytest.mark.parametrize("case", sorted(PAIRS))
def test_reject_all_equals_original(tmp_path, case):
    o, m, out = _redline(tmp_path, *PAIRS[case])
    assert rejected_text(out) == accepted_text(o)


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


def test_deleted_references_to_original_parts_are_dropped(tmp_path):
    # Deleted text may not point at notes/relationships of the original
    # package; the modified side's own references are kept.
    fn = ('<w:p><w:r><w:t xml:space="preserve">{} </w:t></w:r>'
          '<w:r><w:footnoteReference w:id="{}"/></w:r></w:p>')
    note = {"1": ["Nota do original."]}
    o = make_docx(tmp_path / "o.docx", [A, fn.format(B, 1), fn.format(C, 1)],
                  footnotes=note)
    m = make_docx(tmp_path / "m.docx", [A, fn.format(C + " Alterada.", 1)],
                  footnotes=note)
    out = write_redline(compare(read_docx(o), read_docx(m)),
                        tmp_path / "out.docx")
    root = read_back(out)
    refs = list(root.iter(qn("w:footnoteReference")))
    assert len(refs) == 1
    assert not any(a.tag == qn("w:del") for a in refs[0].iterancestors())
    assert rejected_text(out) == accepted_text(o)
    assert accepted_text(out) == accepted_text(m)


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

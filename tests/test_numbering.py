from lxml import etree

from bc_compare.docx_reader import read_docx
from bc_compare.numbering import NumberingResolver
from bc_compare.ooxml import NS, qn
from tests.docx_factory import make_docx

W = NS["w"]


def lvl(i, fmt="decimal", text="%1.", start=None, extra=""):
    s = f'<w:start w:val="{start}"/>' if start is not None else ""
    return (f'<w:lvl w:ilvl="{i}">{s}<w:numFmt w:val="{fmt}"/>'
            f'<w:lvlText w:val="{text}"/>{extra}</w:lvl>')


def absnum(aid, *lvls):
    return f'<w:abstractNum w:abstractNumId="{aid}">{"".join(lvls)}</w:abstractNum>'


def num(nid, aid, override=""):
    return (f'<w:num w:numId="{nid}"><w:abstractNumId w:val="{aid}"/>'
            f'{override}</w:num>')


def labels(tmp_path, body, numbering, styles=None):
    path = make_docx(tmp_path / "d.docx", body, numbering=numbering, styles=styles)
    return [p.number for p in read_docx(path).stories["body"].blocks]


def items(*levels, nid=1):
    return [{"runs": [("x", None)], "num": (nid, i)} for i in levels]


def test_decimal_sequence(tmp_path):
    n = absnum(0, lvl(0)) + num(1, 0)
    assert labels(tmp_path, items(0, 0, 0), n) == ["1.", "2.", "3."]


def test_multilevel(tmp_path):
    n = absnum(0, lvl(0), lvl(1, text="%1.%2")) + num(1, 0)
    assert labels(tmp_path, items(0, 1, 1, 0, 1), n) == [
        "1.", "1.1", "1.2", "2.", "2.1"]


def test_formats(tmp_path):
    n = (absnum(0, lvl(0, "lowerLetter", "(%1)")) + num(1, 0)
         + absnum(1, lvl(0, "upperRoman", "%1")) + num(2, 1)
         + absnum(2, lvl(0, "decimalZero", "%1")) + num(3, 2))
    body = items(0, 0, nid=1) + items(0, 0, nid=2) + items(0, nid=3)
    assert labels(tmp_path, body, n) == ["(a)", "(b)", "I", "II", "01"]


def test_start_and_override(tmp_path):
    n = (absnum(0, lvl(0, start=5)) + num(1, 0)
         + num(2, 0, '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="10"/>'
                     '</w:lvlOverride>'))
    body = items(0, nid=1) + items(0, nid=2)
    assert labels(tmp_path, body, n) == ["5.", "10."]


def test_style_based_numbering(tmp_path):
    n = absnum(0, lvl(0)) + num(1, 0)
    styles = ('<w:style w:type="paragraph" w:styleId="Clausula"><w:name w:val="C"/>'
              '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>'
              '<w:style w:type="paragraph" w:styleId="Sub"><w:name w:val="S"/>'
              '<w:basedOn w:val="Clausula"/></w:style>')
    body = [{"style": "Clausula", "runs": [("a", None)]},
            {"style": "Sub", "runs": [("b", None)]}, "plain"]
    assert labels(tmp_path, body, n, styles) == ["1.", "2.", None]


def test_bullet_is_none(tmp_path):
    n = absnum(0, lvl(0, "bullet", "•")) + num(1, 0)
    assert labels(tmp_path, items(0), n) == [None]


def test_numid_zero_disables(tmp_path):
    n = absnum(0, lvl(0)) + num(1, 0)
    assert labels(tmp_path, items(0, nid=0), n) == [None]


def test_reader_sets_number(tmp_path):
    n = absnum(0, lvl(0)) + num(1, 0)
    body = [{"runs": [("Primeira", None)], "num": (1, 0)}, "Sem numero",
            {"runs": [("Segunda", None)], "num": (1, 0)}]
    path = make_docx(tmp_path / "d.docx", body, numbering=n)
    paras = read_docx(path).stories["body"].blocks
    assert [p.number for p in paras] == ["1.", None, "2."]
    assert [p.text for p in paras] == ["Primeira", "Sem numero", "Segunda"]


def _restart_labels(tmp_path, restart):
    extra = "" if restart is None else f'<w:lvlRestart w:val="{restart}"/>'
    n = absnum(0, lvl(0), lvl(1, text="%1.%2"),
               lvl(2, text="%3)", extra=extra)) + num(1, 0)
    # level 3 counts, then level 2 advances, level 3 again, level 1 advances, level 3 again
    return labels(tmp_path, items(0, 1, 2, 1, 2, 0, 1, 2), n)


def test_lvlrestart_default_restarts_on_any_shallower(tmp_path):
    assert _restart_labels(tmp_path, None) == [
        "1.", "1.1", "1)", "1.2", "1)", "2.", "2.1", "1)"]


def test_lvlrestart_zero_never_restarts(tmp_path):
    assert _restart_labels(tmp_path, 0) == [
        "1.", "1.1", "1)", "1.2", "2)", "2.", "2.1", "3)"]


def test_lvlrestart_one_restarts_only_after_level_one(tmp_path):
    # advancing level 2 must NOT restart level 3; advancing level 1 must
    assert _restart_labels(tmp_path, 1) == [
        "1.", "1.1", "1)", "1.2", "2)", "2.", "2.1", "1)"]


def test_lvlrestart_two_restarts_after_level_two_or_one(tmp_path):
    assert _restart_labels(tmp_path, 2) == [
        "1.", "1.1", "1)", "1.2", "1)", "2.", "2.1", "1)"]


def test_level_ppr_returns_level_indent():
    numbering = etree.fromstring(
        f'<w:numbering xmlns:w="{W}">'
        + absnum(0, lvl(0, extra='<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'))
        + num(1, 0) + "</w:numbering>")
    p = etree.fromstring(
        f'<w:p xmlns:w="{W}"><w:pPr><w:numPr><w:ilvl w:val="0"/>'
        '<w:numId w:val="1"/></w:numPr></w:pPr></w:p>')
    r = NumberingResolver(numbering, None)
    ppr = r.level_ppr(p)
    assert ppr.find(qn("w:ind")).get(qn("w:left")) == "720"
    assert r.label(p) == "1."  # level_ppr did not advance the counter
    assert r.level_ppr(etree.fromstring(f'<w:p xmlns:w="{W}"/>')) is None


def test_table_cell_paragraphs_numbered_in_document_order(tmp_path):
    n = absnum(0, lvl(0)) + num(1, 0)
    numbered = lambda t: {"runs": [(t, None)], "num": (1, 0)}
    cell = ('<w:tbl><w:tr><w:tc><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/>'
            '<w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>B</w:t></w:r></w:p>'
            '</w:tc></w:tr></w:tbl>')
    path = make_docx(tmp_path / "d.docx", [numbered("A"), cell, numbered("C")],
                     numbering=n)
    blocks = read_docx(path).stories["body"].blocks
    assert blocks[0].number == "1."
    assert blocks[1].rows[0].cells[0][0].number == "2."
    assert blocks[2].number == "3."


def test_islgl_renders_every_level_as_decimal(tmp_path):
    # "ARTIGO I" with a legal sub-level: Word shows "1.01", not "I.01".
    n = absnum(0, lvl(0, "upperRoman", "ARTIGO %1"),
               lvl(1, "decimalZero", "%1.%2", extra="<w:isLgl/>")) + num(1, 0)
    assert labels(tmp_path, items(0, 1, 1, 0, 1), n) == [
        "ARTIGO I", "1.01", "1.02", "ARTIGO II", "2.01"]


def test_numfmt_none_shows_no_number(tmp_path):
    n = absnum(0, lvl(0, "none", "%1"), lvl(1, text="%2.")) + num(1, 0)
    assert labels(tmp_path, items(0, 1), n) == ["", "1."]


def test_unsupported_format_leaves_whole_list_unresolved(tmp_path):
    # ordinalText and friends cannot be rendered: every paragraph of the
    # list keeps Word's automatic numbering (no label at all).
    n = (absnum(0, lvl(0), lvl(1, "ordinalText", "%2")) + num(1, 0)
         + absnum(1, lvl(0)) + num(2, 1))
    body = items(0, 1, 0) + items(0, nid=2)
    assert labels(tmp_path, body, n) == [None, None, None, "1."]


def test_level_redefinition_leaves_list_unresolved(tmp_path):
    override = ('<w:lvlOverride w:ilvl="0">' + lvl(0, "upperLetter", "%1)")
                + "</w:lvlOverride>")
    n = absnum(0, lvl(0)) + num(1, 0) + num(2, 0, override)
    body = items(0, nid=1) + items(0, nid=2)
    assert labels(tmp_path, body, n) == [None, None]


def test_unresolved_list_is_still_numbered(tmp_path):
    n = absnum(0, lvl(0, "cardinalText", "%1")) + num(1, 0)
    path = make_docx(tmp_path / "d.docx", items(0), numbering=n)
    doc = read_docx(path)
    res = NumberingResolver(doc.xml["word/numbering.xml"], None)
    p = doc.stories["body"].blocks[0].element
    assert res.is_numbered(p) and res.label(p) is None

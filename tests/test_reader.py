from lxml import etree

from bc_compare.docx_reader import read_docx, story_note_id
from bc_compare.model import Table
from bc_compare.ooxml import qn
from tests.docx_factory import make_docx


def _blocks(doc):
    return doc.stories["body"].blocks


def test_reads_paragraph_text(tmp_path):
    p = make_docx(tmp_path / "a.docx", ["Cláusula 1. Objeto", "Segundo parágrafo"])
    doc = read_docx(p)
    assert [b.text for b in _blocks(doc)] == ["Cláusula 1. Objeto", "Segundo parágrafo"]
    assert _blocks(doc)[1].uid == "body:1"


def test_runs_keep_formatting(tmp_path):
    p = make_docx(tmp_path / "a.docx",
                  [{"runs": [("bold", {"b": True}), (" normal", {})]}])
    runs = _blocks(read_docx(p))[0].runs
    assert runs[0].rpr.find(qn("w:b")) is not None
    assert runs[1].rpr is None


def test_special_tokens(tmp_path):
    xml = ('<w:p><w:r><w:t>a</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>b</w:t></w:r>'
           '<w:r><w:br/></w:r><w:r><w:t>c</w:t></w:r>'
           '<w:r><w:footnoteReference w:id="1"/></w:r></w:p>')
    para = _blocks(read_docx(make_docx(tmp_path / "a.docx", [xml])))[0]
    assert para.text == "a\tb\nc\ufffc"
    assert para.runs[-1].special is not None
    assert para.runs[1].special is not None
    assert para.runs[0].special is None


def test_reads_text_inside_wrappers(tmp_path):
    xml = ('<w:p><w:r><w:t>0</w:t></w:r>'
           '<w:hyperlink w:anchor="x"><w:r><w:t>1</w:t></w:r></w:hyperlink>'
           '<w:sdt><w:sdtContent><w:r><w:t>2</w:t></w:r></w:sdtContent></w:sdt>'
           '<w:smartTag w:uri="u" w:element="e"><w:r><w:t>3</w:t></w:r></w:smartTag>'
           '<w:fldSimple w:instr="PAGE"><w:r><w:t>4</w:t></w:r></w:fldSimple></w:p>')
    para = _blocks(read_docx(make_docx(tmp_path / "a.docx", [xml])))[0]
    assert para.text == "01234"


def test_reads_existing_tracked_changes_as_accepted(tmp_path):
    xml = ('<w:p><w:ins w:id="1" w:author="x"><w:r><w:t>novo</w:t></w:r></w:ins>'
           '<w:del w:id="2" w:author="x"><w:r><w:delText>velho</w:delText></w:r></w:del>'
           '<w:moveFrom w:id="3" w:author="x"><w:r><w:t>saiu</w:t></w:r></w:moveFrom></w:p>')
    para = _blocks(read_docx(make_docx(tmp_path / "a.docx", [xml])))[0]
    assert para.text == "novo"


def test_style_and_package_parts(tmp_path):
    p = make_docx(tmp_path / "a.docx", [{"runs": [("T", {})], "style": "Heading1"}])
    doc = read_docx(p)
    assert _blocks(doc)[0].style == "Heading1"
    assert "word/document.xml" in doc.parts
    assert isinstance(doc.xml["word/document.xml"], etree._Element)
    assert doc.stories["body"].part_name == "word/document.xml"


def _tbl(*rows):
    def cell(t):
        return f'<w:tc><w:p><w:r><w:t>{t}</w:t></w:r></w:p></w:tc>'
    return "<w:tbl>" + "".join(
        "<w:tr>" + "".join(cell(c) for c in r) + "</w:tr>" for r in rows) + "</w:tbl>"


def test_reads_table_cells(tmp_path):
    p = make_docx(tmp_path / "a.docx", [_tbl(["A", "B"], ["C", "D"]), "depois"])
    blocks = _blocks(read_docx(p))
    table = blocks[0]
    assert isinstance(table, Table)
    assert table.rows[1].cells[0][0].text == "C"
    assert table.rows[1].cells[0][0].uid == "body:t0r1c0p0"
    assert [[p.text for p in c] for c in table.rows[1].cells] == [["C"], ["D"]]
    assert blocks[1].uid == "body:0"


def test_nested_table_flattened_into_cell(tmp_path):
    inner = _tbl(["X", "Y"])
    xml = ('<w:tbl><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p>'
           + inner + '</w:tc></w:tr></w:tbl>')
    table = _blocks(read_docx(make_docx(tmp_path / "a.docx", [xml])))[0]
    assert [p.text for p in table.rows[0].cells[0]] == ["A", "X", "Y"]


def test_reads_header_and_footer(tmp_path):
    p = make_docx(tmp_path / "a.docx", ["corpo"], headers=[["Confidencial"]],
                  footers=[["Página"]])
    doc = read_docx(p)
    h, f = doc.stories["header:default:0"], doc.stories["footer:default:0"]
    assert (h.label, f.label) == ("Cabeçalho", "Rodapé")
    assert h.blocks[0].text == "Confidencial"
    assert f.blocks[0].text == "Página"
    assert h.part_name == "word/header1.xml"
    assert h.element.tag == qn("w:hdr")
    assert h.blocks[0].number is None


def test_header_types_and_sections(tmp_path):
    sect1 = ('<w:p><w:pPr><w:sectPr><w:headerReference w:type="first" '
             'r:id="rIdheader1"/></w:sectPr></w:pPr></w:p>')
    p = make_docx(tmp_path / "a.docx", [sect1, "x"],
                  headers=[["Primeira"], ["Padrão"]])
    keys = list(read_docx(p).stories)
    assert "header:first:0" in keys
    assert "header:default:1" in keys


def test_reads_footnotes_in_reference_order(tmp_path):
    ref = lambda i: f'<w:r><w:footnoteReference w:id="{i}"/></w:r>'
    body = [f'<w:p><w:r><w:t>a</w:t></w:r>{ref(5)}{ref(2)}</w:p>']
    p = make_docx(tmp_path / "a.docx", body,
                  footnotes={2: ["Segunda"], 5: ["Quinta"], 0: ["sep"], 9: ["orfã"]},
                  note_types={0: "separator"})
    doc = read_docx(p)
    n1, n2 = doc.stories["footnote:1"], doc.stories["footnote:2"]
    assert n1.blocks[0].text == "Quinta" and n1.label == "Nota de rodapé 1"
    assert n2.blocks[0].text == "Segunda"
    assert "footnote:3" not in doc.stories
    assert story_note_id(n1) == "5"
    assert n1.element.tag == qn("w:footnote")
    assert n1.part_name == "word/footnotes.xml"
    assert story_note_id(doc.stories["body"]) is None


def test_reads_endnotes(tmp_path):
    body = ['<w:p><w:r><w:endnoteReference w:id="3"/></w:r></w:p>']
    p = make_docx(tmp_path / "a.docx", body, endnotes={3: ["Fim"]})
    st = read_docx(p).stories["endnote:1"]
    assert st.blocks[0].text == "Fim" and st.label == "Nota de fim 1"
    assert story_note_id(st) == "3"


def test_hyphens_and_ptab_become_text(tmp_path):
    xml = ('<w:p><w:r><w:t>a</w:t><w:noBreakHyphen/><w:t>b</w:t><w:softHyphen/>'
           '<w:t>c</w:t><w:ptab w:relativeTo="margin" w:alignment="right" '
           'w:leader="none"/></w:r></w:p>')
    para = _blocks(read_docx(make_docx(tmp_path / "a.docx", [xml])))[0]
    assert para.text == "a‑b­c\t"
    assert [r.special is not None for r in para.runs] == [False, True, False, True, False, True]

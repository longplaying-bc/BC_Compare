from lxml import etree

from bc_compare.docx_reader import read_docx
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

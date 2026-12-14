"""Objects: images, charts, symbols and equations are compared by content,
and deleted ones survive Reject All."""
from __future__ import annotations

import hashlib
import posixpath
import zipfile

import pytest
from lxml import etree

from bc_compare.differ import compare
from bc_compare.docx_reader import read_docx
from bc_compare.model import Comment
from bc_compare.ooxml import NS, load_package, qn, save_package
from bc_compare.redline_writer import redline_text, write_redline
from bc_compare.render import changes_json
from tests.docx_factory import make_docx
from tests.test_writer import ACCEPT, REJECT, _resolve, _txt, read_back

R = NS["r"]
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
REL_IMAGE = f"{R}/image"
REL_CHART = f"{R}/chart"
REL_PACKAGE = f"{R}/package"
CHART_CT = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"

PNG_1 = b"\x89PNG\r\n\x1a\n" + b"imagem-um" * 5
PNG_2 = b"\x89PNG\r\n\x1a\n" + b"imagem-dois" * 5

TEXT = "Segue abaixo a planta do imóvel objeto da locação."
AFTER = "As partes declaram conhecer o imóvel."


def drawing(rid: str, doc_id: int = 1, name: str = "Imagem 1") -> str:
    return (f'<w:r><w:drawing><wp:inline xmlns:wp="{WP}">'
            f'<wp:extent cx="952500" cy="952500"/>'
            f'<wp:docPr id="{doc_id}" name="{name}"/>'
            f'<a:graphic xmlns:a="{A_NS}"><a:graphicData uri="{PIC}">'
            f'<pic:pic xmlns:pic="{PIC}"><pic:nvPicPr>'
            f'<pic:cNvPr id="0" name="{name}.png"/><pic:cNvPicPr/>'
            f'</pic:nvPicPr><pic:blipFill><a:blip r:embed="{rid}"/>'
            '</pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic>'
            '</wp:inline></w:drawing></w:r>')


def chart(rid: str, doc_id: int = 5) -> str:
    return (f'<w:r><w:drawing><wp:inline xmlns:wp="{WP}">'
            f'<wp:extent cx="952500" cy="952500"/>'
            f'<wp:docPr id="{doc_id}" name="Gráfico 1"/>'
            f'<a:graphic xmlns:a="{A_NS}"><a:graphicData uri="{C_NS}">'
            f'<c:chart xmlns:c="{C_NS}" r:id="{rid}"/></a:graphicData>'
            '</a:graphic></wp:inline></w:drawing></w:r>')


def para(*inner: str) -> str:
    return "<w:p>" + "".join(inner) + "</w:p>"


def add_parts(path, files: dict[str, bytes], rels: list[tuple[str, str, str]],
              *, defaults: dict[str, str] | None = None,
              overrides: dict[str, str] | None = None,
              part_rels: dict[str, list[tuple[str, str, str]]] | None = None):
    """Add binary parts, body relationships and content types to a .docx."""
    parts = load_package(path)
    parts.update(files)
    rels_xml = parts["word/_rels/document.xml.rels"].decode()
    rels_xml = rels_xml.replace("</Relationships>", "".join(
        f'<Relationship Id="{i}" Type="{t}" Target="{tg}"/>'
        for i, t, tg in rels) + "</Relationships>")
    parts["word/_rels/document.xml.rels"] = rels_xml.encode()
    for name, items in (part_rels or {}).items():
        d, b = posixpath.split(name)
        parts[f"{d}/_rels/{b}.rels"] = (
            f'<Relationships xmlns="{NS["rel"]}">' + "".join(
                f'<Relationship Id="{i}" Type="{t}" Target="{tg}"/>'
                for i, t, tg in items) + "</Relationships>").encode()
    types = parts["[Content_Types].xml"].decode()
    extra = "".join(f'<Default Extension="{e}" ContentType="{c}"/>'
                    for e, c in (defaults or {}).items())
    extra += "".join(f'<Override PartName="/{n}" ContentType="{c}"/>'
                     for n, c in (overrides or {}).items())
    parts["[Content_Types].xml"] = types.replace("</Types>",
                                                 extra + "</Types>").encode()
    save_package(parts, path)
    return path


def image_doc(path, body, images: dict[str, bytes]):
    """A .docx whose body uses images ``{rId: bytes}`` (media/imageN.png)."""
    make_docx(path, body)
    files, rels = {}, []
    for k, (rid, data) in enumerate(images.items(), 1):
        files[f"word/media/image{k}.png"] = data
        rels.append((rid, REL_IMAGE, f"media/image{k}.png"))
    return add_parts(path, files, rels, defaults={"png": "image/png"})


def _rels(parts: dict[str, bytes], part: str) -> dict[str, str]:
    d, b = posixpath.split(part)
    name = f"{d}/_rels/{b}.rels"
    if name not in parts:
        return {}
    root = etree.fromstring(parts[name])
    return {r.get("Id"): posixpath.normpath(posixpath.join(d, r.get("Target")))
            for r in root}


def object_view(path, side=ACCEPT, part="word/document.xml") -> list[str]:
    """Body paragraphs after Accept/Reject All as text with objects:
    images as "[img:<hash of the image bytes>]", charts as
    "[chart:<hash of the chart part>]", symbols as "[sym:<char>]" and
    equations as "[eq:<text>]"."""
    parts = load_package(path)
    rels = _rels(parts, part)
    root = _resolve(read_back(path, part), *side)

    def digest(rid):
        return hashlib.sha1(parts[rels[rid]]).hexdigest()[:8]

    out = []
    for p in root.iter(qn("w:p")):
        if any(a.tag == f"{{{M}}}oMath" for a in p.iterancestors()):
            continue
        text = []
        for el in p.iter():
            if any(a.tag == f"{{{M}}}oMath" for a in el.iterancestors()):
                continue
            if el.tag in (qn("w:t"), qn("w:delText")):
                text.append(el.text or "")
            elif el.tag == f"{{{A_NS}}}blip":
                text.append(f"[img:{digest(el.get(f'{{{R}}}embed'))}]")
            elif el.tag == f"{{{C_NS}}}chart":
                text.append(f"[chart:{digest(el.get(f'{{{R}}}id'))}]")
            elif el.tag == qn("w:sym"):
                text.append(f"[sym:{el.get(qn('w:char'))}]")
            elif el.tag == f"{{{M}}}oMath":
                text.append("[eq:" + "".join(
                    t.text or "" for t in el.iter(f"{{{M}}}t")) + "]")
        out.append("".join(text))
    return out


def _redline(tmp_path, o, m, **kw):
    cmp_ = compare(read_docx(o), read_docx(m))
    return cmp_, write_redline(cmp_, tmp_path / "out.docx", **kw)


def _h(data):
    return hashlib.sha1(data).hexdigest()[:8]


# --- images compared by content ------------------------------------------------

def test_replaced_image_is_a_change(tmp_path):
    body = [para(_txt(TEXT)), para(drawing("rIdImg")), AFTER]
    o = image_doc(tmp_path / "o.docx", body, {"rIdImg": PNG_1})
    m = image_doc(tmp_path / "m.docx", body, {"rIdImg": PNG_2})
    cmp_, out = _redline(tmp_path, o, m)
    assert len(cmp_.changes) == 1
    assert object_view(out, ACCEPT) == object_view(m) == [
        TEXT, f"[img:{_h(PNG_2)}]", AFTER]
    assert object_view(out, REJECT) == object_view(o) == [
        TEXT, f"[img:{_h(PNG_1)}]", AFTER]


def test_same_image_with_other_ids_is_equal(tmp_path):
    o = image_doc(tmp_path / "o.docx",
                  [para(_txt(TEXT), drawing("rIdA", 1, "Imagem 1"))],
                  {"rIdA": PNG_1})
    m = image_doc(tmp_path / "m.docx",
                  [para(_txt(TEXT), drawing("rIdB", 7, "Picture 3"))],
                  {"rIdB": PNG_1})
    cmp_, out = _redline(tmp_path, o, m)
    assert cmp_.changes == []


def test_swapped_symbol_is_a_change(tmp_path):
    def sym(ch):
        return f'<w:r><w:sym w:font="Wingdings" w:char="{ch}"/></w:r>'
    o = make_docx(tmp_path / "o.docx", [para(sym("F0A8"), _txt(" Aceito")), AFTER])
    m = make_docx(tmp_path / "m.docx", [para(sym("F0FE"), _txt(" Aceito")), AFTER])
    cmp_, out = _redline(tmp_path, o, m)
    assert len(cmp_.changes) == 1
    assert object_view(out, ACCEPT) == ["[sym:F0FE] Aceito", AFTER]
    assert object_view(out, REJECT) == ["[sym:F0A8] Aceito", AFTER]


# --- equations -----------------------------------------------------------------

def equation(text: str) -> str:
    return (f'<m:oMath xmlns:m="{M}"><m:r><m:t>{text}</m:t></m:r></m:oMath>')


def test_changed_equation_is_replaced(tmp_path):
    o = make_docx(tmp_path / "o.docx",
                  [para(_txt("Fórmula de reajuste: "), equation("V=P×1,05")),
                   AFTER])
    m = make_docx(tmp_path / "m.docx",
                  [para(_txt("Fórmula de reajuste: "), equation("V=P×1,10")),
                   AFTER])
    cmp_, out = _redline(tmp_path, o, m)
    assert [c.kind for c in cmp_.changes] == ["replace"]
    assert object_view(out, ACCEPT) == [
        "Fórmula de reajuste: [eq:V=P×1,10]", AFTER]
    assert object_view(out, REJECT) == [
        "Fórmula de reajuste: [eq:V=P×1,05]", AFTER]
    js = changes_json(cmp_)
    assert "[equação]" in str(js[0]["trechos"])


def test_equation_paragraph_inserted_and_deleted(tmp_path):
    eq_para = (f'<w:p><m:oMathPara xmlns:m="{M}">{equation("x=1")}'
               '</m:oMathPara></w:p>')
    o = make_docx(tmp_path / "o.docx", [TEXT, eq_para, AFTER])
    m = make_docx(tmp_path / "m.docx", [TEXT, AFTER])
    cmp_, out = _redline(tmp_path, o, m)
    assert object_view(out, ACCEPT) == [TEXT, AFTER]
    assert object_view(out, REJECT) == [TEXT, "[eq:x=1]", AFTER]
    cmp_, out = _redline(tmp_path, m, o)
    assert object_view(out, ACCEPT) == [TEXT, "[eq:x=1]", AFTER]
    assert object_view(out, REJECT) == [TEXT, AFTER]


def test_equal_equation_is_kept(tmp_path):
    body_o = [para(_txt("Cálculo: "), equation("a+b"), _txt(" fim.")), AFTER]
    body_m = [para(_txt("Cálculo: "), equation("a+b"), _txt(" final.")), AFTER]
    o = make_docx(tmp_path / "o.docx", body_o)
    m = make_docx(tmp_path / "m.docx", body_m)
    cmp_, out = _redline(tmp_path, o, m)
    assert object_view(out, ACCEPT) == ["Cálculo: [eq:a+b] final.", AFTER]
    assert object_view(out, REJECT) == ["Cálculo: [eq:a+b] fim.", AFTER]


def test_comment_over_equation(tmp_path):
    o = make_docx(tmp_path / "o.docx", [para(_txt("Valor "), equation("x"),
                                             _txt(" antigo.")), AFTER])
    m = make_docx(tmp_path / "m.docx", [para(_txt("Valor "), equation("x"),
                                             _txt(" novo.")), AFTER])
    cmp_ = compare(read_docx(o), read_docx(m))
    op = cmp_.stories["body"][0]
    text = redline_text(op)
    start = text.index("￼")
    c = Comment(id=0, uid="m:" + op.mod.uid, start=start, end=start + 3,
                text="Conferir")
    out = write_redline(cmp_, tmp_path / "out.docx", comments=[c])
    root = read_back(out)
    assert root.find(f".//{qn('w:commentRangeStart')}") is not None
    assert object_view(out, ACCEPT)[0] == "Valor [eq:x] novo."


# --- deleted objects survive Reject All ----------------------------------------

def _doc_ids(path) -> list[str]:
    parts = load_package(path)
    out = []
    for name, data in parts.items():
        if name.endswith(".xml") and name.startswith("word/"):
            root = etree.fromstring(data)
            out += [d.get("id") for d in root.iter(f"{{{WP}}}docPr")]
    return out


def _check_package(path):
    """Every relationship target exists and has a content type."""
    parts = load_package(path)
    types = etree.fromstring(parts["[Content_Types].xml"])
    defaults = {d.get("Extension").lower() for d in types
                if d.tag.endswith("Default")}
    overrides = {o.get("PartName").lstrip("/") for o in types
                 if o.tag.endswith("Override")}
    for name in parts:
        if not name.endswith(".rels"):
            continue
        folder = posixpath.dirname(posixpath.dirname(name))
        for rel in etree.fromstring(parts[name]):
            if rel.get("TargetMode") == "External":
                continue
            target = posixpath.normpath(posixpath.join(folder,
                                                       rel.get("Target")))
            assert target in parts, (name, target)
            assert (target in overrides or posixpath.splitext(target)[1]
                    .lstrip(".").lower() in defaults), target
    ids = _doc_ids(path)
    assert len(ids) == len(set(ids)), ids


def test_deleted_image_paragraph(tmp_path):
    o = image_doc(tmp_path / "o.docx",
                  [TEXT, para(drawing("rIdImg", 3)), AFTER], {"rIdImg": PNG_1})
    # The modified document has its own image elsewhere (same docPr id);
    # the original's image is deleted.
    m_body = [TEXT, AFTER, para(drawing("rIdOther", 3))]
    m = image_doc(tmp_path / "m.docx", m_body, {"rIdOther": PNG_2})
    cmp_, out = _redline(tmp_path, o, m)
    assert object_view(out, ACCEPT) == object_view(m)
    assert object_view(out, REJECT) == object_view(o) == [
        TEXT, f"[img:{_h(PNG_1)}]", AFTER]
    _check_package(out)
    js = changes_json(cmp_)
    deleted = [c for c in js if c["kind"] == "delete"]
    assert deleted and deleted[0]["old_text"] == "[imagem]"
    assert "[imagem]" in str(deleted[0]["trechos"])


def test_deleted_image_inside_modified_paragraph(tmp_path):
    o = image_doc(tmp_path / "o.docx",
                  [para(_txt("Logotipo "), drawing("rIdImg"), _txt(" da empresa."))],
                  {"rIdImg": PNG_1})
    m = make_docx(tmp_path / "m.docx", [para(_txt("Logotipo da empresa."))])
    cmp_, out = _redline(tmp_path, o, m)
    assert object_view(out, ACCEPT) == ["Logotipo da empresa."]
    assert object_view(out, REJECT) == [
        f"Logotipo [img:{_h(PNG_1)}] da empresa."]
    _check_package(out)


def test_moved_paragraph_with_image(tmp_path):
    moved = para(_txt("Planta baixa do imóvel locado, conforme anexo: "),
                 drawing("rIdImg", 2))
    o = image_doc(tmp_path / "o.docx", [moved, TEXT, AFTER, "Fim."],
                  {"rIdImg": PNG_1})
    m = image_doc(tmp_path / "m.docx", [TEXT, AFTER, moved, "Fim."],
                  {"rIdImg": PNG_1})
    cmp_, out = _redline(tmp_path, o, m)
    assert [c.kind for c in cmp_.changes] == ["move"]
    assert object_view(out, ACCEPT) == object_view(m)
    assert object_view(out, REJECT) == object_view(o)
    _check_package(out)


def test_deleted_chart_is_copied_with_its_parts(tmp_path):
    chart_xml = (f'<c:chartSpace xmlns:c="{C_NS}" xmlns:r="{R}">'
                 '<c:externalData r:id="rIdData"/></c:chartSpace>').encode()
    o = make_docx(tmp_path / "o.docx", [TEXT, para(chart("rIdChart")), AFTER])
    add_parts(o, {"word/charts/chart1.xml": chart_xml,
                  "word/embeddings/Planilha1.xlsx": b"PK-planilha"},
              [("rIdChart", REL_CHART, "charts/chart1.xml")],
              defaults={"xlsx": "application/vnd.openxmlformats-"
                                "officedocument.spreadsheetml.sheet"},
              overrides={"word/charts/chart1.xml": CHART_CT},
              part_rels={"word/charts/chart1.xml": [
                  ("rIdData", REL_PACKAGE, "../embeddings/Planilha1.xlsx")]})
    m = make_docx(tmp_path / "m.docx", [TEXT, AFTER])
    cmp_, out = _redline(tmp_path, o, m)
    assert object_view(out, REJECT) == object_view(o) == [
        TEXT, f"[chart:{_h(chart_xml)}]", AFTER]
    assert object_view(out, ACCEPT) == [TEXT, AFTER]
    _check_package(out)
    parts = load_package(out)
    copies = [n for n in parts if n.startswith("word/embeddings/")]
    assert len(copies) == 1 and parts[copies[0]] == b"PK-planilha"
    assert "[gráfico]" in str(changes_json(cmp_))


def test_deleted_image_in_header(tmp_path):
    o = make_docx(tmp_path / "o.docx", [TEXT],
                  headers=[[para(_txt("Timbre "), drawing("rIdLogo"))]])
    parts = load_package(o)
    parts["word/media/logo.png"] = PNG_1
    parts["word/_rels/header1.xml.rels"] = (
        f'<Relationships xmlns="{NS["rel"]}"><Relationship Id="rIdLogo" '
        f'Type="{REL_IMAGE}" Target="media/logo.png"/></Relationships>'
    ).encode()
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        b"</Types>", b'<Default Extension="png" ContentType="image/png"/>'
                     b"</Types>")
    save_package(parts, o)
    m = make_docx(tmp_path / "m.docx", [TEXT], headers=[["Timbre"]])
    cmp_, out = _redline(tmp_path, o, m)
    assert object_view(out, REJECT, "word/header1.xml") == [
        f"Timbre [img:{_h(PNG_1)}]"]
    assert object_view(out, ACCEPT, "word/header1.xml") == ["Timbre"]
    _check_package(out)


def test_deleted_object_without_its_part_is_a_visible_placeholder(tmp_path):
    o = image_doc(tmp_path / "o.docx",
                  [para(_txt("Assinatura: "), drawing("rIdImg")), AFTER],
                  {"rIdImg": PNG_1})
    parts = load_package(o)
    del parts["word/media/image1.png"]
    save_package(parts, o)
    m = make_docx(tmp_path / "m.docx", [para(_txt("Assinatura: ")), AFTER])
    cmp_, out = _redline(tmp_path, o, m)
    rejected = object_view(out, REJECT)
    assert rejected == ["Assinatura: [objeto removido]", AFTER]
    assert object_view(out, ACCEPT) == ["Assinatura: ", AFTER]
    # The placeholder counts as the object's one character for comments.
    op = cmp_.stories["body"][0]
    text = redline_text(op)
    start = text.index("￼")
    c = Comment(id=0, uid="m:" + op.mod.uid, start=start, end=start + 1,
                text="?")
    write_redline(cmp_, tmp_path / "c.docx", comments=[c])


def test_deleted_row_drops_paragraph_ids(tmp_path):
    w14 = "http://schemas.microsoft.com/office/word/2010/wordml"
    row = (f'<w:tr xmlns:w14="{w14}" w14:paraId="1A2B3C4D" '
           'w14:textId="77777777"><w:tc><w:p>' + _txt("Linha removida")
           + "</w:p></w:tc></w:tr>")
    keep = "<w:tr><w:tc><w:p>" + _txt("Linha mantida") + "</w:p></w:tc></w:tr>"
    tbl = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>{}</w:tbl>'
    o = make_docx(tmp_path / "o.docx", [tbl.format(keep + row), AFTER])
    m = make_docx(tmp_path / "m.docx", [tbl.format(keep), AFTER])
    cmp_, out = _redline(tmp_path, o, m)
    assert b"1A2B3C4D" not in zipfile.ZipFile(out).read("word/document.xml")

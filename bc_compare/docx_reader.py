"""Read a .docx into the model. Existing revisions are read as accepted."""
from __future__ import annotations

from pathlib import Path

from lxml import etree

from .numbering import NumberingResolver
from .model import Document, Para, Run, Story
from .ooxml import load_package, qn

OBJECT = "￼"

# Containers whose children are read as if inline (ins/moveTo are "accepted").
_WRAPPERS = {qn(t) for t in (
    "w:hyperlink", "w:sdt", "w:sdtContent", "w:smartTag", "w:fldSimple",
    "w:ins", "w:moveTo", "w:customXml", "w:dir", "w:bdo")}
# Never read: deleted content and paragraph/proofing properties.
_SKIPPED = {qn(t) for t in ("w:del", "w:moveFrom", "w:pPr")}
_TOKEN_TAGS = {qn(f"w:{t}"): OBJECT for t in (
    "footnoteReference", "endnoteReference", "drawing", "pict", "fldChar",
    "object", "sym", "commentReference")}
_TOKEN_TAGS[qn("w:tab")] = "\t"
_TOKEN_TAGS[qn("w:br")] = "\n"
_TOKEN_TAGS[qn("w:cr")] = "\n"
_ALT_CONTENT = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"

_PARSER = etree.XMLParser(resolve_entities=False, no_network=True)


def _run_tokens(r: etree._Element) -> list[Run]:
    rpr = r.find(qn("w:rPr"))
    runs: list[Run] = []
    for child in r:
        if child.tag == qn("w:t"):
            text = child.text or ""
            if runs and runs[-1].special is None:
                runs[-1].text += text
            else:
                runs.append(Run(text, rpr))
        elif child.tag in _TOKEN_TAGS:
            runs.append(Run(_TOKEN_TAGS[child.tag], rpr, special=r))
        elif child.tag == _ALT_CONTENT:
            runs.append(Run(OBJECT, rpr, special=r))
    return runs


def _collect_runs(parent: etree._Element) -> list[Run]:
    runs: list[Run] = []
    for child in parent:
        if child.tag == qn("w:r"):
            runs.extend(_run_tokens(child))
        elif child.tag in _WRAPPERS:
            runs.extend(_collect_runs(child))
        # everything else (w:del, w:moveFrom, w:pPr, bookmarks, ...) is ignored
    return runs


def _read_para(p: etree._Element, uid: str) -> Para:
    style = p.find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
    return Para(uid=uid, runs=_collect_runs(p), element=p,
                style=style.get(qn("w:val")) if style is not None else None)


def _body_paragraphs(parent: etree._Element):
    """Yield body-level w:p elements, flattening block-level content controls."""
    for child in parent:
        if child.tag == qn("w:p"):
            yield child
        elif child.tag in (qn("w:sdt"), qn("w:sdtContent"), qn("w:customXml")):
            yield from _body_paragraphs(child)


def read_docx(path: str | Path) -> Document:
    """Read a .docx. This task reads body paragraphs only (no tables yet)."""
    path = Path(path)
    parts = load_package(path)
    xml = {name: etree.fromstring(data, _PARSER) for name, data in parts.items()
           if name.endswith((".xml", ".rels"))}
    root = xml["word/document.xml"]
    body = root.find(qn("w:body"))
    resolver = NumberingResolver(xml.get("word/numbering.xml"),
                                 xml.get("word/styles.xml"))
    blocks = []
    for i, p in enumerate(_body_paragraphs(body)):
        para = _read_para(p, f"body:{i}")
        para.number = resolver.label(p)
        blocks.append(para)
    story = Story(key="body", label="Corpo", part_name="word/document.xml",
                  blocks=blocks, element=body)
    return Document(path=path, parts=parts, xml=xml, stories={"body": story})

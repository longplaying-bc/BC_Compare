"""Read a .docx into the model. Existing revisions are read as accepted."""
from __future__ import annotations

import copy
import hashlib
import zipfile
from pathlib import Path

from lxml import etree

from .numbering import NumberingResolver
from .model import Block, Document, Para, Row, Run, Story, Table
from .ooxml import NS, load_package, qn, rels_part_name, resolve_target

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
_TOKEN_TAGS[qn("w:noBreakHyphen")] = "\u2011"
_TOKEN_TAGS[qn("w:softHyphen")] = "\u00ad"
_TOKEN_TAGS[qn("w:ptab")] = "\t"
_ALT_CONTENT = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
_M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
# Word equations: read as one object token each.
MATH_TAGS = (f"{{{_M_NS}}}oMathPara", f"{{{_M_NS}}}oMath")

_PARSER = etree.XMLParser(resolve_entities=False, no_network=True)



class DocxReadError(ValueError):
    """A package that is not a readable Word document; the message is
    pt-BR and can be shown as is."""


NOT_WORD_DOCUMENT = (
    "O arquivo não está no formato de documento do Word esperado (por "
    "exemplo, foi salvo como \u201cStrict Open XML\u201d). Abra-o no Word e "
    "salve como Documento do Word (.docx).")

# What read_docx raises on unreadable input: missing/unreadable file, bad zip,
# missing word/document.xml (KeyError), malformed XML, or a document without
# a WordprocessingML body (DocxReadError).
READ_ERRORS = (OSError, zipfile.BadZipFile, KeyError, etree.XMLSyntaxError,
               DocxReadError)


# --- Accepting pending revisions ----------------------------------------------

# Revision records dropped when accepting: formatting changes, move ranges
# and table cell revisions.
FLATTEN_DROP = {qn(f"w:{t}") for t in (
    "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "trPrChange",
    "tcPrChange", "tblGridChange", "tblPrExChange", "numberingChange",
    "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart",
    "moveToRangeEnd", "customXmlInsRangeStart", "customXmlInsRangeEnd",
    "customXmlDelRangeStart", "customXmlDelRangeEnd",
    "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd",
    "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
    "cellIns", "cellDel", "cellMerge")}
_REMOVED = (qn("w:del"), qn("w:moveFrom"))
_ADDED = (qn("w:ins"), qn("w:moveTo"))
# Elements whose block children are paragraphs and tables of one flow.
_FLOWS = {qn(f"w:{t}") for t in (
    "body", "tc", "hdr", "ftr", "footnote", "endnote", "comment",
    "txbxContent", "docPartBody")}
# Roots of the parts that hold document content (stories, comments).
STORY_ROOTS = {qn(f"w:{t}") for t in (
    "document", "hdr", "ftr", "footnotes", "endnotes", "comments")}


def _mark_removed(p: etree._Element) -> bool:
    """Whether the paragraph mark of ``p`` is a pending deletion."""
    rpr = p.find(f"{qn('w:pPr')}/{qn('w:rPr')}")
    return rpr is not None and any(rpr.find(t) is not None for t in _REMOVED)


def _row_removed(tr: etree._Element) -> bool:
    trpr = tr.find(qn("w:trPr"))
    return trpr is not None and any(trpr.find(t) is not None for t in _REMOVED)


def accept_all(root: etree._Element) -> None:
    """Accept every tracked change in ``root`` (a story part), in place, as
    Word's Accept All does.

    Rows marked deleted are removed; deleted and moved-from content is
    removed; a paragraph whose mark is deleted joins the next paragraph of
    its flow (it is removed when nothing is left of it); inserted and
    moved-to content is unwrapped; property changes and the other revision
    records are dropped. The last paragraph of a flow, a paragraph before a
    table and one holding a section break keep their mark.
    """
    for el in list(root.iter(*FLATTEN_DROP)):
        if el.getparent() is not None:
            el.getparent().remove(el)
    for tr in list(root.iter(qn("w:tr"))):
        if _row_removed(tr) and tr.getparent() is not None:
            tr.getparent().remove(tr)
    for tbl in list(root.iter(qn("w:tbl"))):
        if tbl.find(f".//{qn('w:tr')}") is None and tbl.getparent() is not None:
            tbl.getparent().remove(tbl)
    joins = [p for p in root.iter(qn("w:p")) if _mark_removed(p)]
    for el in list(root.iter(*_REMOVED)):
        parent = el.getparent()
        if parent is not None and parent.tag not in (qn("w:rPr"),
                                                     qn("w:trPr")):
            parent.remove(el)
    for p in joins:
        _join_next(p)
    for el in list(root.iter(*_REMOVED, *_ADDED)):
        parent = el.getparent()
        if parent is None:
            continue
        if parent.tag in (qn("w:rPr"), qn("w:trPr")) or el.tag in _REMOVED:
            parent.remove(el)
            continue
        idx = parent.index(el)
        for child in reversed(list(el)):
            parent.insert(idx, child)
        parent.remove(el)


def _flow_of(p: etree._Element) -> etree._Element | None:
    return next((a for a in p.iterancestors() if a.tag in _FLOWS), None)


def _join_next(p: etree._Element) -> None:
    """Accept the deletion of the paragraph mark of ``p``."""
    if p.getparent() is None:
        return
    ppr = p.find(qn("w:pPr"))
    flow = _flow_of(p)
    blocks = list(_block_elements(flow)) if flow is not None else []
    k = next((i for i, b in enumerate(blocks) if b is p), None)
    nxt = blocks[k + 1] if k is not None and k + 1 < len(blocks) else None
    keeps = ppr is not None and ppr.find(qn("w:sectPr")) is not None
    if nxt is None or nxt.tag != qn("w:p") or keeps:
        # Word keeps this mark; a paragraph left empty before a table goes.
        if (nxt is not None and nxt.tag == qn("w:tbl") and not keeps
                and not _has_content(p)):
            p.getparent().remove(p)
        return
    content = [c for c in p if c.tag != qn("w:pPr")]
    if _has_content(p):
        nppr = nxt.find(qn("w:pPr"))
        at = 1 if nppr is not None else 0
        for child in reversed(content):
            nxt.insert(at, child)
    p.getparent().remove(p)


def _has_content(p: etree._Element) -> bool:
    """Whether ``p`` holds a run with content or an equation."""
    for el in p.iter(qn("w:r"), *MATH_TAGS):
        if el.tag != qn("w:r") or any(c.tag != qn("w:rPr") for c in el):
            return True
    return False


# --- Object tokens ---------------------------------------------------------------

_R_PREFIX = "{%s}" % NS["r"]
_O_RELID = "{urn:schemas-microsoft-com:office:office}relid"
# Attributes that differ between two saves of the same object (drawing and
# shape ids and names, revision session ids): left out of the content key.
_VOLATILE = {"id", "name", "anchorId", "editId", "paraId", "textId",
             "ObjectID", "ShapeID", "spid"}
# Tokens compared by their position only: what they point at is compared on
# its own (notes) or not at all (comments).
_UNKEYED = {qn("w:footnoteReference"), qn("w:endnoteReference"),
            qn("w:commentReference")}
_CHART = "{http://schemas.openxmlformats.org/drawingml/2006/chart}chart"
_BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
_IMAGEDATA = "{urn:schemas-microsoft-com:vml}imagedata"
_OLE = "{urn:schemas-microsoft-com:office:office}OLEObject"


def is_rel_attr(name: str) -> bool:
    """Whether an attribute holds a relationship id of its part."""
    return name.startswith(_R_PREFIX) or name == _O_RELID


class ObjectKeys:
    """Content keys of the object tokens of one part: the object's XML
    without volatile ids, plus the bytes of the parts it points at."""

    def __init__(self, parts: dict[str, bytes],
                 xml: dict[str, etree._Element], part: str):
        self.parts = parts
        self.rels: dict[str, tuple[bool, str]] = {}
        rels = xml.get(rels_part_name(part))
        for rel in rels if rels is not None else []:
            target = rel.get("Target") or ""
            external = rel.get("TargetMode") == "External"
            self.rels[rel.get("Id")] = (
                external, target if external else resolve_target(part, target))

    def key(self, el: etree._Element) -> str:
        h = hashlib.sha1()
        el = copy.deepcopy(el)
        for sub in el.iter():
            if not isinstance(sub.tag, str):
                continue
            for name in list(sub.attrib):
                local = etree.QName(name).localname
                if is_rel_attr(name):
                    external, target = self.rels.get(sub.get(name),
                                                     (True, ""))
                    h.update(target.encode() if external
                             else self.parts.get(target, b""))
                    del sub.attrib[name]
                elif local in _VOLATILE or local.startswith("rsid"):
                    del sub.attrib[name]
        h.update(etree.tostring(el, method="c14n"))
        return OBJECT + "{" + h.hexdigest()[:16] + "}"


def object_label(el: etree._Element) -> str:
    """What the change list shows for an object token ("" for none)."""
    if el.tag in MATH_TAGS:
        return "[equação]"
    if el.tag == qn("w:sym"):
        return "[símbolo]"
    if el.tag in (qn("w:drawing"), qn("w:pict"), qn("w:object"),
                  _ALT_CONTENT):
        tags = {e.tag for e in el.iter()}
        if _CHART in tags:
            return "[gráfico]"
        if _OLE not in tags and (_BLIP in tags or _IMAGEDATA in tags):
            return "[imagem]"
        return "[objeto]"
    return ""


def _object_run(text: str, rpr, holder: etree._Element, el: etree._Element,
                keys: ObjectKeys | None) -> Run:
    key = None
    if keys is not None and text == OBJECT and el.tag not in _UNKEYED:
        key = keys.key(el)
    return Run(text, rpr, special=holder, key=key, label=object_label(el))


def _run_tokens(r: etree._Element, keys: ObjectKeys | None = None
                ) -> list[Run]:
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
            runs.append(_object_run(_TOKEN_TAGS[child.tag], rpr, r, child,
                                    keys))
        elif child.tag == _ALT_CONTENT:
            runs.append(_object_run(OBJECT, rpr, r, child, keys))
    return runs


def _collect_runs(parent: etree._Element, keys: ObjectKeys | None = None
                  ) -> list[Run]:
    runs: list[Run] = []
    for child in parent:
        if child.tag == qn("w:r"):
            runs.extend(_run_tokens(child, keys))
        elif child.tag in _WRAPPERS:
            runs.extend(_collect_runs(child, keys))
        elif child.tag in MATH_TAGS:
            runs.append(_object_run(OBJECT, None, child, child, keys))
        # everything else (w:del, w:moveFrom, w:pPr, bookmarks, ...) is ignored
    return runs


def _read_para(p: etree._Element, uid: str,
               keys: ObjectKeys | None = None) -> Para:
    style = p.find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
    return Para(uid=uid, runs=_collect_runs(p, keys), element=p,
                style=style.get(qn("w:val")) if style is not None else None)


_BLOCK_WRAPPERS = (qn("w:sdt"), qn("w:sdtContent"), qn("w:customXml"))
_REL_TYPE = "{%s}" % NS["r"]


def _block_elements(parent: etree._Element):
    """Yield block-level w:p / w:tbl children, flattening content controls."""
    for child in parent:
        if child.tag in (qn("w:p"), qn("w:tbl")):
            yield child
        elif child.tag in _BLOCK_WRAPPERS:
            yield from _block_elements(child)


def _wrapped(parent: etree._Element, tag: str):
    """Yield the ``tag`` children of ``parent``, also those inside content
    controls (w:sdt/w:sdtContent) and custom XML."""
    for child in parent:
        if child.tag == tag:
            yield child
        elif child.tag in _BLOCK_WRAPPERS:
            yield from _wrapped(child, tag)


def table_rows(tbl: etree._Element) -> list[etree._Element]:
    """The w:tr rows of a table, through content controls."""
    return list(_wrapped(tbl, qn("w:tr")))


def row_cells(tr: etree._Element) -> list[etree._Element]:
    """The w:tc cells of a row, through content controls."""
    return list(_wrapped(tr, qn("w:tc")))


def _cell_paragraphs(parent: etree._Element):
    """Yield every w:p in a cell; nested tables are flattened in order."""
    for el in _block_elements(parent):
        if el.tag == qn("w:p"):
            yield el
        else:
            for tr in table_rows(el):
                for tc in row_cells(tr):
                    yield from _cell_paragraphs(tc)


class _StoryReader:
    """Reads the blocks of one story; numbers paragraphs if given a resolver."""

    def __init__(self, key: str, resolver: NumberingResolver | None,
                 keys: ObjectKeys | None = None):
        self.key = key
        self.resolver = resolver
        self.keys = keys
        self.n_para = 0
        self.n_table = 0

    def _para(self, p: etree._Element, uid: str) -> Para:
        para = _read_para(p, uid, self.keys)
        if self.resolver is not None:
            para.number = self.resolver.label(p)
        return para

    def read(self, parent: etree._Element) -> list[Block]:
        blocks: list[Block] = []
        for el in _block_elements(parent):
            if el.tag == qn("w:p"):
                blocks.append(self._para(el, f"{self.key}:{self.n_para}"))
                self.n_para += 1
            else:
                blocks.append(self._table(el))
        return blocks

    def _table(self, tbl: etree._Element) -> Table:
        tuid = f"{self.key}:t{self.n_table}"
        self.n_table += 1
        rows = []
        for ri, tr in enumerate(table_rows(tbl)):
            cells = []
            for ci, tc in enumerate(row_cells(tr)):
                cells.append([
                    self._para(p, f"{tuid}r{ri}c{ci}p{pi}")
                    for pi, p in enumerate(_cell_paragraphs(tc))])
            rows.append(Row(uid=f"{tuid}r{ri}", cells=cells, element=tr))
        return Table(uid=tuid, rows=rows, element=tbl)


def _resolve_rels(xml: dict[str, etree._Element]) -> dict[str, str]:
    """Map relationship id -> zip part name for word/document.xml."""
    rels = xml.get("word/_rels/document.xml.rels")
    out: dict[str, str] = {}
    if rels is None:
        return out
    for rel in rels:
        target = rel.get("Target") or ""
        if rel.get("TargetMode") == "External":
            continue
        out[rel.get("Id")] = (target.lstrip("/") if target.startswith("/")
                              else "word/" + target)
    return out


def _in_deleted(el: etree._Element) -> bool:
    return any(a.tag in (qn("w:del"), qn("w:moveFrom")) for a in el.iterancestors())


def _in_change(el: etree._Element) -> bool:
    """Whether ``el`` sits in a property change record (old properties)."""
    return any(a.tag == qn("w:sectPrChange") or a.tag == qn("w:pPrChange")
               for a in el.iterancestors())


def _section_properties(body: etree._Element) -> list[etree._Element]:
    """w:sectPr elements in document order (paragraph-level, then final)."""
    found = [e for e in body.iter(qn("w:sectPr"))
             if not _in_deleted(e) and not _in_change(e)]
    last = body.find(qn("w:sectPr"))
    if last is not None and last in found:
        found.remove(last)
        found.append(last)
    return found


_TYPE_LABELS = {"default": "", "first": " (primeira página)",
                "even": " (páginas pares)"}


def _header_footer_stories(body, xml, rels, parts) -> list[Story]:
    stories: list[Story] = []
    seen: set[tuple[str, str]] = set()
    for si, sect in enumerate(_section_properties(body)):
        for kind, tag, label in (("header", "w:headerReference", "Cabeçalho"),
                                 ("footer", "w:footerReference", "Rodapé")):
            for ref in sect.findall(qn(tag)):
                part = rels.get(ref.get(_REL_TYPE + "id"))
                typ = ref.get(qn("w:type"), "default")
                if part not in xml or (part, typ) in seen:
                    continue
                seen.add((part, typ))
                key = f"{kind}:{typ}:{si}"
                suffix = _TYPE_LABELS.get(typ, f" ({typ})")
                if si:
                    suffix += f" (seção {si + 1})"
                root = xml[part]
                stories.append(Story(
                    key=key, label=label + suffix, part_name=part,
                    blocks=_StoryReader(key, None, ObjectKeys(
                        parts, xml, part)).read(root), element=root))
    return stories


def _note_stories(body, xml, rels, parts, kind: str, label: str
                  ) -> list[Story]:
    rel_suffix = f"/{kind}s"
    part = next((rels[r.get("Id")] for r in xml["word/_rels/document.xml.rels"]
                 if r.get("Type", "").endswith(rel_suffix)
                 and r.get("Id") in rels), None) \
        if "word/_rels/document.xml.rels" in xml else None
    if part is None or part not in xml:
        return []
    notes = {n.get(qn("w:id")): n for n in xml[part].findall(qn(f"w:{kind}"))
             if n.get(qn("w:type")) in (None, "normal")}
    stories: list[Story] = []
    seen: set[str] = set()
    keys = ObjectKeys(parts, xml, part)
    for ref in body.iter(qn(f"w:{kind}Reference")):
        nid = ref.get(qn("w:id"))
        if nid not in notes or nid in seen or _in_deleted(ref):
            continue
        seen.add(nid)
        n = len(stories) + 1
        key = f"{kind}:{n}"
        stories.append(Story(
            key=key, label=f"{label} {n}", part_name=part,
            blocks=_StoryReader(key, None, keys).read(notes[nid]),
            element=notes[nid]))
    return stories


def story_note_id(story: Story) -> str | None:
    """The original w:id of a footnote/endnote story, else None."""
    if story.key.startswith(("footnote:", "endnote:")):
        return story.element.get(qn("w:id"))
    return None


def read_docx(path: str | Path) -> Document:
    """Read a .docx into body, header/footer, footnote and endnote stories."""
    path = Path(path)
    parts = load_package(path)
    xml = {name: etree.fromstring(data, _PARSER) for name, data in parts.items()
           if name.endswith((".xml", ".rels"))}
    for part in xml.values():
        if part.tag in STORY_ROOTS:
            accept_all(part)
    root = xml["word/document.xml"]
    body = root.find(qn("w:body"))
    if body is None:  # e.g. Strict OOXML, whose namespaces differ
        raise DocxReadError(NOT_WORD_DOCUMENT)
    resolver = NumberingResolver(xml.get("word/numbering.xml"),
                                 xml.get("word/styles.xml"))
    rels = _resolve_rels(xml)
    stories = {"body": Story(
        key="body", label="Corpo", part_name="word/document.xml",
        blocks=_StoryReader("body", resolver, ObjectKeys(
            parts, xml, "word/document.xml")).read(body), element=body)}
    extra = _header_footer_stories(body, xml, rels, parts)
    extra += _note_stories(body, xml, rels, parts, "footnote", "Nota de rodapé")
    extra += _note_stories(body, xml, rels, parts, "endnote", "Nota de fim")
    for st in extra:
        stories[st.key] = st
    return Document(path=path, parts=parts, xml=xml, stories=stories)

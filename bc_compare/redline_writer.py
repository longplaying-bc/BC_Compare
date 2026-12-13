"""Write the comparison as a .docx with native Word tracked changes.

The redline is built on a copy of the modified document: unchanged content
keeps its XML, changed paragraphs get ``w:ins``/``w:del`` runs and paragraph
mark revisions, and paragraphs found only in the original are rebuilt with
``w:delText``. Pre-existing revisions of the modified document are accepted
first, so the output never nests our revisions inside older ones.
"""
from __future__ import annotations

import copy
from collections.abc import Iterable, Sequence
from datetime import datetime
from pathlib import Path

from lxml import etree

from .docx_reader import _ALT_CONTENT, _TOKEN_TAGS, _WRAPPERS
from .model import Comparison, Para, ParaOp, Segment, TableOp
from .ooxml import NS, qn, save_package

BODY_PART = "word/document.xml"

_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_R_NS = "{%s}" % NS["r"]

# Order of revision marks at the start of a paragraph mark's w:rPr.
_MARK_ORDER = ("w:ins", "w:del", "w:moveFrom", "w:moveTo")
_MARK_TAGS = tuple(qn(t) for t in _MARK_ORDER)
# Children of w:pPr that must follow w:rPr.
_PPR_AFTER_RPR = (qn("w:sectPr"), qn("w:pPrChange"))
# Siblings that sit between blocks without being blocks themselves.
_RANGE_MARKS = {qn(f"w:{t}") for t in (
    "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd",
    "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart",
    "moveToRangeEnd", "permStart", "permEnd", "proofErr")}
_REVISION_TAGS = {qn(t) for t in _MARK_ORDER}
# Elements dropped when accepting existing revisions: formatting changes,
# move ranges and table cell revisions.
_FLATTEN_DROP = {qn(f"w:{t}") for t in (
    "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "trPrChange",
    "tcPrChange", "tblGridChange", "tblPrExChange", "numberingChange",
    "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart",
    "moveToRangeEnd", "customXmlInsRangeStart", "customXmlInsRangeEnd",
    "customXmlDelRangeStart", "customXmlDelRangeEnd",
    "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd",
    "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
    "cellIns", "cellDel", "cellMerge")}
# Special tokens copied from the original that point at parts or ids of the
# original package (notes, comments); they are left out of deleted text.
_ORIG_REF_TAGS = {qn(t) for t in ("w:footnoteReference",
                                  "w:endnoteReference", "w:commentReference")}

# --- Revision ids and attributes ----------------------------------------------

class Revisions:
    """Creates revision elements; one id counter for the whole package
    (tracked changes and, later, comments)."""

    def __init__(self, author: str, date: datetime, start: int = 1):
        self.author = author
        self.date = date.replace(microsecond=0).strftime("%Y-%m-%dT%H:%M:%S")
        self._next = start

    def next_id(self) -> int:
        rid, self._next = self._next, self._next + 1
        return rid

    def element(self, tag: str) -> etree._Element:
        """A new ``tag`` element ("w:ins", "w:del"...) with id/author/date."""
        el = etree.Element(qn(tag))
        el.set(qn("w:id"), str(self.next_id()))
        el.set(qn("w:author"), self.author)
        el.set(qn("w:date"), self.date)
        return el


def _max_revision_id(roots: Iterable[etree._Element]) -> int:
    best = 0
    for root in roots:
        for el in root.iter(*_REVISION_TAGS):
            rid = el.get(qn("w:id"), "")
            if rid.isdigit():
                best = max(best, int(rid))
    return best


# --- Accepting existing revisions -----------------------------------------------

def flatten_revisions(root: etree._Element) -> None:
    """Accept every revision already in ``root``, in place.

    Inserted/moved-to content is unwrapped, deleted/moved-from content is
    removed, formatting changes and paragraph mark/row revision marks are
    dropped (the reader reads such paragraphs and rows as present).
    """
    for el in list(root.iter(qn("w:del"), qn("w:moveFrom"))):
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
    for el in list(root.iter(qn("w:ins"), qn("w:moveTo"))):
        parent = el.getparent()
        if parent is None:
            continue
        if parent.tag in (qn("w:rPr"), qn("w:trPr")):
            parent.remove(el)
            continue
        idx = parent.index(el)
        for child in reversed(list(el)):
            parent.insert(idx, child)
        parent.remove(el)
    for el in list(root.iter(*_FLATTEN_DROP)):
        if el.getparent() is not None:
            el.getparent().remove(el)


# --- Paragraph content ----------------------------------------------------------

def run_sources(para: Para) -> dict[int, tuple[etree._Element, list]]:
    """Map ``id(run)`` of each run of ``para`` to its source ``w:r`` and the
    children of that ``w:r`` it was read from (w:t elements, or the one
    special element). Mirrors ``docx_reader._collect_runs``."""
    found: list[tuple[etree._Element, list, bool]] = []

    def walk(parent: etree._Element) -> None:
        for child in parent:
            if child.tag == qn("w:r"):
                start = len(found)
                for el in child:
                    if el.tag == qn("w:t"):
                        if len(found) > start and not found[-1][2]:
                            found[-1][1].append(el)
                        else:
                            found.append((child, [el], False))
                    elif el.tag in _TOKEN_TAGS or el.tag == _ALT_CONTENT:
                        found.append((child, [el], True))
            elif child.tag in _WRAPPERS:
                walk(child)

    walk(para.element)
    if len(found) != len(para.runs):
        raise ValueError(f"runs of {para.uid} do not match its XML")
    return {id(run): (r, kids) for run, (r, kids, _) in zip(para.runs, found)}


def _clean_rpr(rpr: etree._Element | None) -> etree._Element | None:
    if rpr is None:
        return None
    rpr = copy.deepcopy(rpr)
    for el in list(rpr):
        if el.tag in _FLATTEN_DROP or el.tag in _REVISION_TAGS:
            rpr.remove(el)
    return rpr


def _references_original(el: etree._Element) -> bool:
    """Whether a special element from the original points at ids or parts
    that only exist in the original package."""
    for sub in el.iter():
        if sub.tag in _ORIG_REF_TAGS:
            return True
        if any(k.startswith(_R_NS) for k in sub.attrib):
            return True
    return False


class ParagraphWriter:
    """Writes the tracked changes of single paragraphs (any story).

    ``rev`` is the package-wide revision factory.
    """

    def __init__(self, rev: Revisions):
        self.rev = rev

    # -- runs --

    def _new_run(self, seg: Segment, source: tuple | None,
                 deleted: bool) -> etree._Element | None:
        """A fresh ``w:r`` for one segment, keeping its run formatting."""
        r = etree.Element(qn("w:r"))
        rpr = _clean_rpr(seg.run.rpr)
        if rpr is not None:
            r.append(rpr)
        if seg.run.special is None:
            t = etree.SubElement(r, qn("w:delText" if deleted else "w:t"))
            t.text = seg.text
            t.set(_XML_SPACE, "preserve")
            return r
        special = source[1][0] if source else None
        if special is None or (deleted and _references_original(special)):
            return None
        r.append(copy.deepcopy(special))
        return r

    def write_runs(self, p: etree._Element, segments: Sequence[Segment],
                   mod_sources: dict, orig_sources: dict) -> None:
        """Replace the text runs of ``p`` (a paragraph of the redline) with
        the segments, wrapping deleted/inserted ones in w:del/w:ins.

        Equal/insert segments are placed where their source ``w:r`` sits in
        ``p`` (so hyperlinks, fields and content controls keep them); deleted
        segments follow the previous segment. The source runs are removed.
        """
        own: list[etree._Element] = []  # w:ins/w:del wrappers created here
        anchor: etree._Element | None = None  # last placed element
        current = None  # source w:r of the last equal/insert segment
        for k, seg in enumerate(segments):
            if not seg.text:
                continue
            deleted = seg.kind == "delete"
            source = (orig_sources if deleted else mod_sources).get(id(seg.run))
            r = self._new_run(seg, source, deleted)
            if r is None:
                continue
            # Where the new run goes: before its source run, after the last
            # placed element, or before the next source run (or at the end).
            if not deleted and source[0] is not current:
                current = source[0]
                before, after = current, None
            elif anchor is not None:
                before, after = None, anchor
            else:
                before = next((mod_sources[id(s.run)][0]
                               for s in segments[k + 1:]
                               if s.kind != "delete" and s.text), None)
                after = None if before is not None else (
                    p[-1] if len(p) else None)
            prev = before.getprevious() if before is not None else after
            wrapper_tag = {"insert": "w:ins", "delete": "w:del"}.get(seg.kind)
            if wrapper_tag and any(prev is w for w in own) \
                    and prev.tag == qn(wrapper_tag):
                prev.append(r)  # extend the neighbouring revision
                anchor = prev
                continue
            el = r
            if wrapper_tag:
                el = self.rev.element(wrapper_tag)
                el.append(r)
                own.append(el)
            if before is not None:
                before.addprevious(el)
            elif after is not None:
                after.addnext(el)
            else:
                p.append(el)
            anchor = el
        for src in set(v[0] for v in mod_sources.values()):
            if src.getparent() is not None:
                src.getparent().remove(src)

    # -- paragraph marks --

    def mark(self, p: etree._Element, tag: str) -> etree._Element:
        """Add a paragraph mark revision (``w:pPr/w:rPr/{tag}``)."""
        return add_mark(p, self.rev.element(tag))

    # -- whole paragraphs --

    def deleted_paragraph(self, para: Para, segments: Sequence[Segment],
                          tag: str = "w:del") -> etree._Element:
        """A new paragraph holding the original ``para`` as deleted text."""
        p = etree.Element(qn("w:p"))
        ppr = para.element.find(qn("w:pPr"))
        if ppr is not None:
            ppr = copy.deepcopy(ppr)
            for el in list(ppr):
                if el.tag in _PPR_AFTER_RPR:
                    ppr.remove(el)  # section breaks stay in the modified doc
            rpr = ppr.find(qn("w:rPr"))
            if rpr is not None:
                for el in list(rpr):
                    if el.tag in _REVISION_TAGS or el.tag in _FLATTEN_DROP:
                        rpr.remove(el)
            p.append(ppr)
        segs = [s if s.kind == "delete" else Segment("delete", s.text, s.run)
                for s in segments]
        self.write_runs(p, segs, {}, run_sources(para))
        self.mark(p, tag)
        return p

    def write_op(self, op: ParaOp, p: etree._Element | None,
                 mod_sources: dict) -> etree._Element | None:
        """Apply one paragraph op.

        ``p`` is the modified paragraph's element in the redline (None for
        ops without a modified side). Returns the new element for ops that
        add a paragraph (delete), else None.
        """
        kind = op.op
        if kind in ("delete", "move_from"):
            return self.deleted_paragraph(op.orig, op.segments)
        if kind in ("insert", "move_to"):
            segs = [Segment("insert", r.text, r) for r in op.mod.runs if r.text]
            self.write_runs(p, segs, mod_sources, {})
            self.mark(p, "w:ins")
            return None
        if all(s.kind == "equal" for s in op.segments):
            return None  # equal, or renumber without text change
        orig_sources = run_sources(op.orig) if op.orig is not None else {}
        self.write_runs(p, op.segments, mod_sources, orig_sources)
        return None


def add_mark(p: etree._Element, rev: etree._Element) -> etree._Element:
    """Insert ``rev`` into the paragraph mark properties of ``p``, keeping
    the schema order (w:rPr before w:sectPr/w:pPrChange, revisions first)."""
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = etree.Element(qn("w:pPr"))
        p.insert(0, ppr)
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = etree.Element(qn("w:rPr"))
        after = next((c for c in ppr if c.tag in _PPR_AFTER_RPR), None)
        if after is not None:
            after.addprevious(rpr)
        else:
            ppr.append(rpr)
    rank = _MARK_TAGS.index(rev.tag)
    pos = 0
    for child in rpr:
        if child.tag in _MARK_TAGS and _MARK_TAGS.index(child.tag) < rank:
            pos = rpr.index(child) + 1
    rpr.insert(pos, rev)
    return rev


def _marks(p: etree._Element) -> list[etree._Element]:
    rpr = p.find(f"{qn('w:pPr')}/{qn('w:rPr')}")
    return [] if rpr is None else [c for c in rpr if c.tag in _MARK_TAGS]


def _next_block(el: etree._Element) -> etree._Element | None:
    nxt = el.getnext()
    while nxt is not None and (not isinstance(nxt.tag, str)
                               or nxt.tag in _RANGE_MARKS):
        nxt = nxt.getnext()
    return nxt


def _prev_block(el: etree._Element) -> etree._Element | None:
    prv = el.getprevious()
    while prv is not None and (not isinstance(prv.tag, str)
                               or prv.tag in _RANGE_MARKS):
        prv = prv.getprevious()
    return prv


def fix_final_marks(container: etree._Element) -> None:
    """Move revisions off paragraph marks that Word cannot merge away.

    A paragraph mark followed by no paragraph (end of the body or cell,
    or a table) is never removed by Accept/Reject All. Its revision moves to
    the nearest preceding paragraph that lacks that kind of revision, so
    each side still ends with the right number of paragraphs.
    """
    for p in container.findall(qn("w:p")):
        nxt = _next_block(p)
        if nxt is not None and nxt.tag == qn("w:p"):
            continue
        for rev in _marks(p):
            target = _prev_block(p)
            while (target is not None and target.tag == qn("w:p")
                   and any(m.tag == rev.tag for m in _marks(target))):
                target = _prev_block(target)
            if target is None or target.tag != qn("w:p"):
                continue
            rev.getparent().remove(rev)
            add_mark(target, rev)
        rpr = p.find(f"{qn('w:pPr')}/{qn('w:rPr')}")
        if rpr is not None and len(rpr) == 0:
            ppr = rpr.getparent()
            ppr.remove(rpr)
            if len(ppr) == 0:
                p.remove(ppr)


# --- Stories --------------------------------------------------------------------

def _element_map(src: etree._Element, dst: etree._Element
                 ) -> dict[etree._Element, etree._Element]:
    """Map every element of ``src`` to its counterpart in the copy ``dst``."""
    return dict(zip(src.iter(), dst.iter()))


def write_story(ops: Sequence, container: etree._Element,
                emap: dict[etree._Element, etree._Element],
                writer: ParagraphWriter) -> None:
    """Write the ops of one story into ``container`` (its copied root).

    Paragraphs of the modified side are changed in place; paragraphs only in
    the original are inserted after the previous written block.
    """
    placed = [emap[op.mod.element] if op.mod is not None else None
              for op in ops]
    cursor: etree._Element | None = None
    for k, op in enumerate(ops):
        here = placed[k]
        if isinstance(op, TableOp):
            # Table markup is written by the table writer (Task 7).
            if here is not None:
                cursor = here
            continue
        new = writer.write_op(op, here, _remap(op.mod, emap))
        if here is not None:
            cursor = here
            continue
        if new is None:
            continue
        if cursor is not None:
            cursor.addnext(new)
        else:
            nxt = next((e for e in placed[k + 1:] if e is not None), None)
            if nxt is not None:
                nxt.addprevious(new)
            else:
                sect = container.find(qn("w:sectPr"))
                if sect is not None:
                    sect.addprevious(new)
                else:
                    container.append(new)
        cursor = new


def _remap(para: Para | None, emap: dict) -> dict:
    """``run_sources`` of a modified paragraph, mapped into the redline."""
    if para is None:
        return {}
    return {k: (emap[r], [emap[c] for c in kids])
            for k, (r, kids) in run_sources(para).items()}


# --- Entry point ----------------------------------------------------------------

def write_redline(cmp: Comparison, out_path: str | Path, *,
                  author: str = "BC Compare", date: datetime | None = None,
                  keep_auto_numbering: bool = False,
                  comments: Sequence = ()) -> Path:
    """Write the redline .docx and return its path.

    ``keep_auto_numbering`` and ``comments`` are accepted for the numbering
    and comment writers; they have no effect yet.
    """
    out_path = Path(out_path)
    mod = cmp.modified
    parts = dict(mod.parts)

    src_root = mod.xml[BODY_PART]
    root = copy.deepcopy(src_root)
    emap = _element_map(src_root, root)
    flatten_revisions(root)

    others = [el for name, el in mod.xml.items() if name != BODY_PART]
    rev = Revisions(author, date or datetime.now(),
                    start=_max_revision_id(others) + 1)
    writer = ParagraphWriter(rev)
    body = emap[mod.stories["body"].element]
    write_story(cmp.stories.get("body", []), body, emap, writer)
    for container in {id(p.getparent()): p.getparent()
                      for p in body.iter(qn("w:p")) if _marks(p)}.values():
        fix_final_marks(container)

    parts[BODY_PART] = etree.tostring(root, xml_declaration=True,
                                      encoding="UTF-8", standalone=True)
    save_package(parts, out_path)
    return out_path

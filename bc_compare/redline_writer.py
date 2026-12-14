"""Write the comparison as a .docx with native Word tracked changes.

The redline is built on a copy of the modified document: unchanged content
keeps its XML, changed paragraphs get ``w:ins``/``w:del`` runs and paragraph
mark revisions, and paragraphs, rows and tables found only in the original
are rebuilt with ``w:delText``. Moves use ``w:moveFrom``/``w:moveTo`` inside
named move ranges. Headers, footers and notes are written into the modified
document's parts; notes found only in the original are re-added, deleted.
By default automatic numbers become text ("15.2" + tab) so renumbering shows
as tracked changes. Pre-existing revisions of every rewritten part are
accepted first, so the output never nests our revisions inside older ones.
"""
from __future__ import annotations

import copy
import posixpath
import re
from collections.abc import Iterable, Sequence
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from lxml import etree

from .differ import anchor_uid
from .docx_reader import (_ALT_CONTENT, _TOKEN_TAGS, _WRAPPERS, FLATTEN_DROP,
                          MATH_TAGS, accept_all, is_rel_attr, row_cells,
                          table_rows)
from .model import (Comment, Comparison, Document, Para, ParaOp, RowOp,
                    Segment, TableOp)
from .numbering import NumberingResolver
from .ooxml import (CONTENT_TYPES, NS, qn, rels_part_name, resolve_target,
                    save_package)

BODY_PART = "word/document.xml"
BODY_RELS = "word/_rels/document.xml.rels"
NUMBERING_PART = "word/numbering.xml"
STYLES_PART = "word/styles.xml"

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
# Which side of Accept/Reject a paragraph mark revision removes.
_MARK_SIDE = {qn("w:ins"): "added", qn("w:moveTo"): "added",
              qn("w:del"): "removed", qn("w:moveFrom"): "removed"}
# Revision records dropped when accepting existing revisions.
_FLATTEN_DROP = FLATTEN_DROP
# Every element carrying a revision id (counted when choosing new ids).
_ID_TAGS = _REVISION_TAGS | _FLATTEN_DROP
# Special tokens copied from the original that point at parts or ids of the
# original package (notes, comments); they are left out of deleted text
# unless remapped (note references, see ``ParagraphWriter.note_ids``).
_ORIG_REF_TAGS = {qn(t) for t in ("w:footnoteReference",
                                  "w:endnoteReference", "w:commentReference")}
_NOTE_REF_TAGS = {qn("w:footnoteReference"): "footnote",
                  qn("w:endnoteReference"): "endnote"}
_NOTE_KINDS = ("footnote", "endnote")

# Wrapper of each segment kind: plain text, a deleted/moved-from paragraph,
# and a moved-to paragraph. OMIT leaves a kind out: a moved-to paragraph
# shows only the modified text (kept text in w:moveTo, added words in
# w:ins); the deleted words and old number are shown once, in the
# w:moveFrom paragraph, so Reject All has nothing to put back there.
OMIT = ""
PLAIN = {"equal": None, "insert": "w:ins", "delete": "w:del"}
MOVE_FROM = {"equal": None, "insert": "w:ins", "delete": "w:moveFrom"}
MOVE_TO = {"equal": "w:moveTo", "insert": "w:ins", "delete": OMIT}

# Schema order of the w:pPr children (CT_PPr).
_PPR_ORDER = [qn(f"w:{t}") for t in (
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange")]


# Shown, deleted, in place of a deleted object whose parts cannot be copied.
REMOVED_OBJECT = "[objeto removido]"


class CommentError(ValueError):
    """A user comment that cannot be placed; the message is pt-BR and can
    be shown as is. Other ValueErrors are internal."""


# Characters XML 1.0 cannot hold (control characters, lone surrogates...).
_NOT_XML = re.compile("[^\t\n\r\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]")


def xml_safe(text: str) -> str:
    """``text`` without the characters XML cannot hold (user input such as
    an author name or a comment may carry them)."""
    return _NOT_XML.sub("", text)


# --- Revision ids and attributes ----------------------------------------------

class Revisions:
    """Creates revision elements; one id counter for the whole package
    (tracked changes and, later, comments)."""

    def __init__(self, author: str, date: datetime, start: int = 1):
        self.author = xml_safe(author)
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
        for el in root.iter(*_ID_TAGS):
            rid = el.get(qn("w:id"), "")
            if rid.isdigit():
                best = max(best, int(rid))
    return best


# --- Accepting existing revisions -----------------------------------------------

def flatten_revisions(root: etree._Element) -> None:
    """Accept every revision already in ``root``, in place.

    The reader already accepts the revisions of every story part
    (``docx_reader.accept_all``); this is a guard for copies of them.
    """
    accept_all(root)


# --- Paragraph content ----------------------------------------------------------

_DELETED_TAGS = {qn("w:t"): qn("w:delText"),
                 qn("w:instrText"): qn("w:delInstrText")}


@dataclass
class RunSource:
    """Where one model ``Run`` of a paragraph came from.

    ``r`` is the source ``w:r``; ``kids`` the children it was read from
    (w:t elements, or the one special element). ``before``/``after`` hold
    run children the reader does not read (field codes, page-break hints...)
    as ``(w:r, child)`` pairs, attached to the neighbouring run so they are
    written, and tracked, together with it.
    """
    r: etree._Element
    kids: list[etree._Element]
    before: list[tuple[etree._Element, etree._Element]] = field(
        default_factory=list)
    after: list[tuple[etree._Element, etree._Element]] = field(
        default_factory=list)


@dataclass
class RunIndex:
    """``RunSource`` of each run (by ``id(run)``) of one paragraph, and the
    ``w:r`` elements whose whole content is covered by them."""
    sources: dict[int, RunSource]
    consumed: list[etree._Element]


def index_runs(para: Para, emap: dict | None = None) -> RunIndex:
    """Index the source XML of ``para``'s runs (mirrors
    ``docx_reader._collect_runs``); with ``emap``, elements are mapped into
    the redline copy."""
    get = (lambda e: e) if emap is None else emap.__getitem__
    tokens: list[RunSource] = []
    specials: list[bool] = []
    sequence: list = []  # RunSource or (w:r, extra child), in reading order

    def walk(parent: etree._Element) -> None:
        for child in parent:
            if child.tag == qn("w:r"):
                start = len(tokens)
                r = get(child)
                for el in child:
                    if el.tag == qn("w:rPr"):
                        continue
                    if el.tag == qn("w:t"):
                        if len(tokens) > start and not specials[-1]:
                            tokens[-1].kids.append(get(el))
                            continue
                        special = False
                    elif el.tag in _TOKEN_TAGS or el.tag == _ALT_CONTENT:
                        special = True
                    else:
                        sequence.append((r, get(el)))
                        continue
                    tokens.append(RunSource(r, [get(el)]))
                    specials.append(special)
                    sequence.append(tokens[-1])
            elif child.tag in _WRAPPERS:
                walk(child)
            elif child.tag in MATH_TAGS:  # an equation: one token, no w:r
                tokens.append(RunSource(get(child), [get(child)]))
                specials.append(True)
                sequence.append(tokens[-1])

    walk(para.element)
    if len(tokens) != len(para.runs):
        raise ValueError(f"runs of {para.uid} do not match its XML")
    text_of = {id(src): run.text for run, src in zip(para.runs, tokens)}
    consumed = {id(src.r): src.r for src in tokens}
    last: RunSource | None = None
    pending: list = []
    for item in sequence:
        if isinstance(item, RunSource):
            if text_of[id(item)]:
                last = item
                item.before.extend(pending)
                pending = []
            continue
        if last is not None:
            last.after.append(item)
        else:
            pending.append(item)
    for src in tokens:
        for r, _ in src.before + src.after:
            consumed.setdefault(id(r), r)
    return RunIndex({id(run): src for run, src in zip(para.runs, tokens)},
                    list(consumed.values()))


def _clean_rpr(rpr: etree._Element | None) -> etree._Element | None:
    if rpr is None:
        return None
    rpr = copy.deepcopy(rpr)
    for el in list(rpr):
        if el.tag in _FLATTEN_DROP or el.tag in _REVISION_TAGS:
            rpr.remove(el)
    return rpr


def _references_original(el: etree._Element) -> bool:
    """Whether an element from the original points at ids or parts that only
    exist in the original package."""
    for sub in el.iter():
        if sub.tag in _ORIG_REF_TAGS:
            return True
        if any(k.startswith(_R_NS) for k in sub.attrib):
            return True
    return False


def _run(rpr: etree._Element | None, child: etree._Element,
         deleted: bool, note_ids: dict[tuple[str, str], str] | None = None,
         imported: bool = False) -> etree._Element | None:
    """A new ``w:r`` with a copy of ``rpr`` and of one run child; in deleted
    content w:t/w:instrText become w:delText/w:delInstrText.

    Deleted content comes from the original: a footnote/endnote reference
    is pointed at the redline's note through ``note_ids`` ((kind, original
    id) -> id), other references to the original package are left out
    unless ``imported`` (already re-pointed into the redline, see
    ``_Media``).
    """
    new_id = None
    if deleted and child.tag in _NOTE_REF_TAGS:
        new_id = (note_ids or {}).get(
            (_NOTE_REF_TAGS[child.tag], child.get(qn("w:id"))))
        if new_id is None:
            return None
    elif deleted and not imported and _references_original(child):
        return None
    if child.tag in MATH_TAGS:
        return copy.deepcopy(child)  # equations sit beside runs, not in one
    r = etree.Element(qn("w:r"))
    rpr = _clean_rpr(rpr)
    if rpr is not None:
        r.append(rpr)
    child = copy.deepcopy(child)
    if new_id is not None:
        child.set(qn("w:id"), new_id)
    if deleted and child.tag in _DELETED_TAGS:
        child.tag = _DELETED_TAGS[child.tag]
    r.append(child)
    return r


def _text_runs(text: str, rpr: etree._Element | None, deleted: bool
               ) -> list[etree._Element]:
    """Runs for a short text (a number label); tabs become w:tab."""
    out = []
    for k, piece in enumerate(text.split("\t")):
        if k:
            out.append(_run(rpr, etree.Element(qn("w:tab")), deleted))
        if piece:
            t = etree.Element(qn("w:t"))
            t.text = piece
            t.set(_XML_SPACE, "preserve")
            out.append(_run(rpr, t, deleted))
    return out


def _iter_runs(parent: etree._Element):
    """The ``w:r`` children (and equations) of ``parent``, through inline
    wrappers."""
    for child in list(parent):
        if child.tag == qn("w:r") or child.tag in MATH_TAGS:
            yield child
        elif child.tag in _WRAPPERS:
            yield from _iter_runs(child)


class Numbering:
    """Automatic numbering of both documents, for numbers written as text.

    ``keep``: keep Word's automatic numbering (no number text). Either way
    a paragraph copied from the original drops a ``w:numPr`` whose list does
    not exist in the modified document's numbering part.
    """

    def __init__(self, orig: Document, mod: Document, keep: bool = False):
        self.keep = keep
        self.orig = NumberingResolver(orig.xml.get(NUMBERING_PART),
                                      orig.xml.get(STYLES_PART))
        self.mod = NumberingResolver(mod.xml.get(NUMBERING_PART),
                                     mod.xml.get(STYLES_PART))
        numbering = mod.xml.get(NUMBERING_PART)
        self.mod_lists = set() if numbering is None else {
            n.get(qn("w:numId")) for n in numbering.findall(qn("w:num"))}

    def still_numbered(self, p: etree._Element) -> bool:
        """Whether ``p`` gets a number in the redline (through its style
        once its own w:numPr is gone)."""
        return self.mod.is_numbered(p)


def _suffix(level_ppr: etree._Element | None) -> str:
    """What follows the number (w:suff of the level): tab, space or nothing."""
    lvl = level_ppr.getparent() if level_ppr is not None else None
    suff = lvl.find(qn("w:suff")) if lvl is not None else None
    val = "tab" if suff is None else suff.get(qn("w:val"), "tab")
    return {"space": " ", "nothing": ""}.get(val, "\t")


def _label_rpr(level_ppr: etree._Element | None, p: etree._Element
               ) -> etree._Element | None:
    """Run properties of a number label: the level's w:rPr, else the
    paragraph mark's."""
    lvl = level_ppr.getparent() if level_ppr is not None else None
    rpr = lvl.find(qn("w:rPr")) if lvl is not None else None
    if rpr is None:
        rpr = p.find(f"{qn('w:pPr')}/{qn('w:rPr')}")
    return rpr


_FIRST_LINE = ("firstLine", "firstLineChars", "hanging", "hangingChars")
_SIDES = (("left", "start", "leftChars", "startChars"),
          ("right", "end", "rightChars", "endChars"))


def _merged_ind(level_ind: etree._Element | None,
                own: etree._Element | None) -> etree._Element | None:
    """The level's w:ind overridden by the paragraph's own attributes."""
    if level_ind is None:
        return None
    ind = copy.deepcopy(level_ind)
    if own is None:
        return ind
    names = {etree.QName(k).localname for k in own.attrib}
    for group in (_FIRST_LINE,) + _SIDES:
        if names & set(group):
            for name in group:
                ind.attrib.pop(qn(f"w:{name}"), None)
    for k, v in own.attrib.items():
        ind.set(k, v)
    return ind


def _ensure_ppr(p: etree._Element) -> etree._Element:
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = etree.Element(qn("w:pPr"))
        p.insert(0, ppr)
    return ppr


def _put_ppr(ppr: etree._Element, el: etree._Element) -> None:
    """Put ``el`` into ``ppr`` in schema order, replacing one of its tag."""
    old = ppr.find(el.tag)
    if old is not None:
        old.addprevious(el)
        ppr.remove(old)
        return
    rank = _PPR_ORDER.index(el.tag)
    after = next((c for c in ppr if c.tag in _PPR_ORDER
                  and _PPR_ORDER.index(c.tag) > rank), None)
    if after is not None:
        after.addprevious(el)
    else:
        ppr.append(el)


def _replace_numpr(p: etree._Element, level_ppr: etree._Element | None,
                   switch_off: bool) -> None:
    """Remove the w:numPr of ``p`` and give it the level's indent (its own
    w:ind wins); ``switch_off`` writes numId 0 to stop style numbering."""
    ppr = _ensure_ppr(p)
    numpr = ppr.find(qn("w:numPr"))
    if numpr is not None:
        ppr.remove(numpr)
    level_ind = level_ppr.find(qn("w:ind")) if level_ppr is not None else None
    ind = _merged_ind(level_ind, ppr.find(qn("w:ind")))
    if ind is not None:
        _put_ppr(ppr, ind)
    if switch_off:
        numpr = etree.Element(qn("w:numPr"))
        etree.SubElement(numpr, qn("w:numId")).set(qn("w:val"), "0")
        _put_ppr(ppr, numpr)


# Elements a written paragraph's runs can sit in.
_RUN_CONTAINERS = _WRAPPERS | {qn("w:del"), qn("w:moveFrom")}


def _walk_runs(parent: etree._Element):
    """Every ``w:r`` (and equation) of a paragraph in reading order, through
    wrappers and revisions (not into runs: a run's own content is never a
    paragraph's)."""
    for child in parent:
        if child.tag == qn("w:r") or child.tag in MATH_TAGS:
            yield child
        elif child.tag in _RUN_CONTAINERS:
            yield from _walk_runs(child)


def redline_text(op: ParaOp) -> str:
    """The text a paragraph shows in the redline: its equal, inserted and
    deleted segments in order (a moved-to paragraph does not show its
    deleted words, see ``MOVE_TO``); number labels are not included.
    Comment offsets count characters of this text."""
    return "".join(s.text for s in op.segments
                   if not (op.op == "move_to" and s.kind == "delete"))


class ParagraphWriter:
    """Writes the tracked changes of single paragraphs (any story).

    ``rev`` is the package-wide revision factory. ``numbering`` (optional)
    writes automatic numbers as text; ``note_ids`` maps (note kind, original
    note id) to the note id in the redline, for references in deleted text.
    """

    def __init__(self, rev: Revisions, numbering: Numbering | None = None,
                 note_ids: dict[tuple[str, str], str] | None = None,
                 comments: dict[int, list[tuple[int, Comment]]] | None = None,
                 media: _Media | None = None):
        self.rev = rev
        # Copies the parts deleted objects point at; ``dest_part`` is the
        # redline part being written (whose relationships they get).
        self.media = media
        self.dest_part = BODY_PART
        self.numbering = numbering
        self.note_ids = note_ids if note_ids is not None else {}
        # Comments to anchor, by paragraph op (``id(op)``), with output ids;
        # ``placed`` collects the ones written.
        self.comments = comments or {}
        self.placed: list[tuple[int, Comment]] = []
        # Runs written by us that count differently in the redline text than
        # their content says (id -> (run, characters)): number labels and the
        # copy of a re-pointed note reference count 0, a dropped reference
        # kept as an empty placeholder counts 1.
        self.synthetic: dict[int, tuple[etree._Element, int]] = {}
        self._extra_segs: set[int] = set()
        # Character style of the comment reference runs.
        self.comment_style = COMMENT_STYLE

    # -- runs --

    def _segment_runs(self, seg: Segment, src: RunSource | None, first: bool,
                      last: bool) -> list[etree._Element]:
        """New ``w:r`` elements for one segment: its text or special token,
        plus the unread run children attached before/after its run."""
        deleted = seg.kind == "delete"
        out: list[etree._Element | None] = []
        if src is not None and first:
            out += [self._copy_run(r.find(qn("w:rPr")), c, deleted)
                    for r, c in src.before]
        if seg.run.special is None:
            t = etree.Element(qn("w:t"))
            t.text = seg.text
            t.set(_XML_SPACE, "preserve")
            out.append(_run(seg.run.rpr, t, deleted))
        elif src is not None:
            r = self._copy_run(seg.run.rpr, src.kids[0], deleted)
            if r is None:
                # A reference to the original package, left out: keep an
                # empty placeholder so comment offsets still count it.
                r = etree.Element(qn("w:r"))
                self.synthetic[id(r)] = (r, 1)
            elif id(seg) in self._extra_segs:
                self.synthetic[id(r)] = (r, 0)
            out.append(r)
        if src is not None and last:
            out += [self._copy_run(r.find(qn("w:rPr")), c, deleted)
                    for r, c in src.after]
        return [r for r in out if r is not None]

    def _copy_run(self, rpr: etree._Element | None, child: etree._Element,
                  deleted: bool) -> etree._Element | None:
        """``_run`` for a run child of a source paragraph. A deleted object
        that points at parts of the original package (image, chart...) gets
        copies of them; when that is not possible it becomes a visible
        deleted "[objeto removido]" (counted as its one character)."""
        if not deleted or self.media is None:
            return _run(rpr, child, deleted, self.note_ids)
        if child.tag in _ORIG_REF_TAGS or not _references_original(child):
            r = _run(rpr, child, deleted, self.note_ids)
        else:
            dup = copy.deepcopy(child)
            if self.media.import_refs(dup, child, self.dest_part):
                r = _run(rpr, dup, deleted, imported=True)
            else:
                t = etree.Element(qn("w:delText"))
                t.text = REMOVED_OBJECT
                t.set(_XML_SPACE, "preserve")
                r = etree.Element(qn("w:r"))
                rpr = _clean_rpr(rpr)
                if rpr is not None:
                    r.append(rpr)
                r.append(t)
                self.synthetic[id(r)] = (r, 1)
                return r
        if r is not None:
            self.media.fresh_ids(r)
        return r

    def write_runs(self, p: etree._Element, segments: Sequence[Segment],
                   mod: RunIndex | None, orig: RunIndex | None,
                   tags: dict[str, str | None] = PLAIN) -> None:
        """Replace the runs of ``p`` (a paragraph of the redline) that hold
        the modified text with the segments, each wrapped as ``tags`` says
        for its kind (by default deleted/inserted ones in w:del/w:ins).

        Equal/insert segments are placed where their source ``w:r`` sits in
        ``p`` (so hyperlinks, fields and content controls keep them); deleted
        segments follow the previous segment. Covered source runs are
        removed; other runs of ``p`` stay where they are.
        """
        mod_src = mod.sources if mod is not None else {}
        orig_src = orig.sources if orig is not None else {}
        live = [s for s in segments if s.text and tags[s.kind] != OMIT]
        first_k = {}
        last_k = {}
        for k, seg in enumerate(live):
            first_k.setdefault(id(seg.run), k)
            last_k[id(seg.run)] = k
        own: list[etree._Element] = []  # w:ins/w:del wrappers created here
        anchor: etree._Element | None = None  # last placed element
        current = None  # source w:r of the last equal/insert segment
        for k, seg in enumerate(live):
            deleted = seg.kind == "delete"
            src = (orig_src if deleted else mod_src).get(id(seg.run))
            runs = self._segment_runs(seg, src, first_k[id(seg.run)] == k,
                                      last_k[id(seg.run)] == k)
            if not runs:
                continue
            # Where the new runs go: before their source run, after the last
            # placed element, or before the next source run (or at the end).
            if not deleted and src.r is not current:
                current = src.r
                before, after = current, None
            elif anchor is not None:
                before, after = None, anchor
            else:
                before = next((mod_src[id(s.run)].r for s in live[k + 1:]
                               if s.kind != "delete"), None)
                after = None if before is not None else (
                    p[-1] if len(p) else None)
            prev = before.getprevious() if before is not None else after
            wrapper_tag = tags[seg.kind]
            if wrapper_tag and any(prev is w for w in own) \
                    and prev.tag == qn(wrapper_tag):
                prev.extend(runs)  # extend the neighbouring revision
                anchor = prev
                continue
            if wrapper_tag:
                el = self.rev.element(wrapper_tag)
                el.extend(runs)
                own.append(el)
                placed = [el]
            else:
                placed = runs
            for el in placed:
                if before is not None:
                    before.addprevious(el)
                elif after is not None:
                    after.addnext(el)
                    after = el
                else:
                    p.append(el)
            anchor = placed[-1]
        for r in (mod.consumed if mod is not None else []):
            if r.getparent() is not None:
                r.getparent().remove(r)
        # Join wrappers that became neighbours once source runs were removed.
        for w in reversed(own):
            nxt = w.getnext()
            if (nxt is not None and nxt.tag == w.tag
                    and any(nxt is o for o in own)):
                w.extend(list(nxt))
                nxt.getparent().remove(nxt)

    def wrap_runs(self, p: etree._Element, tag: str) -> None:
        """Wrap every run of ``p`` (through inline wrappers) in ``tag``;
        neighbouring runs share one wrapper."""
        wrapper = None
        for r in list(_iter_runs(p)):
            if wrapper is not None and r.getprevious() is wrapper:
                wrapper.append(r)
                continue
            wrapper = self.rev.element(tag)
            r.addprevious(wrapper)
            wrapper.append(r)

    # -- paragraph marks --

    def mark(self, p: etree._Element, tag: str) -> etree._Element:
        """Add a paragraph mark revision (``w:pPr/w:rPr/{tag}``)."""
        return add_mark(p, self.rev.element(tag))

    # -- numbers as text --

    def number_text(self, p: etree._Element, old: Para | None,
                    new: Para | None, tags: dict[str, str | None]) -> None:
        """Write the automatic number of ``p`` as text at its start.

        ``old``/``new`` are the original/modified paragraphs shown by ``p``
        (``new`` is None for a paragraph only in the original, whose
        properties ``p`` carries). The same label is plain text (``tags``
        "equal"); a changed label is the old one deleted and the new one
        inserted. A numbered paragraph loses its w:numPr and gets the level's
        indent. With automatic numbering kept, only a w:numPr copied from
        the original whose list the modified document lacks is removed.
        """
        nb = self.numbering
        if nb is None:
            return
        side, res = (new, nb.mod) if new is not None else (old, nb.orig)
        level = res.level_ppr(side.element)
        lo = None if nb.keep or old is None else old.number or None
        ln = None if nb.keep or new is None else new.number or None
        if (ln if new is not None else lo):
            _replace_numpr(p, level, switch_off=False)
            if nb.still_numbered(p):  # numbered through its style
                _replace_numpr(p, level, switch_off=True)
        elif new is None:
            numpr = p.find(f"{qn('w:pPr')}/{qn('w:numPr')}")
            list_id = None if numpr is None else numpr.find(qn("w:numId"))
            list_id = None if list_id is None else list_id.get(qn("w:val"))
            if list_id not in (None, "0") and list_id not in nb.mod_lists:
                _replace_numpr(p, level, switch_off=False)
        if not lo and not ln:
            return
        level_o = nb.orig.level_ppr(old.element) if lo else None
        level_n = nb.mod.level_ppr(new.element) if ln else None
        items: list[tuple[str, str, etree._Element | None]] = []
        if lo == ln:
            items.append(("equal", ln + _suffix(level_n),
                          _label_rpr(level_n, p)))
        else:
            if lo:
                items.append(("delete", lo + ("" if ln else _suffix(level_o)),
                              _label_rpr(level_o, p)))
            if ln:
                items.append(("insert", ln + ("" if lo else _suffix(level_n)),
                              _label_rpr(level_n, p)))
            if lo and ln and _suffix(level_n):
                # The separator is shared: it stays as plain text.
                items.append(("equal", _suffix(level_n),
                              _label_rpr(level_n, p)))
        at = 1 if len(p) and p[0].tag == qn("w:pPr") else 0
        for kind, text, rpr in items:
            if tags[kind] == OMIT:
                continue
            runs = _text_runs(text, rpr, deleted=tags[kind] in (
                "w:del", "w:moveFrom"))
            for r in runs:
                self.synthetic[id(r)] = (r, 0)  # not part of the text
            if tags[kind] is None:
                placed = runs
            else:
                wrapper = self.rev.element(tags[kind])
                wrapper.extend(runs)
                placed = [wrapper]
            for el in placed:
                p.insert(at, el)
                at += 1

    # -- comments --

    def _run_length(self, r: etree._Element) -> int:
        """Characters of redline text in one written run."""
        if id(r) in self.synthetic:
            return self.synthetic[id(r)][1]
        if r.tag in MATH_TAGS:
            return 1
        return sum(self._child_length(el) for el in r)

    @staticmethod
    def _child_length(el: etree._Element) -> int:
        if el.tag in (qn("w:t"), qn("w:delText")):
            return len(el.text or "")
        if el.tag in _TOKEN_TAGS:
            return len(_TOKEN_TAGS[el.tag])
        return 1 if el.tag == _ALT_CONTENT else 0

    def _units(self, p: etree._Element) -> list[tuple[etree._Element, int]]:
        return [(r, self._run_length(r)) for r in _walk_runs(p)]

    def _split_run(self, r: etree._Element, k: int) -> etree._Element:
        """Split ``r`` after its first ``k`` characters; returns the new run
        holding the rest (placed right after ``r``)."""
        second = etree.Element(qn("w:r"), attrib=dict(r.attrib))
        rpr = r.find(qn("w:rPr"))
        if rpr is not None:
            second.append(copy.deepcopy(rpr))
        at = 0
        moving = False
        for el in [e for e in r if e is not rpr]:
            n = self._child_length(el)
            if not moving and at >= k:
                moving = True
            elif not moving and n and at + n > k:
                # Only text can straddle the cut (tokens are one character).
                rest = copy.deepcopy(el)
                rest.text = (el.text or "")[k - at:]
                el.text = (el.text or "")[:k - at]
                for t in (el, rest):
                    t.set(_XML_SPACE, "preserve")
                second.append(rest)
                moving = True
                continue
            if moving:
                second.append(el)
            else:
                at += n
        r.addnext(second)
        return second

    def _point(self, r: etree._Element, before: bool) -> etree._Element:
        """The element to insert a marker next to, so that the marker sits
        directly before/after ``r`` and never inside a revision (a revision
        wrapper is split around ``r`` when needed)."""
        w = r.getparent()
        if w.tag not in _REVISION_TAGS:
            return r
        siblings = ([e for e in w[:w.index(r)]] if before
                    else [e for e in w[w.index(r) + 1:]])
        if not siblings:
            return w
        tail = etree.Element(w.tag, attrib=dict(w.attrib))
        tail.set(qn("w:id"), str(self.rev.next_id()))
        if before:
            tail.extend([r] + [e for e in w[w.index(r) + 1:]])
            w.addnext(tail)
            return tail
        tail.extend(siblings)
        w.addnext(tail)
        return w

    def anchor_comment(self, p: etree._Element, op: ParaOp, out_id: int,
                       comment: Comment) -> None:
        """Mark ``comment``'s range in the written paragraph ``p``."""
        units = self._units(p)
        if sum(n for _, n in units) != len(redline_text(op)):
            raise CommentError(f"Não foi possível ancorar o comentário "
                               f"{_quoted(comment)} no parágrafo.")
        pos = 0
        start_run = None
        for r, n in units:
            if n and pos + n > comment.start:
                start_run = r if pos == comment.start else self._split_run(
                    r, comment.start - pos)
                break
            pos += n
        units = self._units(p)
        pos = 0
        end_run = None
        for r, n in units:
            if n and pos < comment.end <= pos + n:
                if comment.end < pos + n:
                    self._split_run(r, comment.end - pos)
                end_run = r
                break
            pos += n
        if start_run is None or end_run is None:
            raise CommentError(_OUT_OF_TEXT.format(_quoted(comment)))
        cid = str(out_id)
        start = etree.Element(qn("w:commentRangeStart"))
        start.set(qn("w:id"), cid)
        self._point(start_run, before=True).addprevious(start)
        end = etree.Element(qn("w:commentRangeEnd"))
        end.set(qn("w:id"), cid)
        ref = etree.Element(qn("w:r"))
        rpr = etree.SubElement(ref, qn("w:rPr"))
        etree.SubElement(rpr, qn("w:rStyle")).set(qn("w:val"),
                                                  self.comment_style)
        etree.SubElement(ref, qn("w:commentReference")).set(qn("w:id"), cid)
        self.synthetic[id(ref)] = (ref, 0)
        after = self._point(end_run, before=False)
        after.addnext(end)
        end.addnext(ref)

    def drop_placeholders(self, root: etree._Element) -> None:
        """Remove the empty placeholder runs (and revisions left empty)."""
        for r, n in list(self.synthetic.values()):
            if n == 1 and not len(r) and r.getparent() is not None:
                parent = r.getparent()
                parent.remove(r)
                if parent.tag in _REVISION_TAGS and not len(parent):
                    parent.getparent().remove(parent)

    # -- moves --

    def move_range(self, p: etree._Element, side: str, move_id: int) -> None:
        """Put ``p``'s content in a move range ("From" or "To") named
        ``move{move_id}``: the start after w:pPr, the end at the end."""
        start = self.rev.element(f"w:move{side}RangeStart")
        start.set(qn("w:name"), f"move{move_id}")
        end = etree.Element(qn(f"w:move{side}RangeEnd"))
        end.set(qn("w:id"), start.get(qn("w:id")))
        p.insert(1 if len(p) and p[0].tag == qn("w:pPr") else 0, start)
        p.append(end)

    # -- whole paragraphs --

    def deleted_paragraph(self, para: Para, segments: Sequence[Segment],
                          tags: dict[str, str | None] = PLAIN
                          ) -> etree._Element:
        """A new paragraph holding the original ``para`` as deleted text
        (``tags["delete"]``: w:del, or w:moveFrom), number included."""
        p = etree.Element(qn("w:p"))
        ppr = _plain_ppr(para.element)
        if ppr is not None:
            p.append(ppr)
        segs = [s if s.kind == "delete" else Segment("delete", s.text, s.run)
                for s in segments]
        self.write_runs(p, segs, None, index_runs(para), tags)
        self.number_text(p, para, None, tags)
        self.mark(p, tags["delete"])
        return p

    def _split_note_refs(self, op: ParaOp, mod: RunIndex | None,
                         orig: RunIndex | None) -> list[Segment]:
        """``op.segments``, with an "equal" footnote/endnote reference whose
        original note is not the modified note behind it (e.g. a note
        replaced under the same reference mark) split into the deleted
        original reference and the inserted modified one.

        The word diff compares reference marks as equal tokens, so without
        this the original note (re-added as deleted) would have no
        reference, and Reject All would show the modified note.
        """
        if mod is None or orig is None:
            return list(op.segments)
        starts: dict[int, object] = {}
        pos = 0
        for run in op.orig.runs:
            if run.special is not None:
                starts[pos] = run
            pos += len(run.text)
        out: list[Segment] = []
        o_pos = 0  # offset of the segment in the original text
        for seg in op.segments:
            if seg.kind == "equal" and seg.run.special is not None:
                kid = mod.sources[id(seg.run)].kids[0]
                o_run = starts.get(o_pos)
                o_kid = (orig.sources[id(o_run)].kids[0]
                         if o_run is not None else None)
                if (kid.tag in _NOTE_REF_TAGS and o_kid is not None
                        and o_kid.tag == kid.tag):
                    mapped = self.note_ids.get(
                        (_NOTE_REF_TAGS[kid.tag], o_kid.get(qn("w:id"))))
                    if mapped is not None and mapped != kid.get(qn("w:id")):
                        extra = Segment("delete", seg.text, o_run)
                        self._extra_segs.add(id(extra))
                        out += [extra, Segment("insert", seg.text, seg.run)]
                        o_pos += len(seg.text)
                        continue
            if seg.kind != "insert":
                o_pos += len(seg.text)
            out.append(seg)
        return out

    def write_op(self, op: ParaOp, p: etree._Element | None,
                 mod: RunIndex | None) -> etree._Element | None:
        """Apply one paragraph op and anchor its comments.

        ``p`` is the modified paragraph's element in the redline and ``mod``
        its run index (None for ops without a modified side). Returns the new
        element for ops that add a paragraph (delete, move_from), else None.
        """
        new = self._write_op(op, p, mod)
        self._extra_segs.clear()
        mine = self.comments.get(id(op))
        target = new if new is not None else p
        if mine and target is not None:
            for out_id, comment in mine:
                self.anchor_comment(target, op, out_id, comment)
                self.placed.append((out_id, comment))
        return new

    def _write_op(self, op: ParaOp, p: etree._Element | None,
                  mod: RunIndex | None) -> etree._Element | None:
        kind = op.op
        if kind in ("delete", "move_from"):
            tags = MOVE_FROM if kind == "move_from" else PLAIN
            new = self.deleted_paragraph(op.orig, op.segments, tags)
            if kind == "move_from":
                self.move_range(new, "From", op.move_id)
            return new
        if kind == "insert":
            self.wrap_runs(p, "w:ins")
            self.number_text(p, None, op.mod, PLAIN)
            self.mark(p, "w:ins")
            return None
        tags = MOVE_TO if kind == "move_to" else PLAIN
        orig = index_runs(op.orig) if op.orig is not None else None
        segments = self._split_note_refs(op, mod, orig)
        if kind == "move_to" or any(s.kind != "equal" for s in segments):
            self.write_runs(p, segments, mod, orig, tags)
        self.number_text(p, op.orig, op.mod, tags)
        if kind == "move_to":
            self.mark(p, "w:moveTo")
            self.move_range(p, "To", op.move_id)
        return None


def _plain_ppr(p: etree._Element) -> etree._Element | None:
    """A copy of the w:pPr of ``p`` without section break, property change
    or paragraph mark revisions."""
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        return None
    ppr = copy.deepcopy(ppr)
    for el in list(ppr):
        if el.tag in _PPR_AFTER_RPR:
            ppr.remove(el)  # section breaks stay where they are
    rpr = ppr.find(qn("w:rPr"))
    if rpr is not None:
        for el in list(rpr):
            if el.tag in _REVISION_TAGS or el.tag in _FLATTEN_DROP:
                rpr.remove(el)
    return ppr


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
    """Move revisions off the last paragraph mark of a body or cell.

    Accept/Reject All never remove that mark. Its revision moves to the
    nearest preceding paragraph whose mark is not already removed on that
    side, so each side still ends with the right number of paragraphs. A
    moved paragraph's mark (w:moveFrom/w:moveTo) arrives there as w:del/
    w:ins, since that paragraph is not moved text. (A fully deleted or
    inserted paragraph before a table is removed whole and needs no fix.)
    Tables whose rows all go on that side are looked past; a paragraph
    holding a section break never receives a deletion.

    When a deletion moves, the last paragraph takes a copy of the receiving
    paragraph's properties: after Accept All the two merge into one
    paragraph ending with the last mark, which must carry the modified
    document's formatting. The trade-off falls on Reject All, where the
    deleted paragraph shows that formatting (and, for a moved insertion,
    the merged paragraph keeps the inserted paragraph's properties).
    """
    ps = container.findall(qn("w:p"))
    if not ps:
        return
    p = ps[-1]
    nxt = _next_block(p)
    if nxt is not None and nxt.tag != qn("w:sectPr"):
        return
    for rev in _marks(p):
        side = _MARK_SIDE[rev.tag]
        target = _prev_block(p)
        while target is not None and (
                (target.tag == qn("w:p") and any(
                    _MARK_SIDE[m.tag] == side for m in _marks(target)))
                or _table_removed(target, side)):
            target = _prev_block(target)
        if (target is None or target.tag != qn("w:p")
                or target.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None):
            # (a section break's mark must stay: removing it would merge
            # two sections)
            continue
        rev.getparent().remove(rev)
        # The receiving paragraph is not moved text: a moved paragraph's
        # mark becomes a plain inserted/deleted paragraph mark there.
        rev.tag = qn("w:del") if side == "removed" else qn("w:ins")
        add_mark(target, rev)
        if side == "removed":
            _take_properties(p, target)
    rpr = p.find(f"{qn('w:pPr')}/{qn('w:rPr')}")
    if rpr is not None and len(rpr) == 0:
        ppr = rpr.getparent()
        ppr.remove(rpr)
        if len(ppr) == 0:
            p.remove(ppr)


def _table_removed(el: etree._Element, side: str) -> bool:
    """Whether ``el`` is a table whose rows all go on that side of
    Accept/Reject All (the table then vanishes, so a paragraph before it
    can take the last paragraph's mark revision)."""
    if el.tag != qn("w:tbl"):
        return False
    rows = table_rows(el)
    return bool(rows) and all(
        any(_MARK_SIDE.get(m.tag) == side for m in
            (tr.find(qn("w:trPr")) if tr.find(qn("w:trPr")) is not None
             else []))
        for tr in rows)


def _take_properties(p: etree._Element, source: etree._Element) -> None:
    """Give ``p`` a copy of the paragraph properties of ``source``, keeping
    the paragraph mark revisions of ``p``."""
    marks = _marks(p)
    old = p.find(qn("w:pPr"))
    if old is not None:
        p.remove(old)
    ppr = _plain_ppr(source)
    if ppr is not None:
        p.insert(0, ppr)
    for m in marks:
        add_mark(p, m)


# --- Stories --------------------------------------------------------------------

def _element_map(src: etree._Element, dst: etree._Element
                 ) -> dict[etree._Element, etree._Element]:
    """Map every element of ``src`` to its counterpart in the copy ``dst``."""
    return dict(zip(src.iter(), dst.iter()))


def _place(new: etree._Element, cursor: etree._Element | None,
           following: Sequence[etree._Element | None],
           container: etree._Element) -> None:
    """Insert a block only in the original: after ``cursor`` (the previous
    written block), else before the next modified block, else before the
    container's final w:sectPr, else at its end."""
    if cursor is not None:
        cursor.addnext(new)
        return
    nxt = next((e for e in following if e is not None), None)
    if nxt is not None:
        nxt.addprevious(new)
        return
    sect = container.find(qn("w:sectPr"))
    if sect is not None:
        sect.addprevious(new)
    else:
        container.append(new)


def write_story(ops: Sequence, container: etree._Element,
                emap: dict[etree._Element, etree._Element],
                writer: ParagraphWriter) -> None:
    """Write the ops of one story into ``container`` (its copied root, or a
    table cell).

    Blocks of the modified side are changed in place; paragraphs and tables
    only in the original are inserted after the previous written block.
    """
    placed = [emap[op.mod.element] if op.mod is not None else None
              for op in ops]
    cursor: etree._Element | None = None
    for k, op in enumerate(ops):
        here = placed[k]
        if isinstance(op, TableOp):
            new = write_table(op, emap, writer)
        else:
            mod = index_runs(op.mod, emap) if op.mod is not None else None
            new = writer.write_op(op, here, mod)
        if here is not None:
            cursor = here
            continue
        if new is None:
            continue
        _place(new, cursor, placed[k + 1:], container)
        cursor = new


# --- Tables -----------------------------------------------------------------------

def _row_mark(tr: etree._Element, rev: etree._Element) -> None:
    """Mark a whole row as inserted/deleted (``w:trPr/w:ins|w:del``)."""
    trpr = tr.find(qn("w:trPr"))
    if trpr is None:
        trpr = etree.Element(qn("w:trPr"))
        ex = tr.find(qn("w:tblPrEx"))
        tr.insert(tr.index(ex) + 1 if ex is not None else 0, trpr)
    trpr.append(rev)  # after the row properties (no trPrChange is left)


def _deleted_row(row: RowOp, writer: ParagraphWriter) -> etree._Element:
    """A copy of an original row with every cell's paragraphs deleted.

    Cell content is rebuilt from the paragraph ops (nested tables become
    their paragraphs), so nothing of the original package is referenced.
    """
    tr = copy.deepcopy(row.orig.element)
    flatten_revisions(tr)
    _strip_paragraph_ids(tr)
    for tc, ops in zip(row_cells(tr), row.cells):
        for child in list(tc):
            if child.tag != qn("w:tcPr"):
                tc.remove(child)
        for op in ops:
            tc.append(writer.write_op(op, None, None))
        if not ops:
            tc.append(etree.Element(qn("w:p")))
    _row_mark(tr, writer.rev.element("w:del"))
    return tr


def write_table(op: TableOp, emap: dict[etree._Element, etree._Element],
                writer: ParagraphWriter) -> etree._Element | None:
    """Write a table's row ops. A table of the modified side is changed in
    place (returns None); a table only in the original is rebuilt with all
    rows deleted and returned for placing."""
    if op.mod is not None:
        tbl, new = emap[op.mod.element], None
    else:
        tbl = new = copy.deepcopy(op.orig.element)
        flatten_revisions(tbl)
        _strip_paragraph_ids(tbl)
        for child in list(tbl):  # rows, also those in content controls
            if child.tag not in (qn("w:tblPr"), qn("w:tblGrid")):
                tbl.remove(child)
    rows = [emap[r.mod.element] if r.mod is not None else None
            for r in op.rows]
    cursor: etree._Element | None = None
    for k, row in enumerate(op.rows):
        tr = rows[k]
        if tr is None:
            tr = _deleted_row(row, writer)
            _place(tr, cursor, rows[k + 1:], tbl)
        else:
            cells = [emap[tc] for tc in row_cells(row.mod.element)]
            for tc, ops in zip(cells, row.cells):
                write_story(ops, tc, emap, writer)
            if row.op == "insert":
                _row_mark(tr, writer.rev.element("w:ins"))
        cursor = tr
    return new


# --- Notes ------------------------------------------------------------------------

_REL_NS = NS["rel"]
_CT_NS = NS["ct"]
_NOTE_CT = ("application/vnd.openxmlformats-officedocument."
            "wordprocessingml.{}s+xml")


def _notes_part_name(rels: etree._Element | None, kind: str) -> str | None:
    """The part name of the footnotes/endnotes part in the body's rels."""
    if rels is None:
        return None
    for rel in rels:
        if (rel.get("Type", "").endswith(f"/{kind}s")
                and rel.get("TargetMode") != "External"):
            target = rel.get("Target", "")
            return target.lstrip("/") if target.startswith("/") \
                else "word/" + target
    return None


def _first_orig_para(ops: Sequence) -> Para | None:
    for op in ops:
        if isinstance(op, TableOp):
            for row in op.rows:
                for cell in row.cells:
                    found = _first_orig_para(cell)
                    if found is not None:
                        return found
        elif op.orig is not None:
            return op.orig
    return None


class _Package:
    """The redline's XML parts: copies of the modified document's parts,
    created on first use; revisions in story parts are accepted."""

    def __init__(self, mod: Document):
        self.mod = mod
        self.roots: dict[str, etree._Element] = {}
        self.emap: dict[etree._Element, etree._Element] = {}

    def story_part(self, name: str) -> etree._Element:
        if name not in self.roots:
            src = self.mod.xml[name]
            self.roots[name] = root = copy.deepcopy(src)
            self.emap.update(_element_map(src, root))
            flatten_revisions(root)
        return self.roots[name]

    def plain_part(self, name: str) -> etree._Element | None:
        """A copy (made once) of a part that is changed but not flattened."""
        if name not in self.roots and name in self.mod.xml:
            self.roots[name] = copy.deepcopy(self.mod.xml[name])
        return self.roots.get(name)

    def notes_root(self, kind: str) -> etree._Element | None:
        """The footnotes/endnotes part of the redline, created (with its
        relationship and content type) when the modified document has
        none."""
        rels = self.plain_part(BODY_RELS)
        name = _notes_part_name(rels, kind)
        if name is not None and name in self.mod.xml:
            return self.story_part(name)
        types = self.plain_part(CONTENT_TYPES)
        if rels is None or types is None:
            return None
        taken = set(self.mod.parts) | set(self.roots)
        name = next(n for n in (f"word/{kind}s{k or ''}.xml"
                                for k in range(len(taken) + 2))
                    if n not in taken)  # an unrelated part may hold the name
        root = etree.Element(qn(f"w:{kind}s"),
                             nsmap={"w": NS["w"], "r": NS["r"]})
        for nid, typ in (("-1", "separator"), ("0", "continuationSeparator")):
            note = etree.SubElement(root, qn(f"w:{kind}"))
            note.set(qn("w:type"), typ)
            note.set(qn("w:id"), nid)
            r = etree.SubElement(etree.SubElement(note, qn("w:p")), qn("w:r"))
            etree.SubElement(r, qn(f"w:{typ}"))
        self.roots[name] = root
        ids = {rel.get("Id") for rel in rels}
        rid = next(f"rIdBC{k}" for k in range(1, len(ids) + 2)
                   if f"rIdBC{k}" not in ids)
        rel = etree.SubElement(rels, f"{{{_REL_NS}}}Relationship")
        rel.set("Id", rid)
        rel.set("Type", f"{NS['r']}/{kind}s")
        rel.set("Target", name[len("word/"):])
        override = etree.SubElement(types, f"{{{_CT_NS}}}Override")
        override.set("PartName", f"/{name}")
        override.set("ContentType", _NOTE_CT.format(kind))
        return root


# --- Objects of deleted content ------------------------------------------------

_WP_DOCPR = ("{http://schemas.openxmlformats.org/drawingml/2006/"
             "wordprocessingDrawing}docPr")
_W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
_W14_IDS = (f"{{{_W14}}}paraId", f"{{{_W14}}}textId")
_RELS_CT = "application/vnd.openxmlformats-package.relationships+xml"


def _strip_paragraph_ids(el: etree._Element) -> None:
    """Drop w14:paraId/w14:textId from a copy of original content (they
    must be unique in the redline)."""
    for sub in el.iter():
        if isinstance(sub.tag, str):
            for name in _W14_IDS:
                sub.attrib.pop(name, None)


class _Media:
    """Copies the parts that deleted objects of the original point at
    (images, charts and their own parts) into the redline package, under
    new names, relationship ids and content types."""

    def __init__(self, orig: Document, pkg: _Package):
        self.orig = orig
        self.pkg = pkg
        self.part_of = {id(root): name for name, root in orig.xml.items()}
        self.copied: dict[str, str | None] = {}  # original part -> new part
        self.binary: dict[str, bytes] = {}  # new parts not parsed as XML
        self._rels: dict[tuple, str] = {}  # (dest part, rel) -> new id
        self._doc_id: int | None = None
        orig_types = orig.xml.get(CONTENT_TYPES)
        self._overrides = {} if orig_types is None else {
            o.get("PartName", "").lstrip("/"): o.get("ContentType")
            for o in orig_types if o.tag == f"{{{_CT_NS}}}Override"}
        self._defaults = {} if orig_types is None else {
            d.get("Extension", "").lower(): d.get("ContentType")
            for d in orig_types if d.tag == f"{{{_CT_NS}}}Default"}

    # -- ids --

    def fresh_ids(self, el: etree._Element) -> None:
        """Give the drawings of copied original content new wp:docPr ids
        and drop their paragraph ids."""
        for docpr in el.iter(_WP_DOCPR):
            if self._doc_id is None:
                used = [int(d.get("id")) for root in self.pkg.mod.xml.values()
                        for d in root.iter(_WP_DOCPR)
                        if (d.get("id") or "").isdigit()]
                self._doc_id = max(used + [0])
            self._doc_id += 1
            docpr.set("id", str(self._doc_id))
        _strip_paragraph_ids(el)

    # -- parts --

    def _taken(self, name: str) -> bool:
        return (name in self.pkg.mod.parts or name in self.pkg.roots
                or name in self.binary)

    def _rels_root(self, part: str) -> etree._Element:
        name = rels_part_name(part)
        root = self.pkg.plain_part(name)
        if root is None:
            root = etree.Element(f"{{{_REL_NS}}}Relationships",
                                 nsmap={None: _REL_NS})
            self.pkg.roots[name] = root
        return root

    def _content_type(self, src: str, new: str) -> bool:
        """Register the content type of the copy ``new`` of ``src``."""
        types = self.pkg.plain_part(CONTENT_TYPES)
        if types is None:
            return False
        ct = self._overrides.get(src)
        ext = posixpath.splitext(new)[1].lstrip(".").lower()
        if ct is None:
            ct = self._defaults.get(ext)
            if ct is None:
                return False
            have = {d.get("Extension", "").lower(): d.get("ContentType")
                    for d in types if d.tag == f"{{{_CT_NS}}}Default"}
            if have.get(ext) == ct:
                return True
            if ext not in have:
                default = etree.Element(f"{{{_CT_NS}}}Default")
                default.set("Extension", ext)
                default.set("ContentType", ct)
                types.insert(0, default)
                return True
        override = etree.SubElement(types, f"{{{_CT_NS}}}Override")
        override.set("PartName", "/" + new)
        override.set("ContentType", ct)
        return True

    def copy_part(self, src: str) -> str | None:
        """The redline's copy of the original part ``src`` (made once, with
        the parts its own relationships point at), or None."""
        if src in self.copied:
            return self.copied[src]
        if src not in self.orig.parts or src.endswith(".rels"):
            return None
        folder, base = posixpath.split(src)
        new = next(n for n in (posixpath.join(folder, f"bc{k}_{base}")
                               for k in range(1, len(self.binary) + 2
                                              + len(self.pkg.mod.parts)))
                   if not self._taken(n))
        self.copied[src] = new
        self.binary[new] = self.orig.parts[src]
        ok = self._content_type(src, new)
        src_rels = self.orig.xml.get(rels_part_name(src))
        if ok and src_rels is not None:
            rels = etree.Element(f"{{{_REL_NS}}}Relationships",
                                 nsmap={None: _REL_NS})
            for rel in src_rels:
                dup = etree.SubElement(rels, f"{{{_REL_NS}}}Relationship",
                                       attrib=dict(rel.attrib))
                if rel.get("TargetMode") == "External":
                    continue
                target = self.copy_part(resolve_target(src,
                                                       rel.get("Target", "")))
                if target is None:
                    ok = False
                    break
                dup.set("Target", posixpath.relpath(target, folder or "."))
            self.pkg.roots[rels_part_name(new)] = rels
        if not ok:
            self.copied[src] = None
            del self.binary[new]
            self.pkg.roots.pop(rels_part_name(new), None)
            return None
        return new

    def import_refs(self, dup: etree._Element, src: etree._Element,
                    dest: str) -> bool:
        """Point the relationship ids in ``dup`` (a copy of the original
        element ``src``) at copies in the redline part ``dest``; False when
        some reference cannot be carried over."""
        part = self.part_of.get(id(src.getroottree().getroot()))
        if part is None:
            return False
        src_rels = self.orig.xml.get(rels_part_name(part))
        by_id = {} if src_rels is None else {r.get("Id"): r for r in src_rels}
        for sub in dup.iter():
            if not isinstance(sub.tag, str):
                continue
            if sub.tag in _ORIG_REF_TAGS:
                return False
            for name in list(sub.attrib):
                if not is_rel_attr(name):
                    continue
                rel = by_id.get(sub.get(name))
                if rel is None:
                    return False
                rid = self._relationship(rel, part, dest)
                if rid is None:
                    return False
                sub.set(name, rid)
        return True

    def _relationship(self, rel: etree._Element, part: str, dest: str
                      ) -> str | None:
        """Id of a relationship of ``dest`` like ``rel`` (of the original
        ``part``), with its target copied; added once."""
        external = rel.get("TargetMode") == "External"
        if external:
            target = rel.get("Target", "")
        else:
            new = self.copy_part(resolve_target(part, rel.get("Target", "")))
            if new is None:
                return None
            target = posixpath.relpath(new, posixpath.dirname(dest) or ".")
        key = (dest, rel.get("Type"), target, external)
        if key in self._rels:
            return self._rels[key]
        rels = self._rels_root(dest)
        ids = {r.get("Id") for r in rels}
        rid = next(f"rIdBC{k}" for k in range(1, len(ids) + 2)
                   if f"rIdBC{k}" not in ids)
        new_rel = etree.SubElement(rels, f"{{{_REL_NS}}}Relationship")
        new_rel.set("Id", rid)
        new_rel.set("Type", rel.get("Type", ""))
        new_rel.set("Target", target)
        if external:
            new_rel.set("TargetMode", "External")
        self._rels[key] = rid
        return rid


def _plan_notes(cmp: Comparison, pkg: _Package
                ) -> tuple[dict[tuple[str, str], str], dict[str, etree._Element]]:
    """Note ids for references in deleted text, and the re-added notes.

    A note kept in the modified document ("footnote:N") maps its original
    id to its modified id. A note only in the original ("footnote:del:N")
    is re-added to the redline's notes part as a new, empty note with a
    fresh id; its content is written as deleted text by its story ops.
    """
    ids: dict[tuple[str, str], str] = {}
    new_notes: dict[str, etree._Element] = {}
    for key, ops in cmp.stories.items():
        kind, _, rest = key.partition(":")
        if kind not in _NOTE_KINDS:
            continue
        if key in cmp.modified.stories:
            para = _first_orig_para(ops)
            orig_note = None if para is None else next(
                (a for a in para.element.iterancestors(qn(f"w:{kind}"))), None)
            if orig_note is not None:
                ids[(kind, orig_note.get(qn("w:id")))] = \
                    cmp.modified.stories[key].element.get(qn("w:id"))
        elif rest.startswith("del:"):
            src = cmp.original.stories.get(f"{kind}:{rest[4:]}")
            root = pkg.notes_root(kind) if src is not None else None
            if root is None:
                continue
            used = [int(n.get(qn("w:id"))) for n in root
                    if n.get(qn("w:id"), "").lstrip("-").isdigit()]
            note = etree.SubElement(root, qn(f"w:{kind}"))
            note.set(qn("w:id"), str(max(used + [0]) + 1))
            ids[(kind, src.element.get(qn("w:id")))] = note.get(qn("w:id"))
            new_notes[key] = note
    return ids, new_notes


# --- Comments -------------------------------------------------------------------

_COMMENTS_CT = ("application/vnd.openxmlformats-officedocument."
                "wordprocessingml.comments+xml")
_OUT_OF_TEXT = "Comentário fora do texto do parágrafo: {}. Selecione o trecho de novo."


def _quoted(c: Comment, limit: int = 40) -> str:
    """The start of a comment's text, quoted, to name it in a message."""
    text = " ".join(xml_safe(c.text).split())
    if len(text) > limit:
        text = text[:limit - 1].rstrip() + "…"
    return f"\u201c{text}\u201d"


def _para_ops(ops: Iterable) -> Iterable[ParaOp]:
    for op in ops:
        if isinstance(op, TableOp):
            for row in op.rows:
                for cell in row.cells:
                    yield from _para_ops(cell)
        else:
            yield op


def _plan_comments(cmp: Comparison, comments: Sequence[Comment],
                   taken: set[int], written: Iterable[str]
                   ) -> dict[int, list[tuple[int, Comment]]]:
    """Validate ``comments`` and give each an output id (its own when free,
    else the next unused one); grouped by the ``id()`` of the paragraph op.

    ``written`` holds the keys of the stories the redline writes; a comment
    on any other story cannot be placed and is an error.
    """
    written = set(written)
    anchors: dict[str, tuple[ParaOp, bool]] = {}
    for key, ops in cmp.stories.items():
        for op in _para_ops(ops):
            anchors[anchor_uid(op)] = (op, key in written)
    used = set(taken)
    planned: dict[int, list[tuple[int, Comment]]] = {}
    for c in comments:
        found = anchors.get(c.uid)
        if found is None:
            raise CommentError(_OUT_OF_TEXT.format(_quoted(c)))
        op, placeable = found
        if not 0 <= c.start < c.end <= len(redline_text(op)):
            raise CommentError(_OUT_OF_TEXT.format(_quoted(c)))
        if not placeable:
            raise CommentError(f"Não é possível comentar este trecho "
                               f"({_quoted(c)}): ele não existe no documento "
                               "gerado.")
        out_id = c.id
        if out_id in used or out_id < 0:
            out_id = max(used | {0}) + 1
        used.add(out_id)
        planned.setdefault(id(op), []).append((out_id, c))
    return planned


def _comment_element(out_id: int, c: Comment, author: str, date: str
                     ) -> etree._Element:
    el = etree.Element(qn("w:comment"))
    el.set(qn("w:id"), str(out_id))
    el.set(qn("w:author"), author)
    el.set(qn("w:date"), date)
    initials = "".join(w[0] for w in author.split())[:4]
    if initials:
        el.set(qn("w:initials"), initials)
    for k, line in enumerate(xml_safe(c.text).split("\n")):
        p = etree.SubElement(el, qn("w:p"))
        if k == 0:
            r = etree.SubElement(p, qn("w:r"))
            etree.SubElement(r, qn("w:annotationRef"))
        if line:
            t = etree.SubElement(etree.SubElement(p, qn("w:r")), qn("w:t"))
            t.text = line
            t.set(_XML_SPACE, "preserve")
    return el


def _existing_comment_ids(mod: Document) -> set[int]:
    """Comment ids in use in the modified package (comments and markers)."""
    ids: set[int] = set()
    for root in mod.xml.values():
        for el in root.iter(qn("w:comment"), qn("w:commentRangeStart"),
                            qn("w:commentRangeEnd"), qn("w:commentReference")):
            val = el.get(qn("w:id"), "")
            if val.isdigit():
                ids.add(int(val))
    return ids


COMMENT_STYLE = "CommentReference"


def _comment_style(mod: Document) -> str:
    """Id of the modified document's comment reference character style: the
    one with id "CommentReference" or named "annotation reference" (Word's
    built-in name, also in localized files), else "CommentReference"."""
    styles = mod.xml.get(STYLES_PART)
    found = None
    for st in (styles.iter(qn("w:style")) if styles is not None else []):
        sid = st.get(qn("w:styleId"))
        name = st.find(qn("w:name"))
        if sid == COMMENT_STYLE:
            return sid
        if (found is None and sid and name is not None
                and (name.get(qn("w:val")) or "").casefold()
                == "annotation reference"):
            found = sid
    return found or COMMENT_STYLE


def _ensure_comment_style(pkg: _Package, style_id: str) -> None:
    """Define the character style ``style_id`` used by the comment
    reference runs when the styles part lacks it."""
    styles = pkg.plain_part(STYLES_PART)
    if styles is None or any(st.get(qn("w:styleId")) == style_id
                             for st in styles.iter(qn("w:style"))):
        return
    st = etree.SubElement(styles, qn("w:style"))
    st.set(qn("w:type"), "character")
    st.set(qn("w:styleId"), style_id)
    etree.SubElement(st, qn("w:name")).set(qn("w:val"), "annotation reference")
    etree.SubElement(st, qn("w:uiPriority")).set(qn("w:val"), "99")
    etree.SubElement(st, qn("w:semiHidden"))
    etree.SubElement(st, qn("w:unhideWhenUsed"))
    rpr = etree.SubElement(st, qn("w:rPr"))
    etree.SubElement(rpr, qn("w:sz")).set(qn("w:val"), "16")


def _comments_root(pkg: _Package) -> etree._Element | None:
    """The comments part of the redline: the modified document's, or a new
    one with its relationship and content type (added once)."""
    rels = pkg.plain_part(BODY_RELS)
    types = pkg.plain_part(CONTENT_TYPES)
    if rels is None or types is None:
        return None
    name = _notes_part_name(rels, "comment")
    if name is not None and name in pkg.mod.xml:
        return pkg.plain_part(name)
    if name is None:
        taken = set(pkg.mod.parts) | set(pkg.roots)
        name = next(n for n in (f"word/comments{k or ''}.xml"
                                for k in range(len(taken) + 2))
                    if n not in taken)
        ids = {rel.get("Id") for rel in rels}
        rid = next(f"rIdBC{k}" for k in range(1, len(ids) + 2)
                   if f"rIdBC{k}" not in ids)
        rel = etree.SubElement(rels, f"{{{_REL_NS}}}Relationship")
        rel.set("Id", rid)
        rel.set("Type", f"{NS['r']}/comments")
        rel.set("Target", name[len("word/"):])
    root = etree.Element(qn("w:comments"),
                         nsmap={"w": NS["w"], "r": NS["r"]})
    pkg.roots[name] = root
    if not any(o.get("PartName") == f"/{name}" for o in types):
        override = etree.SubElement(types, f"{{{_CT_NS}}}Override")
        override.set("PartName", f"/{name}")
        override.set("ContentType", _COMMENTS_CT)
    return root


# --- Entry point ----------------------------------------------------------------

def write_redline(cmp: Comparison, out_path: str | Path, *,
                  author: str = "BC Compare", date: datetime | None = None,
                  keep_auto_numbering: bool = False,
                  comments: Sequence = ()) -> Path:
    """Write the redline .docx and return its path.

    Every story is written into the modified document's part for it: the
    body, headers/footers (one found only in the original has no part to go
    to and is left out) and notes (a note only in the original is re-added,
    deleted). ``keep_auto_numbering`` keeps Word's automatic numbering
    instead of writing numbers as text. ``comments`` are written as native
    Word comments (same author and date as the tracked changes), each over
    its character range of one paragraph's ``redline_text``; a comment on
    text the redline does not contain (e.g. a header only in the original)
    is left out. Raises ``ValueError`` for a comment whose paragraph or
    range does not exist.
    """
    out_path = Path(out_path)
    mod = cmp.modified
    parts = dict(mod.parts)

    pkg = _Package(mod)
    pkg.story_part(BODY_PART)
    targets: dict[str, etree._Element] = {}
    for key in cmp.stories:
        story = mod.stories.get(key)
        if story is not None:
            pkg.story_part(story.part_name)
            el = pkg.emap[story.element]
            if all(el is not t for t in targets.values()):
                targets[key] = el  # (a part shared by two keys: once)
    note_ids, new_notes = _plan_notes(cmp, pkg)
    targets.update(new_notes)

    others = [el for name, el in mod.xml.items() if name not in pkg.roots]
    rev = Revisions(author, date or datetime.now(),
                    start=_max_revision_id(others) + 1)
    planned = _plan_comments(cmp, comments, _existing_comment_ids(mod),
                             targets)
    media = _Media(cmp.original, pkg)
    writer = ParagraphWriter(
        rev, Numbering(cmp.original, mod, keep_auto_numbering), note_ids,
        planned, media)
    writer.comment_style = _comment_style(mod)
    part_of = {id(root): name for name, root in pkg.roots.items()}
    for key, ops in cmp.stories.items():
        if key in targets:
            writer.dest_part = part_of[id(targets[key].getroottree().getroot())]
            write_story(ops, targets[key], pkg.emap, writer)
    for root in pkg.roots.values():
        writer.drop_placeholders(root)
    if writer.placed:
        _ensure_comment_style(pkg, writer.comment_style)
        croot = _comments_root(pkg)
        for out_id, c in writer.placed:
            croot.append(_comment_element(out_id, c, rev.author, rev.date))
    for root in pkg.roots.values():
        for container in {id(p.getparent()): p.getparent()
                          for p in root.iter(qn("w:p")) if _marks(p)
                          }.values():
            fix_final_marks(container)

    parts.update(media.binary)
    for name, root in pkg.roots.items():
        parts[name] = etree.tostring(root, xml_declaration=True,
                                     encoding="UTF-8", standalone=True)
    save_package(parts, out_path)
    return out_path

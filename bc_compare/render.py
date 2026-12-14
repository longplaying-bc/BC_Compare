"""HTML fragments for the three views (original, modified, redline).

Every paragraph is ``<p data-uid="{anchor_uid}">`` in all views, so the UI can
scroll the panes to the same op. Character accounting of the redline view
(offsets of comments, ``data-rtext-len``): every character of
``redline_text(op)`` is one DOM character, and the text nodes follow that
order. A tab is ``<span class="tab">`` holding "\\t", an object marker
(U+FFFC) is one "◻" character inside an element of class ``obj``: a visible
``<span class="obj">`` (drawings, objects, symbols), an invisible
``<span class="obj oculto">`` (field characters, comment anchors), or
``<sup class="obj nota" data-n="N"><span>◻</span></sup>`` for a note
reference, whose number N is shown by CSS (generated content, not DOM text).
A line break is ``<br>`` (one character, "\\n"). Number labels live in
``<span class="num">`` and are not counted.
"""
from __future__ import annotations

import html
import re

from .differ import anchor_uid, label_segments
from .docx_reader import story_note_id
from .model import Comparison, Document, ParaOp, RowOp, Run, Story, TableOp
from .ooxml import qn
from .redline_writer import redline_text

_SPECIAL = re.compile("([\t\n\ufffc])")
# Word has comments only in these stories (not in headers/footers).
_COMMENTABLE = ("body", "footnote", "endnote")
_NOTE_REFS = {qn("w:footnoteReference"): "footnote",
              qn("w:endnoteReference"): "endnote"}
# Object tokens with no visible content of their own (field structure,
# comment anchors): rendered invisible, still one character.
_HIDDEN = {qn("w:fldChar"), qn("w:commentReference")}

_OBJ = '<span class="obj">◻</span>'
_OBJ_HIDDEN = '<span class="obj oculto">◻</span>'


def _esc(value: str) -> str:
    return html.escape(value, quote=True)


def _text(text: str, obj: str = _OBJ) -> str:
    """Escaped document text; tabs, line breaks and object markers become
    markup (``obj``: the markup of an object marker)."""
    out = []
    for piece in _SPECIAL.split(text):
        if piece == "\t":
            out.append('<span class="tab">\t</span>')
        elif piece == "\n":
            out.append("<br>")
        elif piece == "\ufffc":
            out.append(obj)
        else:
            out.append(_esc(piece))
    return "".join(out)


def _span(cls: str | None, text: str, change: int | None,
          obj: str = _OBJ) -> str:
    if not text:
        return ""
    if cls is None:
        return _text(text, obj)
    attr = "" if change is None else f' data-change="{change}"'
    return f'<span class="{cls}"{attr}>{_text(text, obj)}</span>'


def _first_id(ids: list[int]) -> int | None:
    return ids[0] if ids else None


def _renumber_id(op: ParaOp) -> int | None:
    """Change id of the op's number change: its only change for a
    ``renumber`` op, the second one of a modified renumbered clause."""
    if op.op == "modify" and len(op.change_ids) > 1:
        return op.change_ids[-1]
    return _first_id(op.change_ids)


# --- objects (footnote references, fields, drawings) --------------------------

def _note_numbers(doc: Document) -> dict[tuple[str, str], int]:
    """(kind, w:id) -> the note's number as its story label shows it."""
    out = {}
    for key, story in doc.stories.items():
        nid = story_note_id(story)
        if nid is not None:
            kind, n = key.split(":")[0], key.rsplit(":", 1)[1]
            if n.isdigit():
                out[(kind, nid)] = int(n)
    return out


class _Objects:
    """Markup of the object marker of a segment's run, per view."""

    def __init__(self, cmp: Comparison, view: str) -> None:
        self.cmp, self.view = cmp, view
        self.orig = _note_numbers(cmp.original)
        self.mod = _note_numbers(cmp.modified)

    def _number(self, kind: str, nid: str, deleted: bool) -> int | None:
        if deleted:  # a deleted segment holds an original run
            return self.orig.get((kind, nid))
        n = self.mod.get((kind, nid))
        if n is not None and self.view == "original":
            # The original pane shows the original note's number.
            ops = self.cmp.stories.get(f"{kind}:{n}")
            key = _orig_story_key(ops) if ops else None
            if key and key.rsplit(":", 1)[1].isdigit():
                return int(key.rsplit(":", 1)[1])
        return n

    def markup(self, run: Run, kind: str) -> str:
        r = run.special
        if r is None:
            return _OBJ
        tags = [c.tag for c in r]
        for tag in tags:
            if tag in _NOTE_REFS:
                child = r.find(tag)
                n = self._number(_NOTE_REFS[tag], child.get(qn("w:id")),
                                 kind == "delete")
                if n is None:
                    return _OBJ
                # The number is generated content (CSS), not DOM text: the
                # marker stays one character for the offsets.
                return (f'<sup class="obj nota" data-n="{n}">'
                        '<span>◻</span></sup>')
        if tags and all(t in _HIDDEN or t == qn("w:rPr") for t in tags):
            return _OBJ_HIDDEN
        return _OBJ


# --- paragraphs ---------------------------------------------------------------

def _seg_class(op: ParaOp, kind: str) -> str | None:
    if kind == "insert":
        return "ins"
    if kind == "delete":
        return "movdel" if op.op == "move_from" else "del"
    return "mov" if op.op == "move_to" else None


def _visible(op: ParaOp, view: str) -> bool:
    if view == "original":
        return op.orig is not None and op.op != "move_to"
    if view == "modified":
        return op.mod is not None and op.op != "move_from"
    return True


def _body(op: ParaOp, view: str, objects: _Objects) -> str:
    change = _first_id(op.change_ids)
    labels = label_segments(op)
    parts = []
    for k, s in enumerate(op.segments):
        if view == "original" and s.kind == "insert":
            continue
        if view == "modified" and s.kind == "delete":
            continue
        if op.op == "move_to" and s.kind == "delete":
            continue  # shown once, in the move_from paragraph
        cid = _renumber_id(op) if k in labels else change
        parts.append(_span(_seg_class(op, s.kind), s.text, cid,
                           objects.markup(s.run, s.kind)))
    return "".join(parts)


def _label(op: ParaOp, view: str, keep: bool) -> str:
    if view == "original":
        number = op.orig.number if op.orig else None
        return f'<span class="num">{_esc(number)}</span>' if number else ""
    if view == "modified":
        number = op.mod.number if op.mod else None
        return f'<span class="num">{_esc(number)}</span>' if number else ""
    if keep:
        number = (op.mod or op.orig).number
        return f'<span class="num">{_esc(number)}</span>' if number else ""
    lo = (op.orig.number or None) if op.orig else None
    ln = (op.mod.number or None) if op.mod else None
    if lo == ln:
        items = [("equal", ln)] if ln else []
    else:
        items = [("delete", lo)] if lo else []
        items += [("insert", ln)] if ln else []
    change = _renumber_id(op)
    out = [_span(_seg_class(op, kind), text, change)
           for kind, text in items
           if not (op.op == "move_to" and kind == "delete")]
    # Old and new labels apart ("14. 15."); labels are outside the offsets.
    return f'<span class="num">{" ".join(o for o in out if o)}</span>' if any(out) else ""


def _para(op: ParaOp, view: str, keep: bool, objects: _Objects) -> str:
    if not _visible(op, view):
        return ""
    extra = ""
    if view == "redline":
        extra = f' data-rtext-len="{len(redline_text(op))}"'
    return (f'<p data-uid="{_esc(anchor_uid(op))}" data-op="{op.op}"{extra}>'
            f'{_label(op, view, keep)}{_body(op, view, objects)}</p>')


# --- tables -------------------------------------------------------------------

def _row(row: RowOp, view: str, keep: bool, objects: _Objects) -> str:
    if (view == "original" and row.op == "insert") or (
            view == "modified" and row.op == "delete"):
        return ""
    change = _first_id(row.change_ids)
    attr = "" if change is None else f' data-change="{change}"'
    cells = "".join(
        "<td>" + "".join(_para(p, view, keep, objects) for p in cell) + "</td>"
        for cell in row.cells)
    return f'<tr data-op="{row.op}"{attr}>{cells}</tr>'


def _table(op: TableOp, view: str, keep: bool, objects: _Objects) -> str:
    rows = "".join(_row(r, view, keep, objects) for r in op.rows)
    return f'<table class="doc">{rows}</table>' if rows else ""


# --- stories ------------------------------------------------------------------

def _orig_story_key(ops) -> str | None:
    """Key of the original document's story the ops come from (a paired
    note may sit under the modified note's key), from the uid of the first
    original block: "{story key}:{index}"."""
    for op in ops:
        if op.orig is not None:
            return op.orig.uid.rsplit(":", 1)[0]
    return None


def _story_label(cmp: Comparison, key: str, view: str) -> str:
    story: Story | None = None
    if view == "original":
        story = cmp.original.stories.get(_orig_story_key(cmp.stories[key]))
    if story is None and ":del:" not in key:
        story = cmp.modified.stories.get(key)
    story = story or cmp.original.stories.get(key)
    return story.label if story else key


def _section(cmp: Comparison, key: str, view: str, keep: bool,
             objects: _Objects) -> str:
    blocks = "".join(
        _table(op, view, keep, objects) if isinstance(op, TableOp)
        else _para(op, view, keep, objects)
        for op in cmp.stories[key])
    if not blocks:
        return ""
    kind = key.split(":")[0]
    commentable = ' data-commentable="true"' if kind in _COMMENTABLE else ""
    hidden = " hidden" if key == "body" else ""
    return (f'<section class="story" data-story="{_esc(key)}"{commentable}>'
            f'<h3{hidden}>{_esc(_story_label(cmp, key, view))}</h3>{blocks}</section>')


def render_views(cmp: Comparison, *, keep_auto_numbering: bool = False
                 ) -> dict[str, str]:
    """HTML fragments for the "original", "modified" and "redline" panes."""
    keys = sorted(cmp.stories, key=lambda k: k != "body")  # stable
    return {view: "".join(_section(cmp, k, view, keep_auto_numbering,
                                   _Objects(cmp, view))
                          for k in keys)
            for view in ("original", "modified", "redline")}


# --- change list --------------------------------------------------------------

_FRAG_MAX = 60      # characters of one fragment in the change list
_CONTEXT_WORDS = 3  # words of context around a one-sided change
_MAX_HUNKS = 3


def _clean(text: str) -> str:
    text = text.replace("\ufffc", "").replace("\t", " ").replace("\n", " ")
    return re.sub(r"\s+", " ", text)


def _cut(text: str, keep_end: bool = False) -> str:
    text = _clean(text).strip()
    if len(text) <= _FRAG_MAX:
        return text
    if keep_end:
        return "…" + text[-(_FRAG_MAX - 1):].lstrip()
    return text[:_FRAG_MAX - 1].rstrip() + "…"


def _words(text: str, last: bool) -> str:
    """A few words at the end (``last``) or start of ``text``, with the
    spacing the text has there (so "devido" + ", sem" reads "devido, sem")."""
    text = _clean(text)
    words = list(re.finditer(r"\S+", text))
    if not words:
        return ""
    if last:
        part = words[-_CONTEXT_WORDS:]
        head = "…" if len(words) > len(part) else ""
        return head + text[part[0].start():]
    part = words[:_CONTEXT_WORDS]
    tail = "…" if len(words) > len(part) else ""
    return text[:part[-1].end()] + tail


def _shown(s) -> str:
    """A segment's text for the change list: an object by its label."""
    if s.run.special is not None and s.run.label:
        return s.text.replace("\ufffc", s.run.label)
    return s.text


def _hunks(op: ParaOp) -> list[dict]:
    """Changed stretches of a paragraph (typed number labels left out),
    each with the equal text around it."""
    labels = label_segments(op)
    hunks: list[dict] = []
    equal = ""
    cur: dict | None = None
    for k, s in enumerate(op.segments):
        if k in labels or (op.op == "move_to" and s.kind == "delete"):
            continue
        if s.kind == "equal":
            if cur is not None:
                hunks.append(cur)
                cur = None
            equal += _shown(s)
            continue
        if cur is None:
            if hunks:
                hunks[-1]["after"] = equal
            cur = {"before": equal, "delete": "", "insert": "", "after": ""}
            equal = ""
        cur[s.kind] += _shown(s)
    if cur is not None:
        hunks.append(cur)
    elif hunks:
        hunks[-1]["after"] = equal
    return hunks


def _fragments(c, op: ParaOp | None) -> list[dict]:
    """What changed, for the change list: [{"tipo": "del"|"ins"|"mov"|"eq",
    "texto": ...}]. In-paragraph changes show only the changed words (with a
    few words of context when only one side has text)."""
    def piece(kind: str, text: str) -> list[dict]:
        return [{"tipo": kind, "texto": text}] if text else []

    if c.kind == "renumber":
        out = piece("del", c.old_text)
        if c.old_text and c.new_text:
            out += piece("eq", " → ")
        return out + piece("ins", c.new_text)
    if c.kind == "move":
        return piece("mov", _cut(c.new_text or c.old_text))
    if op is None or op.op in ("insert", "delete", "move_from"):
        return (piece("del", _cut(c.old_text)) if c.kind == "delete"
                else piece("ins", _cut(c.new_text)))
    out: list[dict] = []
    hunks = _hunks(op)
    for n, h in enumerate(hunks[:_MAX_HUNKS]):
        if n:
            out += piece("eq", " … ")
        old, new = _cut(h["delete"]), _cut(h["insert"])
        context = not (old and new) or not re.search(r"\w", old + new)
        # The changed text is shown trimmed; its edge spaces go to the
        # context, which keeps the text's own spacing.
        raw = _clean(h["delete"] or h["insert"])
        lead = " " if raw[:1] == " " else ""
        trail = " " if raw[-1:] == " " else ""
        if context and h["before"].strip():
            before = _words(h["before"], last=True)
            out += piece("eq", before + ("" if before.endswith(" ") else lead))
        out += piece("del", old)
        if old and new:
            out += piece("eq", " → ")
        out += piece("ins", new)
        if context and not h["before"].strip() and h["after"].strip():
            after = _words(h["after"], last=False)
            out += piece("eq", ("" if after.startswith(" ") else trail) + after)
    if len(hunks) > _MAX_HUNKS:
        out += piece("eq", " …")
    return out


def _para_ops(ops):
    for op in ops:
        if isinstance(op, TableOp):
            for row in op.rows:
                for cell in row.cells:
                    yield from cell
        else:
            yield op


def changes_json(cmp: Comparison) -> list[dict]:
    """The change list for the UI. ``trechos`` is what changed, ready to
    show (see ``_fragments``); ``old_text``/``new_text`` are the snippets of
    the paragraphs."""
    anchors = {anchor_uid(op): op for ops in cmp.stories.values()
               for op in _para_ops(ops)}
    return [{"id": c.id, "kind": c.kind, "location": c.location,
             "old_text": c.old_text, "new_text": c.new_text, "uid": c.uid,
             "trechos": _fragments(c, anchors.get(c.uid))}
            for c in cmp.changes]


def summary(cmp: Comparison) -> dict[str, int]:
    counts = {k: 0 for k in
              ("insert", "delete", "replace", "move", "renumber")}
    for c in cmp.changes:
        counts[c.kind] += 1
    counts["total"] = len(cmp.changes)
    return counts

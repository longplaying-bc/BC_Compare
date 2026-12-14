"""HTML fragments for the three views (original, modified, redline).

Every paragraph is ``<p data-uid="{anchor_uid}">`` in all views, so the UI can
scroll the panes to the same op. Character accounting of the redline view
(offsets of comments, ``data-rtext-len``): every character of
``redline_text(op)`` is one DOM character, and the text nodes follow that
order. A tab is ``<span class="tab">`` holding "\\t", an object marker is
``<span class="obj">`` holding "◻" (one character, stands for U+FFFC), a line
break is ``<br>`` (one character, "\\n"). Number labels live in
``<span class="num">`` and are not counted.
"""
from __future__ import annotations

import html
import re

from .differ import anchor_uid
from .model import Comparison, ParaOp, RowOp, Story, TableOp
from .redline_writer import redline_text

_SPECIAL = re.compile("([\t\n￼])")
# Word has comments only in these stories (not in headers/footers).
_COMMENTABLE = ("body", "footnote", "endnote")


def _esc(value: str) -> str:
    return html.escape(value, quote=True)


def _text(text: str) -> str:
    """Escaped document text; tabs, line breaks and object markers become
    markup."""
    out = []
    for piece in _SPECIAL.split(text):
        if piece == "\t":
            out.append('<span class="tab">\t</span>')
        elif piece == "\n":
            out.append("<br>")
        elif piece == "￼":
            out.append('<span class="obj">◻</span>')
        else:
            out.append(_esc(piece))
    return "".join(out)


def _span(cls: str | None, text: str, change: int | None) -> str:
    if not text:
        return ""
    if cls is None:
        return _text(text)
    attr = "" if change is None else f' data-change="{change}"'
    return f'<span class="{cls}"{attr}>{_text(text)}</span>'


def _first_id(ids: list[int]) -> int | None:
    return ids[0] if ids else None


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


def _body(op: ParaOp, view: str) -> str:
    change = _first_id(op.change_ids)
    parts = []
    for s in op.segments:
        if view == "original" and s.kind == "insert":
            continue
        if view == "modified" and s.kind == "delete":
            continue
        if op.op == "move_to" and s.kind == "delete":
            continue  # shown once, in the move_from paragraph
        parts.append(_span(_seg_class(op, s.kind), s.text, change))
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
    change = _first_id(op.change_ids)
    out = [_span(_seg_class(op, kind), text, change)
           for kind, text in items
           if not (op.op == "move_to" and kind == "delete")]
    return f'<span class="num">{"".join(out)}</span>' if any(out) else ""


def _para(op: ParaOp, view: str, keep: bool) -> str:
    if not _visible(op, view):
        return ""
    extra = ""
    if view == "redline":
        extra = f' data-rtext-len="{len(redline_text(op))}"'
    return (f'<p data-uid="{_esc(anchor_uid(op))}" data-op="{op.op}"{extra}>'
            f'{_label(op, view, keep)}{_body(op, view)}</p>')


# --- tables -------------------------------------------------------------------

def _row(row: RowOp, view: str, keep: bool) -> str:
    if (view == "original" and row.op == "insert") or (
            view == "modified" and row.op == "delete"):
        return ""
    change = _first_id(row.change_ids)
    attr = "" if change is None else f' data-change="{change}"'
    cells = "".join(
        "<td>" + "".join(_para(p, view, keep) for p in cell) + "</td>"
        for cell in row.cells)
    return f'<tr data-op="{row.op}"{attr}>{cells}</tr>'


def _table(op: TableOp, view: str, keep: bool) -> str:
    rows = "".join(_row(r, view, keep) for r in op.rows)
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


def _section(cmp: Comparison, key: str, view: str, keep: bool) -> str:
    blocks = "".join(
        _table(op, view, keep) if isinstance(op, TableOp)
        else _para(op, view, keep)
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
    return {view: "".join(_section(cmp, k, view, keep_auto_numbering)
                          for k in keys)
            for view in ("original", "modified", "redline")}


def changes_json(cmp: Comparison) -> list[dict]:
    return [{"id": c.id, "kind": c.kind, "location": c.location,
             "old_text": c.old_text, "new_text": c.new_text, "uid": c.uid}
            for c in cmp.changes]


def summary(cmp: Comparison) -> dict[str, int]:
    counts = {k: 0 for k in
              ("insert", "delete", "replace", "move", "renumber")}
    for c in cmp.changes:
        counts[c.kind] += 1
    counts["total"] = len(cmp.changes)
    return counts

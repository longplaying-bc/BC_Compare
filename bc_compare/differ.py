"""Compare two documents: story alignment, paragraph pairing, word diff."""
from __future__ import annotations

import re
from difflib import SequenceMatcher

from .model import (Block, Change, Comparison, Document, Op, Para, ParaOp,
                    Row, RowOp, Segment, Table, TableOp)

_TOKEN_RE = re.compile(r"\w+|\s+|[^\w\s]")
_WORD_RE = re.compile(r"\w")

# Paragraphs inside a replace block are paired only at or above this ratio
# (SequenceMatcher ratio over their word/punctuation tokens).
PAIR_RATIO = 0.5
# Above this many candidate pairs the pairing DP only compares blocks near
# the diagonal, so a fully rewritten document still compares in seconds.
_FULL_DP_LIMIT = 10_000
_DP_BAND = 25


def tokenize(text: str) -> list[str]:
    """Split text into words, whitespace runs and single punctuation marks."""
    return _TOKEN_RE.findall(text)


# --- Word diff ---------------------------------------------------------------

def _para_tokens(para: Para) -> tuple[list[str], list[int], set[int]]:
    """Tokens of a paragraph, their start offsets in ``para.text`` and the
    indexes of tokens that are special runs.

    Special runs (tab, break, footnote reference...) always form a token of
    their own, so a token never spans a special run boundary.
    """
    tokens: list[str] = []
    starts: list[int] = []
    specials: set[int] = set()
    pos = 0
    chunk = ""

    def flush(end: int) -> None:
        nonlocal chunk
        offset = end - len(chunk)
        for m in _TOKEN_RE.finditer(chunk):
            tokens.append(m.group())
            starts.append(offset + m.start())
        chunk = ""

    for run in para.runs:
        if run.special is not None:
            flush(pos)
            if run.text:
                specials.add(len(tokens))
                tokens.append(run.text)
                starts.append(pos)
        else:
            chunk += run.text
        pos += len(run.text)
    flush(pos)
    return tokens, starts, specials


def _slice(para: Para, start: int, end: int, kind: str) -> list[Segment]:
    """Segments covering ``para.text[start:end]``, one per overlapped run."""
    out: list[Segment] = []
    pos = 0
    for run in para.runs:
        r_end = pos + len(run.text)
        lo, hi = max(start, pos), min(end, r_end)
        if lo < hi:
            out.append(Segment(kind, run.text[lo - pos:hi - pos], run))
        pos = r_end
        if pos >= end:
            break
    return out


def _whole(para: Para, kind: str) -> list[Segment]:
    return [Segment(kind, r.text, r) for r in para.runs if r.text]


def _merge(segments: list[Segment]) -> list[Segment]:
    """Join neighbours that share kind and source run."""
    out: list[Segment] = []
    for seg in segments:
        if out and out[-1].kind == seg.kind and out[-1].run is seg.run:
            out[-1] = Segment(seg.kind, out[-1].text + seg.text, seg.run)
        else:
            out.append(seg)
    return out


_CLOSERS = {")": "(", "]": "[", "}": "{", "”": "“", "»": "«"}
_OPENERS = {v: k for k, v in _CLOSERS.items()}


def _unclosed(tokens: list[str], opener: str, closer: str) -> int:
    return tokens.count(opener) - tokens.count(closer)


def _balance(ops: list[list], t_o: list[str], t_m: list[str]) -> None:
    """Pull brackets that close/open a change region into it.

    "30 (trinta" deleted next to a kept ") dias" becomes "30 (trinta)"
    deleted. Equal stretches have identical tokens on both sides, so moving
    a boundary token keeps both sides consistent.
    """
    for r, op in enumerate(ops):
        if op[0] == "equal":
            continue
        if r + 1 < len(ops):
            nxt = ops[r + 1]
            while nxt[2] > nxt[1]:
                opener = _CLOSERS.get(t_o[nxt[1]])
                if opener is None or max(
                        _unclosed(t_o[op[1]:op[2]], opener, t_o[nxt[1]]),
                        _unclosed(t_m[op[3]:op[4]], opener, t_o[nxt[1]])) <= 0:
                    break
                op[2] += 1
                op[4] += 1
                nxt[1] += 1
                nxt[3] += 1
        if r > 0:
            prev = ops[r - 1]
            while prev[2] > prev[1]:
                closer = _OPENERS.get(t_o[prev[2] - 1])
                if closer is None or max(
                        -_unclosed(t_o[op[1]:op[2]], t_o[prev[2] - 1], closer),
                        -_unclosed(t_m[op[3]:op[4]], t_o[prev[2] - 1], closer)
                ) <= 0:
                    break
                op[1] -= 1
                op[3] -= 1
                prev[2] -= 1
                prev[4] -= 1


def _coalesce(ops: list[list]) -> list[list]:
    """Drop empty equal stretches and join neighbouring changes."""
    out: list[list] = []
    for op in ops:
        if op[0] == "equal" and op[2] == op[1]:
            continue
        if op[0] != "equal" and out and out[-1][0] != "equal":
            out[-1][0], out[-1][2], out[-1][4] = "replace", op[2], op[4]
        else:
            out.append(op)
    return out


def _opcodes(t_o: list[str], t_m: list[str], specials_o: set[int],
             specials_m: set[int]) -> list[tuple[str, int, int, int, int]]:
    """Token opcodes, with readable change regions.

    An equal stretch made only of whitespace/punctuation that sits between
    two changes is folded into them, and brackets left half inside a change
    are pulled in, so "30 (trinta)" -> "45 (quarenta e cinco)" reads as one
    replacement instead of words around a kept "(" and ")". Special-run
    tokens (footnote references, tabs, breaks) are never folded: a kept
    special run must stay equal so the writer emits it exactly once.
    """
    raw = SequenceMatcher(None, t_o, t_m, autojunk=False).get_opcodes()
    ops: list[list] = []
    for k, (tag, i1, i2, j1, j2) in enumerate(raw):
        if (tag == "equal" and 0 < k < len(raw) - 1
                and not any(_WORD_RE.search(t_m[j]) or j in specials_m
                            for j in range(j1, j2))
                and not any(i in specials_o for i in range(i1, i2))):
            tag = "replace"
        ops.append([tag, i1, i2, j1, j2])
    ops = _coalesce(ops)
    _balance(ops, t_o, t_m)
    return [tuple(op) for op in _coalesce(ops)]


def diff_para(orig: Para | None, mod: Para | None) -> list[Segment]:
    """Word-level diff of two paragraphs as slices of their source runs."""
    if orig is None and mod is None:
        return []
    if orig is None:
        return _whole(mod, "insert")
    if mod is None:
        return _whole(orig, "delete")
    if orig.text == mod.text:
        return _whole(mod, "equal")

    t_o, s_o, specials_o = _para_tokens(orig)
    t_m, s_m, specials_m = _para_tokens(mod)
    bound_o, bound_m = s_o + [len(orig.text)], s_m + [len(mod.text)]
    segments: list[Segment] = []
    for tag, i1, i2, j1, j2 in _opcodes(t_o, t_m, specials_o, specials_m):
        if tag == "equal":
            segments += _slice(mod, bound_m[j1], bound_m[j2], "equal")
            continue
        if i2 > i1:
            segments += _slice(orig, bound_o[i1], bound_o[i2], "delete")
        if j2 > j1:
            segments += _slice(mod, bound_m[j1], bound_m[j2], "insert")
    return _merge(segments)


# --- Block alignment ---------------------------------------------------------

def _norm(text: str) -> str:
    return " ".join(text.split()).casefold()


def _row_key(row: Row) -> str:
    return "␟".join("\n".join(_norm(p.text) for p in cell) for cell in row.cells)


def _block_key(block: Block) -> str:
    """Alignment key; the numbering label is not part of Para.text."""
    if isinstance(block, Table):
        return "T" + "␞".join(_row_key(r) for r in block.rows)
    return "P" + _norm(block.text)


def _words(key: str) -> list[str]:
    """Non-space tokens of a block key (without its kind prefix)."""
    return [t for t in tokenize(key[1:]) if not t.isspace()]


def _pair_block(orig: list[Block], mod: list[Block], k_o: list[str],
                k_m: list[str]) -> list[tuple[Block | None, Block | None]]:
    """Pair blocks of a replace region in order, maximizing summed similarity.

    Only blocks of the same kind with ratio >= PAIR_RATIO are paired; the
    others become deletes and inserts (deletes first between two pairs).
    """
    n, m = len(orig), len(mod)
    w_o = [_words(k) for k in k_o]
    w_m = [_words(k) for k in k_m]
    band = None if n * m <= _FULL_DP_LIMIT else _DP_BAND
    sim: dict[tuple[int, int], float] = {}
    sm = SequenceMatcher(None, autojunk=False)
    for j in range(m):
        sm.set_seq2(w_m[j])
        for i in range(n):
            if band is not None and abs(j - i * m / n) > band:
                continue
            if k_o[i][:1] != k_m[j][:1]:
                continue
            sm.set_seq1(w_o[i])
            if (sm.real_quick_ratio() >= PAIR_RATIO
                    and sm.quick_ratio() >= PAIR_RATIO):
                r = sm.ratio()
                if r >= PAIR_RATIO:
                    sim[i, j] = r

    # dp[i][j] = best score pairing orig[:i] with mod[:j]
    dp = [[0.0] * (m + 1) for _ in range(n + 1)]
    for i in range(1, n + 1):
        row, prev = dp[i], dp[i - 1]
        for j in range(1, m + 1):
            best = max(prev[j], row[j - 1])
            s = sim.get((i - 1, j - 1))
            if s is not None and prev[j - 1] + s > best:
                best = prev[j - 1] + s
            row[j] = best

    pairs: list[tuple[int, int]] = []
    i, j = n, m
    while i and j:
        s = sim.get((i - 1, j - 1))
        if s is not None and dp[i][j] == dp[i - 1][j - 1] + s:
            pairs.append((i - 1, j - 1))
            i, j = i - 1, j - 1
        elif dp[i][j] == dp[i - 1][j]:
            i -= 1
        else:
            j -= 1
    pairs.reverse()

    out: list[tuple[Block | None, Block | None]] = []
    i = j = 0
    for pi, pj in pairs + [(n, m)]:
        out += [(orig[k], None) for k in range(i, pi)]
        out += [(None, mod[k]) for k in range(j, pj)]
        if pi < n:
            out.append((orig[pi], mod[pj]))
        i, j = pi + 1, pj + 1
    return out


def align_blocks(orig: list[Block], mod: list[Block]
                 ) -> list[tuple[Block | None, Block | None]]:
    """Align two block lists; None marks an unmatched side."""
    k_o = [_block_key(b) for b in orig]
    k_m = [_block_key(b) for b in mod]
    out: list[tuple[Block | None, Block | None]] = []
    sm = SequenceMatcher(None, k_o, k_m, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            out += list(zip(orig[i1:i2], mod[j1:j2]))
        elif tag == "delete":
            out += [(b, None) for b in orig[i1:i2]]
        elif tag == "insert":
            out += [(None, b) for b in mod[j1:j2]]
        else:
            out += _pair_block(orig[i1:i2], mod[j1:j2], k_o[i1:i2], k_m[j1:j2])
    return out


# --- Ops ---------------------------------------------------------------------

def para_op(orig: Para | None, mod: Para | None) -> ParaOp:
    segments = diff_para(orig, mod)
    if orig is None:
        kind = "insert"
    elif mod is None:
        kind = "delete"
    elif all(s.kind == "equal" for s in segments):
        kind = "equal"
    else:
        kind = "modify"
    return ParaOp(kind, orig, mod, segments)


def _row_paras_op(row: Row, side: str) -> RowOp:
    """A row present on one side only: every paragraph inserted or deleted."""
    if side == "insert":
        cells = [[para_op(None, p) for p in cell] for cell in row.cells]
        return RowOp("insert", None, row, cells)
    cells = [[para_op(p, None) for p in cell] for cell in row.cells]
    return RowOp("delete", row, None, cells)


def table_op(orig: Table | None, mod: Table | None) -> TableOp:
    """Compare a table as a whole (row-level alignment comes later).

    Tables with the same normalized content pair row by row and paragraph by
    paragraph; any other pair is emitted as all rows deleted, then inserted.
    """
    if orig is not None and mod is not None and \
            _block_key(orig) == _block_key(mod):
        rows = []
        for r_o, r_m in zip(orig.rows, mod.rows):
            cells = [[para_op(p_o, p_m) for p_o, p_m in zip(c_o, c_m)]
                     for c_o, c_m in zip(r_o.cells, r_m.cells)]
            changed = any(p.op != "equal" for c in cells for p in c)
            rows.append(RowOp("modify" if changed else "equal", r_o, r_m, cells))
        return TableOp(orig, mod, rows)
    rows = [_row_paras_op(r, "delete") for r in (orig.rows if orig else [])]
    rows += [_row_paras_op(r, "insert") for r in (mod.rows if mod else [])]
    return TableOp(orig, mod, rows)


def story_ops(orig: list[Block], mod: list[Block]) -> list[Op]:
    ops: list[Op] = []
    for b_o, b_m in align_blocks(orig, mod):
        if isinstance(b_o, Table) or isinstance(b_m, Table):
            ops.append(table_op(b_o, b_m))
        else:
            ops.append(para_op(b_o, b_m))
    return ops


# --- Change list -------------------------------------------------------------

def _is_blank(op: ParaOp) -> bool:
    return not any((p.text.strip() if p else "") for p in (op.orig, op.mod))


def _change_kind(op: ParaOp) -> str:
    if op.op in ("insert", "delete"):
        return op.op
    has_ins = any(s.kind == "insert" for s in op.segments)
    has_del = any(s.kind == "delete" for s in op.segments)
    if has_ins and has_del:
        return "replace"
    return "insert" if has_ins else "delete"


class _ChangeCollector:
    """Assigns Change entries to changed ParaOps of one comparison."""

    def __init__(self) -> None:
        self.changes: list[Change] = []

    def story(self, key: str, label: str, ops: list[Op]) -> None:
        self.key, self.label = key, label
        self.num_mod: str | None = None
        self.num_orig: str | None = None
        for op in ops:
            if isinstance(op, TableOp):
                for row in op.rows:
                    for cell in row.cells:
                        for p in cell:
                            row.change_ids += self._para(p)
            else:
                self._para(op)

    def _location(self) -> str:
        number = self.num_mod or self.num_orig
        return f"Cl. {number.rstrip('.')}" if number else self.label

    def _para(self, op: ParaOp) -> list[int]:
        if op.mod is not None and op.mod.number:
            self.num_mod = op.mod.number
        if op.orig is not None and op.orig.number:
            self.num_orig = op.orig.number
        if op.op == "equal" or _is_blank(op):
            return []
        change = Change(
            id=len(self.changes) + 1, kind=_change_kind(op), story=self.key,
            location=self._location(),
            old_text=op.orig.text if op.orig else "",
            new_text=op.mod.text if op.mod else "",
            uid=(op.mod or op.orig).uid)
        self.changes.append(change)
        op.change_ids.append(change.id)
        return [change.id]


def compare(orig: Document, mod: Document) -> Comparison:
    """Compare every story; a story present on one side only is all ins/del."""
    keys = list(orig.stories) + [k for k in mod.stories if k not in orig.stories]
    stories: dict[str, list[Op]] = {}
    collector = _ChangeCollector()
    for key in keys:
        s_o, s_m = orig.stories.get(key), mod.stories.get(key)
        ops = story_ops(s_o.blocks if s_o else [], s_m.blocks if s_m else [])
        stories[key] = ops
        collector.story(key, (s_m or s_o).label, ops)
    return Comparison(orig, mod, stories, collector.changes)

"""Compare two documents: story alignment, paragraph pairing, word diff."""
from __future__ import annotations

import re
from bisect import bisect_left, bisect_right
from collections.abc import Iterator
from difflib import SequenceMatcher
from itertools import count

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

# Below this key length (characters) a pair whose token ratio misses
# PAIR_RATIO is also tried with a character ratio, so a one-word paragraph
# edit ("Objeto" -> "Objetivo") pairs as a modification.
_SHORT_KEY = 40
# Joiners inside row keys: between cells and between paragraphs of a cell.
# Neither is whitespace, so tokenization keeps the boundaries.
_CELL_JOIN = "␟"
_PARA_JOIN = "␤"


def _norm(text: str) -> str:
    return " ".join(text.split()).casefold()


def _row_body(row: Row) -> str:
    return _CELL_JOIN.join(_PARA_JOIN.join(_norm(p.text) for p in cell)
                           for cell in row.cells)


def _row_key(row: Row) -> str:
    return "R" + _row_body(row)


def _block_key(block: Block) -> str:
    """Alignment key; the numbering label is not part of Para.text."""
    if isinstance(block, Table):
        return "T" + "␞".join(_row_body(r) for r in block.rows)
    return "P" + _norm(block.text)


def _words(key: str) -> list[str]:
    """Non-space tokens of a key (without its kind prefix)."""
    return [t for t in tokenize(key[1:]) if not t.isspace()]


def _pair_block(orig: list, mod: list, k_o: list[str], k_m: list[str]
                ) -> list[tuple]:
    """Pair items of a replace region in order, maximizing summed similarity.

    Only items of the same kind (key prefix) with ratio >= PAIR_RATIO are
    paired; the others become deletes and inserts (deletes first between two
    pairs). The ratio is over word/punctuation tokens; short keys that miss
    it fall back to a character ratio.
    """
    n, m = len(orig), len(mod)
    w_o = [_words(k) for k in k_o]
    w_m = [_words(k) for k in k_m]
    band = None if n * m <= _FULL_DP_LIMIT else _DP_BAND
    sim: dict[tuple[int, int], float] = {}
    sm = SequenceMatcher(None, autojunk=False)
    chars = SequenceMatcher(None, autojunk=False)
    for j in range(m):
        sm.set_seq2(w_m[j])
        short_m = len(k_m[j]) - 1 < _SHORT_KEY
        if short_m:
            chars.set_seq2(k_m[j][1:])
        for i in range(n):
            if band is not None and abs(j - i * m / n) > band:
                continue
            if k_o[i][:1] != k_m[j][:1]:
                continue
            sm.set_seq1(w_o[i])
            r = 0.0
            if (sm.real_quick_ratio() >= PAIR_RATIO
                    and sm.quick_ratio() >= PAIR_RATIO):
                r = sm.ratio()
            if r < PAIR_RATIO and short_m and len(k_o[i]) - 1 < _SHORT_KEY:
                chars.set_seq1(k_o[i][1:])
                r = chars.ratio()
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

    out: list[tuple] = []
    i = j = 0
    for pi, pj in pairs + [(n, m)]:
        out += [(orig[k], None) for k in range(i, pi)]
        out += [(None, mod[k]) for k in range(j, pj)]
        if pi < n:
            out.append((orig[pi], mod[pj]))
        i, j = pi + 1, pj + 1
    return out


def _align(orig: list, mod: list, k_o: list[str], k_m: list[str]
           ) -> list[tuple]:
    """Align two item lists by their keys; None marks an unmatched side."""
    out: list[tuple] = []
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


def align_blocks(orig: list[Block], mod: list[Block]
                 ) -> list[tuple[Block | None, Block | None]]:
    """Align two block lists; None marks an unmatched side."""
    return _align(orig, mod, [_block_key(b) for b in orig],
                  [_block_key(b) for b in mod])


# --- Ops ---------------------------------------------------------------------

# A typed clause number at the start of a paragraph: "14.", "15.2", "3)",
# "a)", "(b)", "iv." followed by whitespace or the end of the text.
_LEAD_NUM_RE = re.compile(
    r"\s*(\d+(?:\.\d+)*[.)]|\d+(?:\.\d+)+|[a-zA-Z][.)]|\([a-zA-Z0-9]+\)"
    r"|[ivxlcdmIVXLCDM]+[.)])(?=\s|$)")


def _typed_renumber(a: str, b: str) -> tuple[str, str] | None:
    """(old, new) when two texts differ only in their leading number."""
    ma, mb = _LEAD_NUM_RE.match(a), _LEAD_NUM_RE.match(b)
    if (ma and mb and ma.group(1) != mb.group(1)
            and a[:ma.start(1)] == b[:mb.start(1)]
            and a[ma.end():] == b[mb.end():]):
        return ma.group(1), mb.group(1)
    return None


def para_op(orig: Para | None, mod: Para | None) -> ParaOp:
    """Op for an aligned paragraph pair.

    A pair with equal text but a different automatic number, or whose texts
    differ only in a typed leading number, is a ``renumber``.
    """
    segments = diff_para(orig, mod)
    if orig is None:
        return ParaOp("insert", orig, mod, segments)
    if mod is None:
        return ParaOp("delete", orig, mod, segments)
    if all(s.kind == "equal" for s in segments):
        if orig.number != mod.number:
            return ParaOp("renumber", orig, mod, segments,
                          old_number=orig.number, new_number=mod.number)
        return ParaOp("equal", orig, mod, segments)
    typed = _typed_renumber(orig.text, mod.text)
    if typed is not None:
        return ParaOp("renumber", orig, mod, segments,
                      old_number=typed[0], new_number=typed[1])
    return ParaOp("modify", orig, mod, segments)


def _row_one_side(row: Row, side: str) -> RowOp:
    """A row present on one side only: every paragraph inserted or deleted."""
    if side == "insert":
        cells = [[para_op(None, p) for p in cell] for cell in row.cells]
        return RowOp("insert", None, row, cells)
    cells = [[para_op(p, None) for p in cell] for cell in row.cells]
    return RowOp("delete", row, None, cells)


def _row_pair(r_o: Row, r_m: Row) -> list[RowOp]:
    """Matched rows: per-cell paragraph alignment (a one-paragraph cell pairs
    with its counterpart directly), or delete + insert when the cell count
    differs."""
    if len(r_o.cells) != len(r_m.cells):
        return [_row_one_side(r_o, "delete"), _row_one_side(r_m, "insert")]
    cells = [[para_op(c_o[0], c_m[0])] if len(c_o) == len(c_m) == 1
             else [para_op(p_o, p_m) for p_o, p_m in align_blocks(c_o, c_m)]
             for c_o, c_m in zip(r_o.cells, r_m.cells)]
    changed = any(p.op != "equal" for c in cells for p in c)
    return [RowOp("modify" if changed else "equal", r_o, r_m, cells)]


def _columns(table: Table) -> int:
    return max((len(r.cells) for r in table.rows), default=0)


def table_op(orig: Table | None, mod: Table | None) -> TableOp:
    """Compare a table row by row.

    Rows are aligned like paragraphs. A table whose column count changed and
    that has no equal row is emitted as all rows deleted, then inserted.
    """
    if orig is None or mod is None:
        rows = [_row_one_side(r, "delete") for r in (orig.rows if orig else [])]
        rows += [_row_one_side(r, "insert") for r in (mod.rows if mod else [])]
        return TableOp(orig, mod, rows)
    k_o = [_row_key(r) for r in orig.rows]
    k_m = [_row_key(r) for r in mod.rows]
    pairs = _align(orig.rows, mod.rows, k_o, k_m)
    key_of = {id(r): k for r, k in zip(orig.rows + mod.rows, k_o + k_m)}
    any_equal = any(a is not None and b is not None
                    and key_of[id(a)] == key_of[id(b)] for a, b in pairs)
    if _columns(orig) != _columns(mod) and not any_equal:
        rows = [_row_one_side(r, "delete") for r in orig.rows]
        rows += [_row_one_side(r, "insert") for r in mod.rows]
        return TableOp(orig, mod, rows)
    rows: list[RowOp] = []
    for r_o, r_m in pairs:
        if r_o is None:
            rows.append(_row_one_side(r_m, "insert"))
        elif r_m is None:
            rows.append(_row_one_side(r_o, "delete"))
        else:
            rows += _row_pair(r_o, r_m)
    return TableOp(orig, mod, rows)


# --- Moves -------------------------------------------------------------------

MOVE_RATIO = 0.90
MOVE_MIN_LEN = 20
# Cheap prefilter before the character ratio, for paragraphs of at least
# _MOVE_BIGRAM_MIN words: share of distinct word bigrams in common. Text that
# is 90% equal by characters keeps most of its bigrams; unrelated text built
# from the same vocabulary does not.
_MOVE_BIGRAM_MIN = 8
_MOVE_BIGRAM_SHARE = 0.5
# Two lengths can only reach MOVE_RATIO if min/max >= this.
_MOVE_LEN_SHARE = MOVE_RATIO / (2 - MOVE_RATIO)


def _move_candidates(ops: list[Op], kind: str, side: str
                     ) -> list[tuple[int, str, set | None]]:
    out = []
    for k, op in enumerate(ops):
        if isinstance(op, ParaOp) and op.op == kind:
            text = _norm(getattr(op, side).text)
            if len(text) >= MOVE_MIN_LEN:
                words = text.split()
                bigrams = (set(zip(words, words[1:]))
                           if len(words) >= _MOVE_BIGRAM_MIN else None)
                out.append((k, text, bigrams))
    return out


def _detect_moves(ops: list[Op], move_ids: Iterator[int]) -> None:
    """Turn leftover deleted/inserted paragraphs that match into moves.

    Candidates have normalized text of at least MOVE_MIN_LEN characters on
    both sides and a character similarity >= MOVE_RATIO; the best match is
    paired first. The ``move_from`` op keeps the original paragraph (all
    deleted); the ``move_to`` op carries the word diff from the original.
    """
    ins = _move_candidates(ops, "insert", "mod")
    dels = sorted(_move_candidates(ops, "delete", "orig"),
                  key=lambda c: len(c[1]))
    if not dels or not ins:
        return
    del_lens = [len(c[1]) for c in dels]
    scored: list[tuple[float, int, int]] = []
    sm = SequenceMatcher(None, autojunk=False)
    for j, t_m, b_m in ins:
        lo = bisect_left(del_lens, len(t_m) * _MOVE_LEN_SHARE)
        hi = bisect_right(del_lens, len(t_m) / _MOVE_LEN_SHARE)
        if lo == hi:
            continue
        sm.set_seq2(t_m)
        for i, t_o, b_o in dels[lo:hi]:
            if (b_o is not None and b_m is not None and len(b_o & b_m)
                    < _MOVE_BIGRAM_SHARE * max(len(b_o), len(b_m))):
                continue
            sm.set_seq1(t_o)
            if sm.quick_ratio() < MOVE_RATIO:
                continue
            r = sm.ratio()
            if r >= MOVE_RATIO:
                scored.append((-r, i, j))
    scored.sort()
    used: set[int] = set()
    for _, i, j in scored:
        if i in used or j in used:
            continue
        used.update((i, j))
        p_o, p_m = ops[i].orig, ops[j].mod
        mid = next(move_ids)
        ops[i] = ParaOp("move_from", p_o, None, _whole(p_o, "delete"),
                        move_id=mid)
        ops[j] = ParaOp("move_to", p_o, p_m, diff_para(p_o, p_m), move_id=mid)


def story_ops(orig: list[Block], mod: list[Block],
              move_ids: Iterator[int] | None = None) -> list[Op]:
    ops: list[Op] = []
    for b_o, b_m in align_blocks(orig, mod):
        if isinstance(b_o, Table) or isinstance(b_m, Table):
            ops.append(table_op(b_o, b_m))
        else:
            ops.append(para_op(b_o, b_m))
    _detect_moves(ops, move_ids if move_ids is not None else count(1))
    return ops


# --- Change list -------------------------------------------------------------

SNIPPET_MAX = 120
_SNIPPET_CONTEXT = 30


def _clean(text: str) -> str:
    return text.replace("￼", "").replace("\t", " ").replace("\n", " ")


def _snippet(text: str, start: int = 0) -> str:
    """At most SNIPPET_MAX characters of ``text``, around ``start``."""
    if len(text) <= SNIPPET_MAX:
        return _clean(text)
    lo = min(max(0, start - _SNIPPET_CONTEXT), len(text) - (SNIPPET_MAX - 1))
    head = "…" if lo > 0 else ""
    room = SNIPPET_MAX - len(head)
    if lo + room >= len(text):
        return _clean(head + text[lo:])
    return _clean(head + text[lo:lo + room - 1] + "…")


def _first_change(segments: list[Segment]) -> tuple[int, int]:
    """Offsets of the first changed segment in the original and modified
    paragraph texts."""
    p_o = p_m = 0
    for s in segments:
        if s.kind != "equal":
            return p_o, p_m
        p_o += len(s.text)
        p_m += len(s.text)
    return 0, 0


def _is_blank(op: ParaOp) -> bool:
    return not any((p.text.strip() if p else "") for p in (op.orig, op.mod))


def _change_kind(op: ParaOp) -> str:
    if op.op in ("insert", "delete", "renumber"):
        return op.op
    if op.op in ("move_from", "move_to"):
        return "move"
    has_ins = any(s.kind == "insert" for s in op.segments)
    has_del = any(s.kind == "delete" for s in op.segments)
    if has_ins and has_del:
        return "replace"
    return "insert" if has_ins else "delete"


class _ChangeCollector:
    """Assigns Change entries, in document order, to the changed ops of one
    comparison.

    Location is the op's own clause number when its paragraph is numbered,
    else the nearest numbered paragraph above it (in the original document
    for ops present only there, otherwise preferring the modified one), else
    the story label. A move gets one Change, placed at its ``move_to``.
    """

    def __init__(self) -> None:
        self.changes: list[Change] = []

    def story(self, key: str, label: str, ops: list[Op]) -> None:
        self.key, self.label = key, label
        self.last: dict[str, str | None] = {"orig": None, "mod": None}
        self.move_change: dict[int, int] = {}
        waiting: list[ParaOp] = []
        for op in ops:
            if isinstance(op, TableOp):
                for row in op.rows:
                    self._row(row)
            elif op.op == "move_from":
                self._track(op)
                if op.move_id in self.move_change:
                    op.change_ids.append(self.move_change[op.move_id])
                else:
                    waiting.append(op)
            else:
                self._para(op)
        for op in waiting:
            op.change_ids.append(self.move_change[op.move_id])

    @staticmethod
    def _orig_here(op: ParaOp) -> Para | None:
        """The original paragraph when it sits at this op's position."""
        return None if op.op == "move_to" else op.orig

    def _track(self, op: ParaOp) -> None:
        orig = self._orig_here(op)
        if op.mod is not None and op.mod.number:
            self.last["mod"] = op.mod.number
        if orig is not None and orig.number:
            self.last["orig"] = orig.number

    def _location(self, op: ParaOp) -> str:
        orig = self._orig_here(op)
        number = ((op.mod.number if op.mod else None)
                  or (orig.number if orig else None))
        if not number:
            order = ("orig", "mod") if op.mod is None else ("mod", "orig")
            number = self.last[order[0]] or self.last[order[1]]
        return f"Cl. {number.rstrip('.')}" if number else self.label

    def _add(self, kind: str, op: ParaOp, old: str, new: str) -> int:
        change = Change(id=len(self.changes) + 1, kind=kind, story=self.key,
                        location=self._location(op), old_text=old,
                        new_text=new, uid=(op.mod or op.orig).uid)
        self.changes.append(change)
        return change.id

    def _para(self, op: ParaOp) -> list[int]:
        self._track(op)
        if op.op == "equal" or _is_blank(op):
            return []
        kind = _change_kind(op)
        if kind == "renumber":
            cid = self._add(kind, op, op.old_number or "", op.new_number or "")
        else:
            s_o, s_m = _first_change(op.segments)
            cid = self._add(kind, op,
                            _snippet(op.orig.text, s_o) if op.orig else "",
                            _snippet(op.mod.text, s_m) if op.mod else "")
            if op.op == "move_to":
                self.move_change[op.move_id] = cid
        op.change_ids.append(cid)
        return [cid]

    def _row(self, row: RowOp) -> None:
        paras = [p for cell in row.cells for p in cell]
        if row.op in ("equal", "modify"):
            for p in paras:
                row.change_ids += self._para(p)
            return
        for p in paras:
            self._track(p)
        if not paras or all(_is_blank(p) for p in paras):
            return
        text = " | ".join("\n".join(p.text for p in cell)
                          for cell in (row.orig or row.mod).cells)
        old, new = (text, "") if row.op == "delete" else ("", text)
        cid = self._add(row.op, paras[0], _snippet(old), _snippet(new))
        row.change_ids.append(cid)
        for p in paras:
            p.change_ids.append(cid)


# Story order of the change list: body, headers, footers, notes.
_STORY_RANK = {"body": 0, "header": 1, "footer": 2, "footnote": 3, "endnote": 4}


def compare(orig: Document, mod: Document) -> Comparison:
    """Compare every story; a story present on one side only is all ins/del."""
    keys = list(orig.stories) + [k for k in mod.stories if k not in orig.stories]
    keys.sort(key=lambda k: _STORY_RANK.get(k.split(":")[0], len(_STORY_RANK)))
    stories: dict[str, list[Op]] = {}
    collector = _ChangeCollector()
    move_ids = count(1)
    for key in keys:
        s_o, s_m = orig.stories.get(key), mod.stories.get(key)
        ops = story_ops(s_o.blocks if s_o else [], s_m.blocks if s_m else [],
                        move_ids)
        stories[key] = ops
        collector.story(key, (s_m or s_o).label, ops)
    return Comparison(orig, mod, stories, collector.changes)

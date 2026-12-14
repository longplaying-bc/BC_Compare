"""Compare two documents: story alignment, paragraph pairing, word diff."""
from __future__ import annotations

import re
from bisect import bisect_left, bisect_right
from collections import Counter
from collections.abc import Iterator
from difflib import SequenceMatcher
from itertools import count

from .model import (Block, Change, Comparison, Document, Op, Para, ParaOp,
                    Row, RowOp, Segment, Story, Table, TableOp)

_TOKEN_RE = re.compile(r"\w+|\s+|[^\w\s]")
_WORD_RE = re.compile(r"\w")

# Paragraphs inside a replace block are paired only at or above this ratio
# (SequenceMatcher ratio over their word/punctuation tokens).
PAIR_RATIO = 0.5
# Above this many candidate pairs the pairing DP only compares blocks near
# the diagonal, so a fully rewritten document still compares in seconds.
_FULL_DP_LIMIT = 10_000
_DP_BAND = 25


def anchor_uid(op: ParaOp) -> str:
    """Anchor of a paragraph op, unambiguous across both documents:
    "m:" + the modified paragraph's uid, else "o:" + the original's."""
    return "m:" + op.mod.uid if op.mod is not None else "o:" + op.orig.uid


def tokenize(text: str) -> list[str]:
    """Split text into words, whitespace runs and single punctuation marks."""
    return _TOKEN_RE.findall(text)


# --- Word diff ---------------------------------------------------------------

def _para_tokens(para: Para) -> tuple[list[str], list[int], set[int]]:
    """Tokens of a paragraph, their start offsets in ``para.text`` and the
    indexes of tokens that are special runs.

    Special runs (tab, break, footnote reference...) always form a token of
    their own, so a token never spans a special run boundary. An object's
    token is its content key, so two different images never match; its
    offset still counts the one character of its text.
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
                tokens.append(run.compare_text)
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


def _diff_tokens(orig: Para, mod: Para, tk_o, tk_m, i_lo: int, i_hi: int,
                 j_lo: int, j_hi: int) -> list[Segment]:
    """Word diff of the token ranges [i_lo, i_hi) of ``orig`` and
    [j_lo, j_hi) of ``mod`` (``tk_*``: ``_para_tokens`` results)."""
    t_o, s_o, sp_o = tk_o
    t_m, s_m, sp_m = tk_m
    bound_o, bound_m = s_o + [len(orig.text)], s_m + [len(mod.text)]
    segments: list[Segment] = []
    ops = _opcodes(t_o[i_lo:i_hi], t_m[j_lo:j_hi],
                   {i - i_lo for i in sp_o if i_lo <= i < i_hi},
                   {j - j_lo for j in sp_m if j_lo <= j < j_hi})
    for tag, i1, i2, j1, j2 in ops:
        i1, i2, j1, j2 = i1 + i_lo, i2 + i_lo, j1 + j_lo, j2 + j_lo
        if tag == "equal":
            segments += _slice(mod, bound_m[j1], bound_m[j2], "equal")
            continue
        if i2 > i1:
            segments += _slice(orig, bound_o[i1], bound_o[i2], "delete")
        if j2 > j1:
            segments += _slice(mod, bound_m[j1], bound_m[j2], "insert")
    return segments


def _token_at(starts: list[int], length: int, offset: int) -> int | None:
    """Index of the token starting at ``offset`` (len(starts) at the end)."""
    if offset == length:
        return len(starts)
    k = bisect_left(starts, offset)
    return k if k < len(starts) and starts[k] == offset else None


def typed_labels(orig: Para, mod: Para
                 ) -> tuple[re.Match, re.Match] | None:
    """The typed leading clause numbers of a pair when both have one and
    they differ ("14.1." / "15.1.")."""
    ma, mb = _typed_number(orig.text), _typed_number(mod.text)
    if ma and mb and ma.group(1) != mb.group(1):
        return ma, mb
    return None


def diff_para(orig: Para | None, mod: Para | None, *,
              typed_numbers: bool = False) -> list[Segment]:
    """Word-level diff of two paragraphs as slices of their source runs.

    With ``typed_numbers``, differing typed clause numbers are one deleted
    and one inserted label ("14.1." -> "15.1."), never a diff of their
    digits; the rest of the paragraph is diffed on its own.
    """
    if orig is None and mod is None:
        return []
    if orig is None:
        return _whole(mod, "insert")
    if mod is None:
        return _whole(orig, "delete")
    if orig.compare_text == mod.compare_text:
        return _whole(mod, "equal")

    tk_o, tk_m = _para_tokens(orig), _para_tokens(mod)
    n_o, n_m = len(tk_o[0]), len(tk_m[0])
    labels = typed_labels(orig, mod) if typed_numbers else None
    if labels is not None:
        ma, mb = labels
        cut = [_token_at(tk_o[1], len(orig.text), ma.start(1)),
               _token_at(tk_o[1], len(orig.text), ma.end(1)),
               _token_at(tk_m[1], len(mod.text), mb.start(1)),
               _token_at(tk_m[1], len(mod.text), mb.end(1))]
        if None not in cut:
            a1, a2, b1, b2 = cut
            # Merged part by part: text inserted or deleted right next to
            # a label must never fuse into it (see label_segments).
            return (_merge(_diff_tokens(orig, mod, tk_o, tk_m, 0, a1, 0, b1))
                    + _merge(_slice(orig, ma.start(1), ma.end(1), "delete"))
                    + _merge(_slice(mod, mb.start(1), mb.end(1), "insert"))
                    + _merge(_diff_tokens(orig, mod, tk_o, tk_m,
                                          a2, n_o, b2, n_m)))
    return _merge(_diff_tokens(orig, mod, tk_o, tk_m, 0, n_o, 0, n_m))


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
    return _CELL_JOIN.join(_PARA_JOIN.join(_norm(p.compare_text) for p in cell)
                           for cell in row.cells)


def _row_key(row: Row) -> str:
    return "R" + _row_body(row)


def _block_key(block: Block) -> str:
    """Alignment key; the numbering label is not part of Para.text."""
    if isinstance(block, Table):
        return "T" + "␞".join(_row_body(r) for r in block.rows)
    return "P" + _norm(block.compare_text)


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
# "a)", "(b)", "iv.", followed by whitespace; a digit label closed by "." or
# ")" may also be followed directly by a letter ("14.1.Os"), which neither
# decimals ("2.5kg") nor abbreviations ("e.g.") are.
_LEAD_NUM_RE = re.compile(
    r"\s*(\d+(?:\.\d+)*[.)](?=[^\W\d_])"
    r"|(?:\d+(?:\.\d+)*[.)]|\d+(?:\.\d+)+|[a-zA-Z][.)]|\([a-zA-Z0-9]+\)"
    r"|[ivxlcdmIVXLCDM]+[.)])(?=\s))")
# Amounts with a thousands separator ("1.500", "2.000.000") are not numbers.
_THOUSANDS_RE = re.compile(r"\d{1,3}(?:\.\d{3})+[.)]?")


def _typed_number(text: str) -> re.Match | None:
    """The leading typed clause number of a paragraph, if it has one.

    The number must be followed by text, and must not look like an amount.
    """
    m = _LEAD_NUM_RE.match(text)
    if (m is None or not text[m.end():].strip()
            or _THOUSANDS_RE.fullmatch(m.group(1))):
        return None
    return m


def _typed_renumber(a: str, b: str) -> tuple[str, str] | None:
    """(old, new) when two texts differ only in their leading number."""
    ma, mb = _typed_number(a), _typed_number(b)
    if (ma and mb and ma.group(1) != mb.group(1)
            and a[:ma.start(1)] == b[:mb.start(1)]
            and a[ma.end():] == b[mb.end():]):
        return ma.group(1), mb.group(1)
    return None


def para_op(orig: Para | None, mod: Para | None, *,
            typed_numbers: bool = True) -> ParaOp:
    """Op for an aligned paragraph pair.

    A pair with equal text but a different automatic number, or (when
    ``typed_numbers``; not in table cells, where leading numbers are mostly
    amounts) whose texts differ only in a typed leading number, is a
    ``renumber``.
    """
    segments = diff_para(orig, mod, typed_numbers=typed_numbers)
    if orig is None:
        return ParaOp("insert", orig, mod, segments)
    if mod is None:
        return ParaOp("delete", orig, mod, segments)
    if all(s.kind == "equal" for s in segments):
        if orig.number != mod.number:
            return ParaOp("renumber", orig, mod, segments,
                          old_number=orig.number, new_number=mod.number)
        return ParaOp("equal", orig, mod, segments)
    typed = _typed_renumber(orig.text, mod.text) if typed_numbers else None
    if typed is not None:
        return ParaOp("renumber", orig, mod, segments,
                      old_number=typed[0], new_number=typed[1])
    # A text edit in a renumbered clause keeps its number change too.
    labels = typed_labels(orig, mod) if typed_numbers else None
    if labels is not None:
        old, new = labels[0].group(1), labels[1].group(1)
    elif orig.number != mod.number:
        old, new = orig.number, mod.number
    else:
        old = new = None
    return ParaOp("modify", orig, mod, segments, old_number=old,
                  new_number=new)


def label_segments(op: ParaOp) -> set[int]:
    """Indexes of the segments of a ``modify`` op that only change its
    typed clause number (see ``diff_para``), so a renumbered clause with a
    text edit reports the two separately."""
    if op.op != "modify" or op.orig is None or op.mod is None:
        return set()
    labels = typed_labels(op.orig, op.mod)
    if labels is None or (op.old_number, op.new_number) != (
            labels[0].group(1), labels[1].group(1)):
        return set()
    lo_o, end_o = labels[0].span(1)
    lo_m, end_m = labels[1].span(1)
    out: set[int] = set()
    p_o = p_m = 0
    for k, s in enumerate(op.segments):
        # Exactly the label's extent (diff_para never merges across it).
        if s.kind == "delete" and lo_o <= p_o and p_o + len(s.text) <= end_o:
            out.add(k)
        elif (s.kind == "insert" and lo_m <= p_m
              and p_m + len(s.text) <= end_m):
            out.add(k)
        if s.kind != "insert":
            p_o += len(s.text)
        if s.kind != "delete":
            p_m += len(s.text)
    return out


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
    def cell_op(p_o: Para | None, p_m: Para | None) -> ParaOp:
        return para_op(p_o, p_m, typed_numbers=False)

    cells = [[cell_op(c_o[0], c_m[0])] if len(c_o) == len(c_m) == 1
             else [cell_op(p_o, p_m) for p_o, p_m in align_blocks(c_o, c_m)]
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
# Two lengths can only reach MOVE_RATIO if min/max >= this (exact bound).
_MOVE_LEN_SHARE = MOVE_RATIO / (2 - MOVE_RATIO)
# Exact similarity checks are capped at roughly this many seconds of work
# (estimated from the per-character costs below). Pairs reach the exact
# check only through true upper bounds of the similarity, best bound first,
# so the cap matters only for pathological inputs (e.g. two unrelated
# documents written in a tiny vocabulary); realistic leftovers (hundreds of
# paragraphs per side) are all checked well within it.
_MOVE_BUDGET_S = 2.0
_LCS_COST_S = 0.3e-6  # per character of the original paragraph
_RATIO_COST_S = 0.02e-6  # per character pair
# Characters with their own slot in the coarse histogram bound.
_COARSE_CHARS = 15


def _lcs_len(a: str, b: str) -> int:
    """Length of the longest common subsequence (bit-parallel, Hyyrö).

    SequenceMatcher's matches are a common subsequence, so 2*LCS/(|a|+|b|)
    is an upper bound of ``ratio()``.
    """
    masks: dict[str, int] = {}
    for k, ch in enumerate(b):
        masks[ch] = masks.get(ch, 0) | (1 << k)
    full = (1 << len(b)) - 1
    v = full
    for ch in a:
        u = v & masks.get(ch, 0)
        v = ((v + u) | (v - u)) & full
    return len(b) - v.bit_count()


def _move_candidates(ops: list[Op], kind: str, side: str
                     ) -> list[tuple[int, str]]:
    out = []
    for k, op in enumerate(ops):
        if isinstance(op, ParaOp) and op.op == kind:
            text = _norm(getattr(op, side).text)
            if len(text) >= MOVE_MIN_LEN:
                out.append((k, text))
    return out


def _move_scores(dels: list[tuple[int, str]], ins: list[tuple[int, str]]
                 ) -> list[tuple[float, int, int]]:
    """(-ratio, op index of delete, op index of insert) for every pair with
    character similarity (``SequenceMatcher.ratio``) >= MOVE_RATIO.

    A pair is discarded only by true upper bounds of the ratio, cheapest
    first: lengths, a coarse character histogram (top characters plus one
    bucket for the rest), the full character histogram (``quick_ratio``)
    and the longest common subsequence. Survivors are checked exactly, in
    order of their histogram bound, within _MOVE_BUDGET_S.
    """
    if not dels or not ins:
        return []
    dels = sorted(dels, key=lambda c: len(c[1]))
    del_lens = [len(t) for _, t in dels]
    freq = Counter(ch for _, t in dels + ins for ch in t)
    alphabet = {ch: k for k, (ch, _) in enumerate(freq.most_common())}

    def hist(text: str) -> tuple[list[int], list[int]]:
        full = [0] * len(alphabet)
        for ch, n in Counter(text).items():
            full[alphabet[ch]] = n
        coarse = full[:_COARSE_CHARS] + [sum(full[_COARSE_CHARS:])]
        return coarse, full

    h_o = [hist(t) for _, t in dels]
    ranked: list[tuple[float, int, int]] = []
    for b, (_, t_m) in enumerate(ins):
        c_m, f_m = hist(t_m)
        lo = bisect_left(del_lens, len(t_m) * _MOVE_LEN_SHARE)
        hi = bisect_right(del_lens, len(t_m) / _MOVE_LEN_SHARE)
        for a in range(lo, hi):
            total = del_lens[a] + len(t_m)
            need = MOVE_RATIO * total / 2  # matching characters required
            c_o, f_o = h_o[a]
            if sum(map(min, c_o, c_m)) < need:
                continue
            matches = sum(map(min, f_o, f_m))
            if matches >= need:
                ranked.append((-2 * matches / total, a, b))
    ranked.sort()

    scored: list[tuple[float, int, int]] = []
    sm = SequenceMatcher(None, autojunk=False)
    spent = 0.0
    for _, a, b in ranked:
        (i, t_o), (j, t_m) = dels[a], ins[b]
        spent += _LCS_COST_S * len(t_o)
        if spent > _MOVE_BUDGET_S:
            break
        total = len(t_o) + len(t_m)
        if 2 * _lcs_len(t_o, t_m) < MOVE_RATIO * total:
            continue
        spent += _RATIO_COST_S * len(t_o) * len(t_m)
        sm.set_seqs(t_o, t_m)
        r = sm.ratio()
        if r >= MOVE_RATIO:
            scored.append((-r, i, j))
    return scored


def _detect_moves(ops: list[Op], move_ids: Iterator[int]) -> None:
    """Turn leftover deleted/inserted paragraphs that match into moves.

    Candidates have normalized text of at least MOVE_MIN_LEN characters on
    both sides and a character similarity >= MOVE_RATIO; the best match is
    paired first. The ``move_from`` op keeps the original paragraph (all
    deleted); the ``move_to`` op carries the word diff from the original.
    """
    ins = _move_candidates(ops, "insert", "mod")
    dels = _move_candidates(ops, "delete", "orig")
    if not dels or not ins:
        return
    # Identical text is the best possible match: pair it without scoring.
    by_text: dict[str, list[int]] = {}
    for i, t_o in dels:
        by_text.setdefault(t_o, []).append(i)
    scored: list[tuple[float, int, int]] = []
    for j, t_m in ins:
        if by_text.get(t_m):
            scored.append((-1.0, by_text[t_m].pop(0), j))
    paired = {k for _, i, j in scored for k in (i, j)}
    scored += _move_scores([c for c in dels if c[0] not in paired],
                           [c for c in ins if c[0] not in paired])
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
        ops[j] = ParaOp("move_to", p_o, p_m,
                        diff_para(p_o, p_m, typed_numbers=True), move_id=mid)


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


def _shown(para: Para, start: int = 0) -> tuple[str, int]:
    """The paragraph's text with objects named ("[imagem]"), and where the
    character at ``start`` of its text lands in it."""
    out: list[str] = []
    pos = 0
    shown_start = None
    for run in para.runs:
        if shown_start is None and pos + len(run.text) > start:
            shown_start = sum(map(len, out)) + (
                start - pos if run.special is None else 0)
        out.append(run.label if run.special is not None and run.label
                   else run.text)
        pos += len(run.text)
    text = "".join(out)
    return text, len(text) if shown_start is None else shown_start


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


def _first_change(segments: list[Segment], skip: set[int] = frozenset()
                  ) -> tuple[int, int]:
    """Offsets of the first changed segment (not in ``skip``) in the
    original and modified paragraph texts."""
    p_o = p_m = 0
    for k, s in enumerate(segments):
        if s.kind != "equal" and k not in skip:
            return p_o, p_m
        if s.kind != "insert":
            p_o += len(s.text)
        if s.kind != "delete":
            p_m += len(s.text)
    return 0, 0


def _is_blank(op: ParaOp) -> bool:
    return not any((p.text.strip() if p else "") for p in (op.orig, op.mod))


def _change_kind(op: ParaOp) -> str | None:
    """Kind of the op's text change; None when only its number changed.
    Typed clause-number segments (``label_segments``) do not count."""
    if op.op in ("insert", "delete", "renumber"):
        return op.op
    if op.op in ("move_from", "move_to"):
        return "move"
    labels = label_segments(op)
    kinds = {s.kind for k, s in enumerate(op.segments) if k not in labels}
    if "insert" in kinds and "delete" in kinds:
        return "replace"
    if "insert" in kinds:
        return "insert"
    return "delete" if "delete" in kinds else None


class _ChangeCollector:
    """Assigns Change entries, in document order, to the changed ops of one
    comparison.

    Location is the op's own clause number when its paragraph is numbered
    (automatic number, else a typed leading number outside tables), else
    the nearest numbered paragraph above it (in the original document for
    ops present only there, otherwise preferring the modified one), else the
    story label. A move gets one Change, placed at its ``move_to``.
    """

    def __init__(self) -> None:
        self.changes: list[Change] = []

    def story(self, key: str, label: str, ops: list[Op]) -> None:
        self.key, self.label = key, label
        self.last: dict[str, str | None] = {"orig": None, "mod": None}
        self.move_change: dict[int, int] = {}
        self.in_cell = False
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

    def _number(self, para: Para | None) -> str | None:
        if para is None:
            return None
        if para.number or self.in_cell:
            return para.number
        typed = _typed_number(para.text)
        return typed.group(1) if typed else None

    def _track(self, op: ParaOp) -> None:
        n_mod, n_orig = self._number(op.mod), self._number(self._orig_here(op))
        if n_mod:
            self.last["mod"] = n_mod
        if n_orig:
            self.last["orig"] = n_orig

    def _location(self, op: ParaOp) -> str:
        number = self._number(op.mod) or self._number(self._orig_here(op))
        if not number:
            order = ("orig", "mod") if op.mod is None else ("mod", "orig")
            number = self.last[order[0]] or self.last[order[1]]
        return f"Cl. {number.rstrip('.')}" if number else self.label

    def _add(self, kind: str, op: ParaOp, old: str, new: str) -> int:
        change = Change(id=len(self.changes) + 1, kind=kind, story=self.key,
                        location=self._location(op), old_text=old,
                        new_text=new, uid=anchor_uid(op))
        self.changes.append(change)
        return change.id

    def _para(self, op: ParaOp) -> list[int]:
        self._track(op)
        if op.op == "equal" or _is_blank(op):
            return []
        kind = _change_kind(op)
        if kind == "renumber":
            cid = self._add(kind, op, op.old_number or "", op.new_number or "")
            op.change_ids.append(cid)
            return [cid]
        # A modified clause whose number also changed: a "renumber" change
        # (listed first, at the label) and the text change, same anchor.
        # change_ids holds the text change first (see render._body).
        renumber = None
        if op.op == "modify" and op.old_number != op.new_number:
            renumber = self._add("renumber", op, op.old_number or "",
                                 op.new_number or "")
        ids = []
        if kind is not None:
            s_o, s_m = _first_change(op.segments, label_segments(op))
            cid = self._add(kind, op,
                            _snippet(*_shown(op.orig, s_o)) if op.orig else "",
                            _snippet(*_shown(op.mod, s_m)) if op.mod else "")
            if op.op == "move_to":
                self.move_change[op.move_id] = cid
            ids.append(cid)
        if renumber is not None:
            ids.append(renumber)
        op.change_ids += ids
        return ids

    def _row(self, row: RowOp) -> None:
        self.in_cell = True
        try:
            self._row_changes(row)
        finally:
            self.in_cell = False

    def _row_changes(self, row: RowOp) -> None:
        paras = [p for cell in row.cells for p in cell]
        if row.op in ("equal", "modify"):
            for p in paras:
                row.change_ids += self._para(p)
            return
        for p in paras:
            self._track(p)
        if not paras or all(_is_blank(p) for p in paras):
            return
        text = " | ".join("\n".join(p.display_text for p in cell)
                          for cell in (row.orig or row.mod).cells)
        old, new = (text, "") if row.op == "delete" else ("", text)
        cid = self._add(row.op, paras[0], _snippet(old), _snippet(new))
        row.change_ids.append(cid)
        for p in paras:
            p.change_ids.append(cid)


# Story order of the change list: body, headers, footers, notes.
_STORY_RANK = {"body": 0, "header": 1, "footer": 2, "footnote": 3, "endnote": 4}
_NOTE_KINDS = ("footnote", "endnote")

_StoryPlan = tuple[str, str, Story | None, Story | None]  # key, label, o, m


def _story_kind(key: str) -> str:
    return key.split(":")[0]


def _note_key(story: Story) -> str:
    return "N" + "␞".join(_block_key(b)[1:] for b in story.blocks)


def _note_plan(orig: Document, mod: Document, kind: str) -> list[_StoryPlan]:
    """Pair the notes of one kind by content, in reference order.

    Notes are aligned like paragraphs (on normalized text). A paired or
    inserted note uses the modified document's key; a note found only in
    the original uses "{kind}:del:{original number}" and its own label.
    """
    s_o = [s for k, s in orig.stories.items() if _story_kind(k) == kind]
    s_m = [s for k, s in mod.stories.items() if _story_kind(k) == kind]
    plan: list[_StoryPlan] = []
    for n_o, n_m in _align(s_o, s_m, [_note_key(s) for s in s_o],
                           [_note_key(s) for s in s_m]):
        if n_m is not None:
            plan.append((n_m.key, n_m.label, n_o, n_m))
        else:
            number = n_o.key.split(":")[1]
            plan.append((f"{kind}:del:{number}", n_o.label, n_o, None))
    return plan


def _story_rank(key: str) -> int:
    return _STORY_RANK.get(_story_kind(key), len(_STORY_RANK))


def _story_plan(orig: Document, mod: Document) -> list[_StoryPlan]:
    """Stories to compare, in change-list order: body, headers, footers,
    footnotes, endnotes, then any other story. Notes pair by content (see
    ``_note_plan``); other stories pair by key."""
    keys = [k for k in list(orig.stories)
            + [k for k in mod.stories if k not in orig.stories]
            if _story_kind(k) not in _NOTE_KINDS]
    keys.sort(key=_story_rank)
    plan = [(k, (mod.stories.get(k) or orig.stories[k]).label,
             orig.stories.get(k), mod.stories.get(k)) for k in keys]
    notes_rank = _STORY_RANK["footnote"]
    before = [p for p in plan if _story_rank(p[0]) < notes_rank]
    after = [p for p in plan if _story_rank(p[0]) > notes_rank]
    notes = [p for kind in _NOTE_KINDS for p in _note_plan(orig, mod, kind)]
    return before + notes + after


def compare(orig: Document, mod: Document) -> Comparison:
    """Compare every story; a story present on one side only is all ins/del.

    Footnotes and endnotes pair by content (see ``_note_plan``).
    """
    stories: dict[str, list[Op]] = {}
    collector = _ChangeCollector()
    move_ids = count(1)
    for key, label, s_o, s_m in _story_plan(orig, mod):
        ops = story_ops(s_o.blocks if s_o else [], s_m.blocks if s_m else [],
                        move_ids)
        stories[key] = ops
        collector.story(key, label, ops)
    return Comparison(orig, mod, stories, collector.changes)

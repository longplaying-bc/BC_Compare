"""Resolve Word automatic numbering into rendered label text."""
from __future__ import annotations

import re

from lxml import etree

from .ooxml import qn

_PLACEHOLDER = re.compile(r"%([1-9])")


def _val(el: etree._Element | None, default: str | None = None) -> str | None:
    if el is None:
        return default
    return el.get(qn("w:val"), default)


def _roman(n: int) -> str:
    out = ""
    for value, sym in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
                       (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
                       (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        while n >= value:
            out += sym
            n -= value
    return out


def _letters(n: int) -> str:
    """1 -> a, 26 -> z, 27 -> aa (Word repeats the letter)."""
    n = max(n, 1)
    return chr(ord("a") + (n - 1) % 26) * ((n - 1) // 26 + 1)


# Number formats rendered here; a list using any other format (ordinalText,
# cardinalText, chicago...) is left to Word (see ``NumberingResolver``).
SUPPORTED_FORMATS = {"decimal", "decimalZero", "lowerLetter", "upperLetter",
                     "lowerRoman", "upperRoman", "bullet", "none"}


def _format(n: int, fmt: str) -> str:
    if fmt == "none":
        return ""
    if fmt == "decimalZero":
        return f"{n:02d}"
    if fmt == "lowerLetter":
        return _letters(n)
    if fmt == "upperLetter":
        return _letters(n).upper()
    if fmt == "lowerRoman":
        return _roman(n).lower()
    if fmt == "upperRoman":
        return _roman(n)
    return str(n)


class NumberingResolver:
    """Stateful: call ``label`` once per paragraph, in document order.

    A list this resolver cannot render faithfully (a level with an
    unsupported number format, or a w:num that redefines levels through
    w:lvlOverride/w:lvl) is unresolved as a whole: ``label`` returns None
    for every paragraph of it, so all of them keep Word's automatic
    numbering, while ``is_numbered`` still reports them as numbered.
    """

    def __init__(self, numbering: etree._Element | None,
                 styles: etree._Element | None):
        self._abstract: dict[str, etree._Element] = {}
        self._nums: dict[str, etree._Element] = {}
        self._styles: dict[str, etree._Element] = {}
        if numbering is not None:
            for a in numbering.findall(qn("w:abstractNum")):
                self._abstract[a.get(qn("w:abstractNumId"))] = a
            for n in numbering.findall(qn("w:num")):
                self._nums[n.get(qn("w:numId"))] = n
        if styles is not None:
            for s in styles.findall(qn("w:style")):
                self._styles[s.get(qn("w:styleId"))] = s
        # counter state: key -> {ilvl: current value}
        self._counters: dict[str, dict[int, int]] = {}
        self._unresolved: set[str] = set()  # abstractNumIds
        for aid, a in self._abstract.items():
            if any(_val(lvl.find(qn("w:numFmt")), "decimal")
                   not in SUPPORTED_FORMATS for lvl in a.findall(qn("w:lvl"))):
                self._unresolved.add(aid)
        for n in self._nums.values():
            if n.find(f"{qn('w:lvlOverride')}/{qn('w:lvl')}") is not None:
                self._unresolved.add(_val(n.find(qn("w:abstractNumId"))))

    # -- lookup -----------------------------------------------------------

    def _style_numpr(self, style_id: str | None):
        """Return (numId, ilvl, style_id) from the style chain; None parts if absent."""
        num_id = ilvl = None
        seen: set[str] = set()
        sid = style_id
        while sid and sid not in seen and sid in self._styles:
            seen.add(sid)
            style = self._styles[sid]
            numpr = style.find(f"{qn('w:pPr')}/{qn('w:numPr')}")
            if numpr is not None:
                if num_id is None:
                    num_id = _val(numpr.find(qn("w:numId")))
                if ilvl is None and numpr.find(qn("w:ilvl")) is not None:
                    ilvl = _val(numpr.find(qn("w:ilvl")))
                if num_id is not None and ilvl is not None:
                    break
            sid = _val(style.find(qn("w:basedOn")))
        return num_id, ilvl

    def _resolve(self, p: etree._Element):
        """Return (numId, ilvl) for paragraph p, or None if not numbered."""
        ppr = p.find(qn("w:pPr"))
        style_id = _val(ppr.find(qn("w:pStyle"))) if ppr is not None else None
        num_id = ilvl = None
        numpr = ppr.find(qn("w:numPr")) if ppr is not None else None
        if numpr is not None:
            num_id = _val(numpr.find(qn("w:numId")))
            ilvl = _val(numpr.find(qn("w:ilvl")))
        style_num, style_ilvl = self._style_numpr(style_id)
        from_style = num_id is None
        if num_id is None:
            num_id = style_num
        if ilvl is None:
            ilvl = style_ilvl
        if num_id is None or num_id == "0" or num_id not in self._nums:
            return None
        abstract = self._abstract_of(num_id)
        if abstract is None:
            return None
        if ilvl is None:
            ilvl = "0"
            if from_style and style_id:
                # a level linked to the style through w:pStyle
                for lvl in abstract.findall(qn("w:lvl")):
                    if _val(lvl.find(qn("w:pStyle"))) == style_id:
                        ilvl = lvl.get(qn("w:ilvl"))
                        break
        try:
            return num_id, int(ilvl)
        except ValueError:
            return None

    def _abstract_of(self, num_id: str) -> etree._Element | None:
        ref = _val(self._nums[num_id].find(qn("w:abstractNumId")))
        return self._abstract.get(ref)

    @staticmethod
    def _level(abstract: etree._Element, ilvl: int) -> etree._Element | None:
        for lvl in abstract.findall(qn("w:lvl")):
            if lvl.get(qn("w:ilvl")) == str(ilvl):
                return lvl
        return None

    def _start(self, num_id: str, abstract: etree._Element, ilvl: int) -> int:
        for ov in self._nums[num_id].findall(qn("w:lvlOverride")):
            if ov.get(qn("w:ilvl")) == str(ilvl):
                so = ov.find(qn("w:startOverride"))
                if so is not None:
                    return int(_val(so, "1"))
        lvl = self._level(abstract, ilvl)
        return int(_val(lvl.find(qn("w:start")) if lvl is not None else None, "1"))

    def _counter_key(self, num_id: str) -> str:
        num = self._nums[num_id]
        if num.find(f"{qn('w:lvlOverride')}/{qn('w:startOverride')}") is not None:
            return f"num:{num_id}"  # own counters
        return f"abs:{_val(num.find(qn('w:abstractNumId')))}"

    # -- public API ---------------------------------------------------------

    def is_numbered(self, p: etree._Element) -> bool:
        """Whether p belongs to a list (own w:numPr or its style's); never
        advances counters."""
        return self._resolve(p) is not None

    def level_ppr(self, p: etree._Element) -> etree._Element | None:
        """The w:pPr of the numbering level applying to p; never advances counters."""
        res = self._resolve(p)
        if res is None:
            return None
        num_id, ilvl = res
        lvl = self._level(self._abstract_of(num_id), ilvl)
        return lvl.find(qn("w:pPr")) if lvl is not None else None

    def label(self, p: etree._Element) -> str | None:
        res = self._resolve(p)
        if res is None:
            return None
        num_id, ilvl = res
        if _val(self._nums[num_id].find(qn("w:abstractNumId"))) \
                in self._unresolved:
            return None
        abstract = self._abstract_of(num_id)
        lvl = self._level(abstract, ilvl)
        if lvl is None or _val(lvl.find(qn("w:numFmt")), "decimal") == "bullet":
            return None
        counters = self._counters.setdefault(self._counter_key(num_id), {})
        if ilvl in counters:
            counters[ilvl] += 1
        else:
            counters[ilvl] = self._start(num_id, abstract, ilvl)
        for deeper in [k for k in counters if k > ilvl]:
            dlvl = self._level(abstract, deeper)
            restart = _val(dlvl.find(qn("w:lvlRestart")) if dlvl is not None else None)
            # lvlRestart=k: restart only after level k (1-based); 0: never
            if restart is None or (restart != "0" and ilvl <= int(restart) - 1):
                del counters[deeper]
        text = _val(lvl.find(qn("w:lvlText")), "") or ""
        legal = lvl.find(qn("w:isLgl")) is not None and \
            _val(lvl.find(qn("w:isLgl")), "1") not in ("0", "false", "off")

        def render(m: re.Match) -> str:
            k = int(m.group(1)) - 1
            klvl = self._level(abstract, k)
            if klvl is None:
                return ""
            value = counters.get(k, self._start(num_id, abstract, k))
            fmt = _val(klvl.find(qn("w:numFmt")), "decimal")
            if legal and fmt not in ("decimalZero", "none"):
                # Legal numbering: every level as Arabic numerals.
                fmt = "decimal"
            return _format(value, fmt)

        return _PLACEHOLDER.sub(render, text)

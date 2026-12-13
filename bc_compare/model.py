"""Dataclasses shared by every stage of the comparison pipeline."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from lxml import etree


@dataclass
class Run:
    """A stretch of text with one formatting, or a single non-text token.

    ``special`` is the source ``w:r`` for non-text tokens; such runs have
    ``text`` of "\\t" (tab), "\\n" (br/cr) or "\\ufffc" (footnote reference,
    drawing, field char, object, symbol...).
    """
    text: str
    rpr: etree._Element | None
    special: etree._Element | None = None


@dataclass
class Para:
    uid: str  # "{story}:{index}", e.g. "body:12" or "body:t0r1c2p0"
    runs: list[Run]
    element: etree._Element
    number: str | None = None
    style: str | None = None

    @property
    def text(self) -> str:
        return "".join(r.text for r in self.runs)


@dataclass
class Row:
    uid: str
    cells: list[list[Para]]
    element: etree._Element

    @property
    def text(self) -> str:
        return "␟".join(
            "\n".join(p.text for p in cell) for cell in self.cells)


@dataclass
class Table:
    uid: str
    rows: list[Row]
    element: etree._Element


Block = Para | Table


@dataclass
class Story:
    key: str  # "body", "header:default:0", "footnote:3"
    label: str  # pt-BR label: "Corpo", "Cabeçalho", "Nota de rodapé 3"
    part_name: str
    blocks: list[Block]
    element: etree._Element


@dataclass
class Document:
    path: Path
    parts: dict[str, bytes]  # every zip entry
    xml: dict[str, etree._Element]  # parsed XML parts by part name
    stories: dict[str, Story]

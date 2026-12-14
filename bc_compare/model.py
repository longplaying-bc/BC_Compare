"""Dataclasses shared by every stage of the comparison pipeline."""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal

from lxml import etree


@dataclass
class Run:
    """A stretch of text with one formatting, or a single non-text token.

    ``special`` is the source ``w:r`` for non-text tokens (for an equation,
    the m:oMath/m:oMathPara element itself); such runs have ``text`` of
    "\\t" (tab), "\\n" (br/cr) or "\\ufffc" (footnote reference, drawing,
    field char, object, symbol, equation...). An object token compares by
    ``key`` ("\\ufffc" + a digest of its content) when it has one, and is
    named by ``label`` ("[imagem]"...) in the change list.
    """
    text: str
    rpr: etree._Element | None
    special: etree._Element | None = None
    key: str | None = None
    label: str = ""

    @property
    def compare_text(self) -> str:
        return self.key if self.key is not None else self.text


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

    @property
    def compare_text(self) -> str:
        """The text with each object token replaced by its content key."""
        return "".join(r.compare_text for r in self.runs)

    @property
    def display_text(self) -> str:
        """The text with each object token replaced by its label."""
        return "".join(r.label if r.special is not None and r.label
                       else r.text for r in self.runs)


@dataclass
class Row:
    uid: str
    cells: list[list[Para]]
    element: etree._Element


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


# --- Comparison results -----------------------------------------------------

@dataclass
class Segment:
    """A slice of one source run: original run for delete, modified otherwise."""
    kind: Literal["equal", "insert", "delete"]
    text: str
    run: Run


@dataclass
class ParaOp:
    op: Literal["equal", "insert", "delete", "modify",
                "move_from", "move_to", "renumber"]
    orig: Para | None
    mod: Para | None
    segments: list[Segment]
    change_ids: list[int] = field(default_factory=list)
    move_id: int | None = None
    old_number: str | None = None
    new_number: str | None = None


@dataclass
class RowOp:
    op: Literal["equal", "insert", "delete", "modify"]
    orig: Row | None
    mod: Row | None
    cells: list[list[ParaOp]]
    change_ids: list[int] = field(default_factory=list)


@dataclass
class TableOp:
    orig: Table | None
    mod: Table | None
    rows: list[RowOp]


Op = ParaOp | TableOp


@dataclass
class Change:
    id: int
    kind: Literal["insert", "delete", "replace", "move", "renumber"]
    story: str
    location: str  # pt-BR, e.g. "Cl. 15.2", "Cabeçalho", "Nota de rodapé 1"
    old_text: str
    new_text: str
    uid: str  # anchor uid of the ParaOp (differ.anchor_uid): "m:..." / "o:..."


@dataclass
class Comparison:
    original: Document
    modified: Document
    stories: dict[str, list[Op]]
    changes: list[Change]


@dataclass
class Comment:
    """A user comment on one paragraph of the redline.

    ``uid`` is ``differ.anchor_uid`` of the paragraph's ``ParaOp``
    (``Change.uid``); ``start``/``end`` are character offsets into the paragraph's
    redline text (``redline_writer.redline_text``). ``text`` may hold several
    lines separated by "\\n".
    """
    id: int
    uid: str
    start: int
    end: int
    text: str

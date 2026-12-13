# BC Compare Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A Windows desktop program (single .exe) that compares two Word documents side by side, lists the changes, and exports a .docx redline with native Word tracked changes and comments.

**Architecture:** A pure-Python core (`docx_reader` → `differ` → `redline_writer`) that works on the raw OOXML with lxml and is fully testable from the command line. A `render` module turns the comparison into HTML; a pywebview shell (`app.py` + `ui/`) shows it. `.doc`/`.pdf` inputs are converted to `.docx` by the user's installed Word via PowerShell COM. GitHub Actions builds the .exe with PyInstaller.

**Tech Stack:** Python 3.12, lxml, pywebview, PyInstaller; stdlib `difflib`, `zipfile`, `subprocess`; pytest (dev only); LibreOffice (CI only, to check exported files open).

**Spec:** `docs/superpowers/specs/2026-12-13-bc-compare-design.md`
**Mockups:** https://claude.ai/artifact/XNgpJH7FxJWun5JRTd3uQf

## Global Constraints

- Runtime dependencies: only `lxml`, `pywebview` (and its own transitive deps), `PyInstaller` (build only). Anything else in the .exe needs user approval.
- No network access at runtime: no CDN, no web fonts, no telemetry, no update check. UI assets are local files.
- Document content never leaves the machine; temp files go to a `tempfile.mkdtemp()` dir that is deleted afterwards.
- Pinned dependency versions with hashes (`requirements.txt`, `requirements-dev.txt`), installed with `pip install --require-hashes`.
- All user-facing text in Portuguese (pt-BR).
- Change colors: insert `#1D4ED8` underline; delete `#B91C1C` strikethrough; move `#15803D` double underline / double strike.
- Default tracked-change author: `"BC Compare"` (user-editable). Date: current local time, ISO 8601 without microseconds.
- Move threshold: normalized text similarity ≥ 0.90 and length ≥ 20 characters.
- Auto numbering converted to text in the redline by default; option "Manter numeração automática do Word" turns that off.
- Target: a typical 50–100 page contract compares in a few seconds (test: 1,500 paragraphs < 5 s).
- Formatting-only changes are NOT detected (explicitly dropped by the user).

## Review Focus

1. **Input that already has tracked changes or comments** — read as "all changes accepted" (`w:ins` content kept, `w:del`/`w:moveFrom` content skipped); the redline never nests `w:ins` inside `w:ins`. Test in Task 1 (`test_reads_existing_tracked_changes_as_accepted`) and Task 6 (`test_modified_with_existing_revisions_is_flattened`).
2. **Text inside wrappers** (`w:hyperlink`, `w:sdt` content controls, `w:smartTag`, `w:fldSimple`) — must be read and compared, not silently dropped. Test in Task 1 (`test_reads_text_inside_wrappers`).
3. **Identical documents** — zero changes, export still valid and has no revision marks. Test in Task 4 (`test_identical_documents_have_no_changes`) and Task 9 (`test_cli_identical_docs`).
4. **Blank paragraphs added/removed between clauses** — must not misalign the surrounding clauses (each clause still pairs with its counterpart). Test in Task 4 (`test_blank_paragraphs_do_not_misalign`).
5. **Large contract** — 1,500 paragraphs with ~5% changed compares in < 5 s. Test in Task 5 (`test_performance_1500_paragraphs`).

---

## File Structure

```
bc_compare/
  __init__.py
  __main__.py        # CLI: python -m bc_compare ORIG MOD -o OUT [--author] [--keep-numbering]
  model.py           # dataclasses shared by everything (Run, Para, Row, Table, Story, Document, Segment, ParaOp, RowOp, Change, Comparison, Comment)
  ooxml.py           # namespaces, qn(), zip package load/save helpers
  numbering.py       # NumberingResolver
  docx_reader.py     # read_docx(path) -> Document
  differ.py          # compare(orig, mod) -> Comparison
  redline_writer.py  # write_redline(...)
  convert.py         # ensure_docx(path, workdir) -> Path  (.doc/.pdf via Word)
  render.py          # render_views(comparison) -> dict of HTML strings
  app.py             # pywebview window + Api
  ui/index.html, ui/app.css, ui/app.js
tests/
  docx_factory.py    # build small .docx files in tests
  test_reader.py, test_numbering.py, test_differ.py, test_writer.py,
  test_comments.py, test_cli.py, test_convert.py, test_render.py, test_api.py
.github/workflows/build.yml
requirements.txt, requirements-dev.txt, pyproject.toml, README.md
```

---

### Task 1: Project skeleton, test factory, model, basic reader

**Files:**
- Create: `pyproject.toml`, `requirements.txt`, `requirements-dev.txt`, `.gitignore`, `bc_compare/__init__.py`, `bc_compare/model.py`, `bc_compare/ooxml.py`, `bc_compare/docx_reader.py`, `tests/docx_factory.py`, `tests/test_reader.py`

**Interfaces:**
- Produces (`bc_compare/model.py`, all `@dataclass`):
  - `Run(text: str, rpr: etree._Element | None, special: etree._Element | None = None)` — `special` is the source `w:r` for non-text tokens; such runs have `text` = `"\t"` (tab), `"\n"` (br/cr) or `"￼"` (footnoteReference, drawing, fldChar, object, sym…).
  - `Para(uid: str, runs: list[Run], element: etree._Element, number: str | None = None, style: str | None = None)` with property `text -> str` (joined run texts). `uid` format: `"{story}:{index}"`, e.g. `"body:12"`, `"body:t0r1c2p0"` for table cells.
  - `Row(uid: str, cells: list[list[Para]], element: etree._Element)` with property `text -> str` (cell texts joined by `"␟"`).
  - `Table(uid: str, rows: list[Row], element: etree._Element)`
  - `Block = Para | Table`
  - `Story(key: str, label: str, part_name: str, blocks: list[Block], element: etree._Element)` — `key` e.g. `"body"`, `"header:default:0"`, `"footnote:3"`; `label` pt-BR e.g. `"Corpo"`, `"Cabeçalho"`, `"Rodapé"`, `"Nota de rodapé 3"`, `"Nota de fim 2"`.
  - `Document(path: Path, parts: dict[str, bytes], xml: dict[str, etree._Element], stories: dict[str, Story])` — `parts` = every zip entry, `xml` = parsed XML parts by part name (`"word/document.xml"`…).
- Produces (`bc_compare/ooxml.py`): `NS: dict[str,str]` (`w`, `r`, `rel`, `ct`), `qn(tag: str) -> str` (`"w:p"` → Clark notation), `load_package(path) -> dict[str, bytes]`, `save_package(parts: dict[str, bytes], path) -> None` (writes `[Content_Types].xml` first).
- Produces (`bc_compare/docx_reader.py`): `read_docx(path: str | Path) -> Document` (this task: body only; Task 3 adds the rest).
- Produces (`tests/docx_factory.py`): `make_docx(path, body: list, *, headers=None, footers=None, footnotes=None, numbering=None, styles=None) -> Path` where a body item is a `str` (plain paragraph), a `dict` (`{"runs": [("text", {"b": True})], "num": (numId, ilvl), "style": "Heading1"}`), or a raw XML string for a `w:p`/`w:tbl`. Produces a minimal valid package (content types, rels, document, styles, settings).

- [ ] **Step 1: Write failing tests** in `tests/test_reader.py`:
  - `test_reads_paragraph_text`: body `["Cláusula 1. Objeto", "Segundo parágrafo"]` → `[p.text for p in doc.stories["body"].blocks] == ["Cláusula 1. Objeto", "Segundo parágrafo"]`.
  - `test_runs_keep_formatting`: runs `[("bold", {"b": True}), (" normal", {})]` → `runs[0].rpr` contains `w:b`; `runs[1].rpr is None`.
  - `test_special_tokens`: paragraph XML with `w:tab`, `w:br`, and a `w:footnoteReference` → text `"a\tb\nc￼"`, and the footnote run has `special is not None`.
  - `test_reads_text_inside_wrappers`: text in `w:hyperlink`, `w:sdt/w:sdtContent`, `w:smartTag`, `w:fldSimple` all appear in `p.text`.
  - `test_reads_existing_tracked_changes_as_accepted`: `<w:ins><w:r><w:t>novo</w:t></w:r></w:ins><w:del><w:r><w:delText>velho</w:delText></w:r></w:del>` → text `"novo"`.
- [ ] **Step 2:** `pytest tests/test_reader.py -v` → FAIL (`ModuleNotFoundError: bc_compare`).
- [ ] **Step 3:** Write `requirements*.txt` (pin `lxml==6.2.1`, `pywebview==6.2.1`, `pyinstaller==6.22.3`; dev adds `pytest==9.2.0`) with hashes via `pip-compile --generate-hashes` (pip-tools run once locally; not a dependency). Implement `model.py`, `ooxml.py`, `tests/docx_factory.py`, and `read_docx` for `word/document.xml` body: walk paragraph children recursively through `w:hyperlink`, `w:sdt`, `w:sdtContent`, `w:smartTag`, `w:fldSimple`, `w:ins`, `w:moveTo`; skip `w:del`, `w:moveFrom`, `w:pPr`, `w:rPr` of the paragraph mark, `w:instrText`. Ignore `w:sectPr`.
- [ ] **Step 4:** `pytest tests/test_reader.py -v` → PASS.
- [ ] **Step 5:** Commit `"Add model, OOXML helpers, test factory and body reader"`.

---

### Task 2: Automatic numbering resolver

**Files:**
- Create: `bc_compare/numbering.py`, `tests/test_numbering.py`
- Modify: `bc_compare/docx_reader.py` (fill `Para.number`)

**Interfaces:**
- Consumes: `Document.xml["word/numbering.xml"]`, `["word/styles.xml"]` (either may be missing).
- Produces: `class NumberingResolver(numbering: etree._Element | None, styles: etree._Element | None)` with `label(p: etree._Element) -> str | None` — **stateful**, call once per paragraph in document order; returns the rendered `lvlText` (e.g. `"15."`, `"15.2"`, `"(a)"`) or `None` for unnumbered and bullet paragraphs. `read_docx` sets `Para.number` for body paragraphs (headers/footnotes: `None`).

- [ ] **Step 1: Write failing tests** in `tests/test_numbering.py` (build numbering XML with the factory):
  - `test_decimal_sequence`: three paragraphs numId 1 ilvl 0, `lvlText="%1."` → `["1.", "2.", "3."]`.
  - `test_multilevel`: levels `"%1."` and `"%1.%2."`: sequence (0,1,1,0,1) → `["1.", "1.1", "1.2", "2.", "2.1"]`.
  - `test_formats`: `lowerLetter` `"(%1)"` → `"(a)"`, `"(b)"`; `upperRoman` → `"I"`, `"II"`; `decimalZero` → `"01"`.
  - `test_start_and_override`: `w:start w:val="5"` → `"5."`; `lvlOverride/startOverride 10` on another numId sharing the abstractNum → `"10."`.
  - `test_style_based_numbering`: paragraph with only `pStyle="Clausula"` whose style has `numPr` → numbered.
  - `test_bullet_is_none`: `numFmt="bullet"` → `None`.
  - `test_numid_zero_disables`: `numId=0` → `None`.
  - `test_reader_sets_number`: `read_docx` on a numbered doc → `Para.number == "1."`.
- [ ] **Step 2:** `pytest tests/test_numbering.py -v` → FAIL.
- [ ] **Step 3:** Implement. Counters live per `abstractNumId` (numIds that share an abstractNum share counters unless they have `startOverride`); advancing level *n* resets deeper levels (honour `w:lvlRestart` if present); `%k` placeholders render level k−1's counter in **that level's** `numFmt`; paragraph `numPr` overrides style `numPr`; style inheritance through `w:basedOn`.
- [ ] **Step 4:** `pytest tests/test_numbering.py -v` → PASS.
- [ ] **Step 5:** Commit `"Resolve Word automatic numbering"`.

---

### Task 3: Reader — tables, headers, footers, footnotes, endnotes

**Files:**
- Modify: `bc_compare/docx_reader.py`
- Test: `tests/test_reader.py`

**Interfaces:**
- Produces: `read_docx` fills `Table`/`Row` blocks (cells hold `Para`s, nested tables flattened into the cell's paragraphs) and stories:
  - headers/footers keyed `"header:{type}:{section_index}"` / `"footer:{type}:{section_index}"` where `type` ∈ `default|first|even`, from each `w:sectPr`'s `headerReference`/`footerReference`;
  - footnotes keyed `"footnote:{n}"`, endnotes `"endnote:{n}"`, where `n` is the 1-based order of the reference in the body (not the XML id); separator/continuation notes (`w:type` set) are skipped.
  - `Story.part_name` is the zip part (`"word/header2.xml"`), `Story.element` the note's `w:footnote` element for notes or the part root otherwise.
- Produces: `story_note_id(story: Story) -> str | None` helper returning the original `w:id` for note stories (used by the writer).

- [ ] **Step 1: Write failing tests:**
  - `test_reads_table_cells`: 2×2 table → `blocks[0]` is `Table`, `rows[1].cells[0][0].text == "C"`, `uid == "body:t0r1c0p0"`.
  - `test_reads_header_and_footer`: default header "Confidencial", footer "Página" → stories `"header:default:0"` (label `"Cabeçalho"`) and `"footer:default:0"` (label `"Rodapé"`).
  - `test_reads_footnotes_in_reference_order`: two footnotes with XML ids 5 and 2 referenced in order 5, 2 → `stories["footnote:1"]` holds id 5's text, label `"Nota de rodapé 1"`.
- [ ] **Step 2:** Run → FAIL.
- [ ] **Step 3:** Implement (resolve parts through `word/_rels/document.xml.rels`).
- [ ] **Step 4:** `pytest tests/test_reader.py -v` → PASS.
- [ ] **Step 5:** Commit `"Read tables, headers, footers and notes"`.

---

### Task 4: Differ — word diff and paragraph alignment

**Files:**
- Create: `bc_compare/differ.py`, `tests/test_differ.py`
- Modify: `bc_compare/model.py` (add result types)

**Interfaces:**
- Produces in `model.py`:
  - `Segment(kind: Literal["equal","insert","delete"], text: str, run: Run)` — `run` is the source run the text slice came from (original run for delete, modified run for insert/equal), so the writer keeps formatting.
  - `ParaOp(op: Literal["equal","insert","delete","modify","move_from","move_to","renumber"], orig: Para | None, mod: Para | None, segments: list[Segment], change_ids: list[int], move_id: int | None = None, old_number: str | None = None, new_number: str | None = None)`
  - `RowOp(op: Literal["equal","insert","delete","modify"], orig: Row | None, mod: Row | None, cells: list[list[ParaOp]], change_ids: list[int])`
  - `TableOp(orig: Table | None, mod: Table | None, rows: list[RowOp])`
  - `Op = ParaOp | TableOp`
  - `Change(id: int, kind: Literal["insert","delete","replace","move","renumber"], story: str, location: str, old_text: str, new_text: str, uid: str)` — `location` pt-BR e.g. `"Cl. 15.2"` (paragraph number of the nearest numbered paragraph at or above, preferring the modified doc), `"Cabeçalho"`, `"Nota de rodapé 1"`; `uid` = the `ParaOp`'s anchor uid used by the UI (`mod.uid` if present else `orig.uid`).
  - `Comparison(original: Document, modified: Document, stories: dict[str, list[Op]], changes: list[Change])` — story keys are the union of both docs' keys; a story only in one doc is all insert/delete.
- Produces in `differ.py`: `tokenize(text: str) -> list[str]` (regex `\w+|\s+|[^\w\s]`, Unicode), `diff_para(orig: Para | None, mod: Para | None) -> list[Segment]`, `compare(orig: Document, mod: Document) -> Comparison`.

- [ ] **Step 1: Write failing tests** (use factory docs; helper `ops = cmp.stories["body"]`):
  - `test_identical_documents_have_no_changes`: `cmp.changes == []`, all ops `"equal"`.
  - `test_word_change_inside_paragraph`: "prazo de 30 (trinta) dias" → "prazo de 45 (quarenta e cinco) dias": one `modify` op; deleted segment texts joined == `"30 (trinta)"`, inserted == `"45 (quarenta e cinco)"`; one `Change(kind="replace")`.
  - `test_paragraph_inserted_and_deleted`: `[A,B,C]` → `[A,C,D]` → ops `equal, delete(B), equal, insert(D)`.
  - `test_blank_paragraphs_do_not_misalign`: `[A,B,C]` → `[A,"","",B,C]` → A↔A, B↔B, C↔C equal; two blank inserts; blank paragraphs produce **no** `Change` entries.
  - `test_segments_keep_source_formatting`: bold word changed → inserted segment's `run.rpr` has `w:b`.
- [ ] **Step 2:** Run → FAIL.
- [ ] **Step 3:** Implement. Alignment: `SequenceMatcher(None, keys_o, keys_m, autojunk=False)` over normalized paragraph keys (`" ".join(text.split()).casefold()`, number excluded); inside each `replace` opcode block pair paragraphs in order by maximizing summed similarity with a small DP (pair only if `ratio ≥ 0.5`) → `modify`; the rest insert/delete. Word diff: `SequenceMatcher` over `tokenize` output, then map token ranges back to run slices. Tables in this task: compare as a whole block of row texts (Task 5 refines).
- [ ] **Step 4:** `pytest tests/test_differ.py -v` → PASS.
- [ ] **Step 5:** Commit `"Paragraph alignment and word-level diff"`.

---

### Task 5: Differ — moves, renumbering, tables, stories, change list

**Files:**
- Modify: `bc_compare/differ.py`
- Test: `tests/test_differ.py`

**Interfaces:**
- Consumes: Task 4 types.
- Produces: final `compare()` behaviour used by writer and renderer.

- [ ] **Step 1: Write failing tests:**
  - `test_move_detected`: paragraph P (≥ 20 chars) moved from position 4 to 1 → one `move_from` and one `move_to` op with equal `move_id`; one `Change(kind="move")`; no insert/delete changes for P.
  - `test_move_with_small_edit`: moved P with one word changed (similarity ≥ 0.90) → `move_to` op has insert/delete segments for that word.
  - `test_short_paragraph_not_move`: moved "Sim." → insert + delete, not move.
  - `test_auto_renumber`: new numbered clause inserted before clause "14." → old 14 now "15.", text unchanged → op `renumber` with `old_number="14."`, `new_number="15."`, `Change(kind="renumber", old_text="14.", new_text="15.")`.
  - `test_typed_renumber`: manual text "14. Prazo" → "15. Prazo" → `renumber` (only leading number token changed).
  - `test_table_row_inserted`: 3-row table → row added in middle → `RowOp`s `equal, insert, equal`.
  - `test_table_cell_text_changed`: one cell word changed → row `modify`, cell `ParaOp` `modify`.
  - `test_table_reshaped`: column count changes → all rows delete then insert.
  - `test_header_and_footnote_changes`: header text changed and footnote 1 changed → changes with `location == "Cabeçalho"` and `"Nota de rodapé 1"`.
  - `test_change_location_uses_clause_number`: change inside clause numbered "15.2" → `location == "Cl. 15.2"`.
  - `test_changes_in_document_order`: change ids ascending by story order (body first, then headers, footers, notes) and position.
  - `test_performance_1500_paragraphs`: 1,500 numbered paragraphs, 75 edited/inserted/deleted → `compare` < 5 s.
- [ ] **Step 2:** Run → FAIL.
- [ ] **Step 3:** Implement. Moves: after alignment, pair leftover delete/insert paragraphs with similarity ≥ 0.90 and length ≥ 20 (best match first). Rows: align rows like paragraphs using `Row.text`; matched rows with equal cell count → per-cell paragraph alignment; different count → delete + insert. A table whose rows are all non-equal and whose column count differs is emitted as full delete + insert. Change `kind`: modify with both inserted and deleted text → `"replace"`, only inserts → `"insert"`, only deletes → `"delete"`; text snippets ≤ 120 chars.
- [ ] **Step 4:** `pytest tests/test_differ.py -v` → PASS.
- [ ] **Step 5:** Commit `"Detect moves, renumbering, table and note changes"`.

---

### Task 6: Redline writer — body insertions, deletions, modifications

**Files:**
- Create: `bc_compare/redline_writer.py`, `tests/test_writer.py`

**Interfaces:**
- Consumes: `Comparison`.
- Produces: `write_redline(cmp: Comparison, out_path: str | Path, *, author: str = "BC Compare", date: datetime | None = None, keep_auto_numbering: bool = False, comments: list[Comment] = ()) -> Path` (comments wired in Task 8). Starts from a copy of `cmp.modified.parts`; rewrites only changed XML parts.
- Test helper (in `tests/test_writer.py`): `read_back(path) -> etree root of word/document.xml` and `accepted_text(path)` / `rejected_text(path)` that simulate Accept All / Reject All on the XML (drop `w:del`/keep `w:ins` and vice versa) and return body paragraph texts.

- [ ] **Step 1: Write failing tests:**
  - `test_accept_all_equals_modified` and `test_reject_all_equals_original`: on a doc pair with word changes, inserted and deleted paragraphs → `accepted_text == modified texts`, `rejected_text == original texts`. (These two are the core invariant; reuse them in Tasks 7–8 for every new feature.)
  - `test_revision_attributes`: every `w:ins`/`w:del` has `w:author="BC Compare"`, `w:date`, and unique integer `w:id`.
  - `test_deleted_paragraph_mark`: a deleted paragraph has `w:pPr/w:rPr/w:del` and its text in `w:delText` (not `w:t`).
  - `test_inserted_paragraph_mark`: inserted paragraph has `w:pPr/w:rPr/w:ins`.
  - `test_formatting_preserved`: bold run in an unchanged and a modified paragraph keeps `w:b`.
  - `test_modified_with_existing_revisions_is_flattened`: modified doc already containing `w:ins`/`w:del` → output contains no nested `w:ins//w:ins`, and accept-all text equals the modified doc's accepted text.
  - `test_output_is_valid_zip_and_xml`: every XML part parses; `[Content_Types].xml` is the first zip entry.
- [ ] **Step 2:** Run → FAIL.
- [ ] **Step 3:** Implement. Before writing, flatten pre-existing revisions in the modified copy (unwrap `w:ins`/`w:moveTo`, remove `w:del`/`w:moveFrom` and `*PrChange`). For each body op: equal → keep element; insert → wrap runs in `w:ins` + mark paragraph mark; delete → deep-copy the original `w:p`, convert `w:t`→`w:delText`, wrap runs in `w:del`, mark paragraph mark, insert at the op's position; modify → rebuild the modified paragraph's run content from `segments` (split source runs, keep their `rPr`; special runs copied whole), wrapping delete/insert segments. Revision ids from one counter shared with comments.
- [ ] **Step 4:** `pytest tests/test_writer.py -v` → PASS.
- [ ] **Step 5:** Commit `"Write tracked-changes redline for body paragraphs"`.

---

### Task 7: Redline writer — moves, numbering-as-text, tables, headers/footers/notes

**Files:**
- Modify: `bc_compare/redline_writer.py`
- Test: `tests/test_writer.py`

- [ ] **Step 1: Write failing tests** (each also asserts the accept/reject invariant):
  - `test_move_markup`: move pair → `w:moveFromRangeStart`/`w:moveFromRangeEnd` and `w:moveToRangeStart`/`w:moveToRangeEnd` with the same `w:name="move{n}"`; runs inside `w:moveFrom`/`w:moveTo`.
  - `test_numbering_as_text_default`: renumbered clause → paragraph has no `w:numPr`, has explicit `w:ind` equal to the level's indent, and its first runs are `w:del` "14." and `w:ins` "15." followed by a tab; unchanged numbered paragraphs start with plain-text "1." + tab.
  - `test_keep_auto_numbering`: `keep_auto_numbering=True` → `w:numPr` kept, no number text runs.
  - `test_table_row_insert_delete`: inserted row has `w:trPr/w:ins`; deleted row (copied from original) has `w:trPr/w:del` and `w:delText`.
  - `test_header_change_written`: header word change → the header part of the output contains `w:del`/`w:ins`.
  - `test_footnote_change_written`: footnote text change marked inside `word/footnotes.xml`; a footnote removed in the modified doc is re-added with deleted content and its reference run in body is inside `w:del`.
- [ ] **Step 2:** Run → FAIL.
- [ ] **Step 3:** Implement. Number text: use the resolver's label for each numbered paragraph in both docs (`Para.number`), copy `w:ind` from the numbering level `w:pPr` (paragraph's own `w:ind` wins), remove `w:numPr`. Deleted footnote: new `w:footnote` with a fresh id not used in the modified doc.
- [ ] **Step 4:** `pytest tests/test_writer.py -v` → PASS.
- [ ] **Step 5:** Commit `"Redline moves, numbering, tables and notes"`.

---

### Task 8: Comments in the redline

**Files:**
- Modify: `bc_compare/model.py`, `bc_compare/redline_writer.py`
- Create: `tests/test_comments.py`

**Interfaces:**
- Produces: `Comment(id: int, uid: str, start: int, end: int, text: str)` — `uid` = redline paragraph anchor (the `ParaOp` anchor uid, `Change.uid` semantics); `start`/`end` = character offsets into that paragraph's **redline text** = concatenation of all its segment texts (deleted text included, numbering text excluded). A comment spans one paragraph only (my call, v1). `write_redline(..., comments=[...])` writes them with the same `author`.
- Produces: `redline_text(op: ParaOp) -> str` in `redline_writer.py` (the UI uses the same rule, see Task 11).

- [ ] **Step 1: Write failing tests:**
  - `test_comment_on_equal_text`: comment on "Objeto" in an unchanged paragraph → `word/comments.xml` exists with one `w:comment` (author, date, text); document has `w:commentRangeStart`, `w:commentRangeEnd` and a run with `w:commentReference` of the same id around exactly "Objeto".
  - `test_comment_spanning_insert_and_delete`: range covering deleted + inserted segments → markers placed correctly and accept/reject invariant still holds.
  - `test_comment_package_parts`: `[Content_Types].xml` has the comments override, `document.xml.rels` has the comments relationship (added once even if the modified doc already had comments; existing comments preserved, new ids don't collide).
  - `test_multiline_comment_text`: `"linha 1\nlinha 2"` → two `w:p` in the comment.
- [ ] **Step 2:** Run → FAIL.
- [ ] **Step 3:** Implement (split runs at offsets; `w:id` unique among comments).
- [ ] **Step 4:** `pytest tests/test_comments.py tests/test_writer.py -v` → PASS.
- [ ] **Step 5:** Commit `"Add Word comments to the redline"`.

---

### Task 9: CLI and LibreOffice round-trip check

**Files:**
- Create: `bc_compare/__main__.py`, `tests/test_cli.py`

**Interfaces:**
- Produces: `main(argv: list[str] | None = None) -> int`: `python -m bc_compare ORIGINAL MODIFICADO -o SAIDA.docx [--autor NOME] [--manter-numeracao]`; prints `"{n} alterações"` and the output path; exit 0; exit 2 with a pt-BR message on unreadable input.

- [ ] **Step 1: Write failing tests:**
  - `test_cli_writes_redline`: exit 0, output exists, stdout contains `"alterações"`.
  - `test_cli_identical_docs`: prints `"0 alterações"`; output has no `w:ins`/`w:del`.
  - `test_cli_bad_file`: text file renamed `.docx` → exit 2, message contains `"não foi possível ler"`.
  - `test_libreoffice_opens_redline` (`@pytest.mark.skipif(shutil.which("soffice") is None)`): `soffice --headless --convert-to pdf` on a redline with every feature (moves, table rows, header, footnote, numbering, comment) → exit 0 and PDF created.
- [ ] **Step 2:** Run → FAIL.
- [ ] **Step 3:** Implement.
- [ ] **Step 4:** `pytest -v` (whole suite) → PASS.
- [ ] **Step 5:** Commit `"Add command-line interface"`.

---

### Task 10: .doc / .pdf conversion through Word

**Files:**
- Create: `bc_compare/convert.py`, `tests/test_convert.py`

**Interfaces:**
- Produces: `class ConversionError(Exception)` (message pt-BR); `ensure_docx(path: Path, workdir: Path, *, runner=subprocess.run, timeout: int = 180) -> Path` — `.docx` returns `path` unchanged; `.doc`/`.pdf` → runs PowerShell (`powershell -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command <script>`) that opens the file in Word (`Visible=$false`, `DisplayAlerts=0`, `Documents.Open(path, ConfirmConversions=$false, ReadOnly=$true, AddToRecentFiles=$false)`), `SaveAs2(out, 16)`, closes, quits in `finally`; returns `workdir / (stem + ".docx")`. Paths passed to the script via environment variables (not string-interpolated) so names with quotes/accents are safe. Other extensions → `ConversionError("Formato não suportado…")`. Non-Windows or Word missing (COM class not registered) → `ConversionError("Para abrir arquivos .doc ou .pdf é preciso ter o Microsoft Word instalado. Salve o arquivo como .docx e tente de novo.")`.

- [ ] **Step 1: Write failing tests** (fake `runner`):
  - `test_docx_passthrough`, `test_unsupported_extension`.
  - `test_doc_invokes_powershell_with_env_paths`: captured call uses `powershell`, `env` contains input/output paths, path with `"Contrato 'v2' ção.doc"` not present in the command text.
  - `test_word_missing_message`: runner returns non-zero with "80040154" in stderr → `ConversionError` with the Word message.
  - `test_timeout_message`: runner raises `subprocess.TimeoutExpired` → `ConversionError` mentioning "demorou".
- [ ] **Step 2:** Run → FAIL. **Step 3:** Implement. **Step 4:** Run → PASS.
- [ ] **Step 5:** Commit `"Convert .doc and .pdf through the installed Word"`.

---

### Task 11: HTML rendering of the three views

**Files:**
- Create: `bc_compare/render.py`, `tests/test_render.py`

**Interfaces:**
- Produces: `render_views(cmp: Comparison, *, keep_auto_numbering: bool = False) -> dict[str, str]` with keys `"original"`, `"modified"`, `"redline"`; each is an HTML fragment of `<section class="story" data-story="…"><h3>label</h3>…` (body first, label hidden for body). Every paragraph is `<p data-uid="…">`; changed text is `<span class="ins|del|mov|movdel" data-change="{id}">`; numbers in `<span class="num">`. In the redline view each paragraph also gets `data-rtext-len` and text nodes are emitted in `redline_text(op)` order so the UI can turn a DOM selection into `(uid, start, end)`. All document text is HTML-escaped. Tables render as `<table>`.
- Produces: `changes_json(cmp) -> list[dict]` (`id, kind, location, old_text, new_text, uid`) and `summary(cmp) -> dict[str, int]` (keys `insert, delete, replace, move, renumber, total`).

- [ ] **Step 1: Write failing tests:**
  - `test_escapes_document_text`: paragraph `"<script>alert(1)</script> & co"` → appears escaped; no `<script` in output.
  - `test_change_spans_have_ids`: replace change → redline has `class="del"` and `class="ins"` spans with `data-change="1"`; original view has the del span, modified view the ins span.
  - `test_redline_text_order_matches_writer`: for a modify op, the text content of the redline `<p>` (excluding `.num`) == `redline_text(op)`.
  - `test_summary_counts`.
- [ ] **Step 2:** Run → FAIL. **Step 3:** Implement. **Step 4:** Run → PASS.
- [ ] **Step 5:** Commit `"Render comparison views as HTML"`.

---

### Task 12: Desktop app (pywebview + UI)

**Files:**
- Create: `bc_compare/app.py`, `bc_compare/ui/index.html`, `bc_compare/ui/app.css`, `bc_compare/ui/app.js`, `tests/test_api.py`

**Interfaces:**
- Produces `class Api` (exposed as `js_api`; every method returns JSON-safe dicts and never raises — errors come back as `{"ok": False, "erro": "<pt-BR message>"}`):
  - `escolher_arquivo() -> {"ok", "caminho"}` — open dialog filtered to `*.docx;*.doc;*.pdf`.
  - `comparar(original: str, modificado: str, manter_numeracao: bool) -> {"ok", "views": {...}, "alteracoes": [...], "resumo": {...}, "nomes": [orig_name, mod_name]}` — runs `ensure_docx` + `read_docx` + `compare` + `render_views`; keeps the `Comparison` on the instance; adds the pair to recents.
  - `exportar(autor: str, manter_numeracao: bool, comentarios: list[dict]) -> {"ok", "caminho"}` — save dialog defaulting to `"{mod_stem} - redline.docx"`; comment dicts `{uid,start,end,texto}`.
  - `recentes() -> list[{"original","modificado"}]` — last 8, stored in `%APPDATA%\BC Compare\recentes.json` (`~/.bc_compare` elsewhere); file names/paths only.
  - `main()` creates the window (title `"BC Compare"`, 1440×900, min 1024×640) loading `ui/index.html` from `sys._MEIPASS` when frozen.
- UI behaviour (follow the mockups; system fonts `"Segoe UI"` and `Cambria, Georgia, serif`; no external URLs):
  - Start screen: two drop zones (Original / Modificado) accepting drag-and-drop (use pywebview's full-path file drop: `file.pywebviewFullPath`) or click → `escolher_arquivo`; swap button; "Comparar" enabled when both set; recents list (click fills both); line "Os arquivos não saem do seu computador."
  - Compare screen: header with file names, tabs "Lado a lado" / "Redline", "Exportar redline (.docx)". Left panel: filter pills with counts (Todas, Inseridas, Removidas, Alteradas, Movidas, Numeração), search box filtering by text, list items (type label, location, snippet); click → scroll both panes (or redline) to `[data-change=id]` and highlight; ↑/↓ buttons and keys move between changes. Side-by-side panes scroll in sync (proportional to the nearest anchor paragraph). Legend at the bottom.
  - Redline tab: summary cards, author field (default "BC Compare"), checkbox "Manter numeração automática do Word" (re-render), select text → floating "Comentar" button → small form; comments listed in the side panel with edit/delete; comment highlight in the text. Selection across paragraphs shows "Selecione um trecho dentro de um único parágrafo."
  - Errors shown in a dismissable banner; a "Comparando…" overlay while waiting.

- [ ] **Step 1: Write failing tests** in `tests/test_api.py` (no window; monkeypatch dialogs):
  - `test_comparar_returns_views_and_changes`, `test_comparar_error_is_message_not_exception` (missing file → `ok False`, message in pt-BR), `test_exportar_with_comment_writes_comments_part`, `test_recentes_keeps_last_8_without_content` (temp APPDATA).
- [ ] **Step 2:** Run → FAIL. **Step 3:** Implement `app.py` and the UI.
- [ ] **Step 4:** `pytest -v` → PASS. Then run the UI in a headless browser check: serve `ui/index.html` with a stub `window.pywebview.api` returning a canned `comparar` result, and use Playwright to click a change, switch to Redline, add a comment and confirm the comment list shows it; screenshot for the user.
- [ ] **Step 5:** Commit `"Add desktop interface"`.

---

### Task 13: Windows build and README

**Files:**
- Create: `.github/workflows/build.yml`, `bc_compare.spec` (PyInstaller), `README.md`

- [ ] **Step 1:** Workflow: on push to any branch and on tags `v*`; job `test` (ubuntu-latest, Python 3.12, `apt-get install -y libreoffice-writer`, `pip install --require-hashes -r requirements-dev.txt`, `pytest -v`); job `build` (windows-latest, needs test): install `--require-hashes -r requirements.txt`, `pyinstaller bc_compare.spec` (`--onefile --windowed`, name `BC Compare`, includes `bc_compare/ui`), upload `dist/BC Compare.exe` as artifact; on tag also attach to a GitHub Release.
- [ ] **Step 2:** README in pt-BR: what it does, how to download the .exe from Actions/Releases, SmartScreen warning ("Mais informações → Executar assim mesmo"), .doc/.pdf need Word, privacy statement (nothing leaves the computer), dependency list, how to run from source and the CLI.
- [ ] **Step 3:** Push and check the workflow: both jobs green and the `.exe` artifact present (`gh api repos/{owner}/{repo}/actions/runs?branch=…`).
- [ ] **Step 4:** Commit `"Build Windows executable in CI"`.

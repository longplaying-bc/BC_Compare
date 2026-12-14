"""Random differential test: for random pairs of documents, Accept All on
the redline gives the modified document and Reject All the original one,
in both numbering modes.

The documents mix plain, numbered and formatted paragraphs, tables (rows
also inside content controls), images, and pending tracked changes of the
counterparty (inline insertions/deletions, deleted paragraph marks, whole
deleted numbered paragraphs and deleted rows), which are read as accepted.
The seeds are fixed, so a failure is reproducible: run
``python -m pytest tests/test_fuzz.py -k "<chunk>"`` and print the seed.
"""
from __future__ import annotations

import hashlib
import random

import pytest

from bc_compare.differ import compare
from bc_compare.docx_reader import read_docx
from bc_compare.ooxml import NS, load_package, qn
from bc_compare.redline_writer import write_redline
from tests.docx_factory import make_docx
from tests.test_objects import A_NS, REL_IMAGE, add_parts, drawing
from tests.test_writer import (ACCEPT, NUMBERING, REJECT, _body_paras,
                               _resolve, _row, _table, _txt, read_back)

WORDS = ("o contrato prazo preço cláusula partes serviço valor multa "
         "rescisão foro dias (trinta) 30 R$ 1.000,00 , . ; 14.1 a) "
         "objeto").split()
REV = 'w:author="Contraparte" w:date="2026-01-01T00:00:00Z"'
NUMPR = '<w:numPr><w:ilvl w:val="{}"/><w:numId w:val="1"/></w:numPr>'
IMAGES = [b"\x89PNG-fuzz-" + bytes([k]) * 40 for k in range(3)]
END = "Fim do documento."


# --- random documents ----------------------------------------------------------

def sent(rng: random.Random, n: int | None = None) -> str:
    n = n or rng.randint(1, 14)
    return " ".join(rng.choice(WORDS) for _ in range(n))


def _img(k: int) -> str:
    """Placeholder for image k; each side writes its own relationship id."""
    return f"{{IMG{k}}}"


def _sdt(inner: str) -> str:
    return ("<w:sdt><w:sdtPr/><w:sdtContent>" + inner
            + "</w:sdtContent></w:sdt>")


def _pending_row(rng) -> str:
    return (f'<w:tr><w:trPr><w:del w:id="9" {REV}/></w:trPr>'
            + "".join(f'<w:tc><w:p><w:del w:id="9" {REV}><w:r><w:delText>'
                      f"{sent(rng, 2)}</w:delText></w:r></w:del></w:p></w:tc>"
                      for _ in range(2)) + "</w:tr>")


def _table_item(rng) -> str:
    rows = []
    for _ in range(rng.randint(1, 3)):
        row = _row(sent(rng, 3), sent(rng, 3))
        k = rng.random()
        if k < 0.2:
            row = _sdt(row)
        elif k < 0.3:
            row = _pending_row(rng)
        rows.append(row)
    if all("<w:trPr><w:del" in r for r in rows):
        rows.append(_row(sent(rng, 2), sent(rng, 2)))
    return _table(*rows)


def _pending_inline(rng) -> str:
    return (f"<w:p>{_txt(sent(rng, 3) + ' ')}"
            f'<w:del w:id="9" {REV}><w:r><w:delText>{sent(rng, 2)} '
            f'</w:delText></w:r></w:del><w:ins w:id="9" {REV}>'
            f"{_txt(sent(rng, 2) + ' ')}</w:ins>{_txt(sent(rng, 3))}</w:p>")


def _pending_deleted_para(rng) -> str:
    ilvl = rng.randint(0, 1)
    numpr = NUMPR.format(ilvl) if rng.random() < 0.6 else ""
    return (f'<w:p><w:pPr>{numpr}<w:rPr><w:del w:id="9" {REV}/></w:rPr>'
            f'</w:pPr><w:del w:id="9" {REV}><w:r><w:delText>{sent(rng)}'
            "</w:delText></w:r></w:del></w:p>")


def _pending_mark(rng) -> str:
    """A paragraph whose mark is deleted: it joins the next paragraph."""
    return (f'<w:p><w:pPr><w:rPr><w:del w:id="9" {REV}/></w:rPr></w:pPr>'
            f"{_txt(sent(rng, 4) + ' ')}</w:p>")


def item(rng: random.Random, pending: bool):
    k = rng.random()
    if k < 0.15:
        return {"num": (1, rng.randint(0, 1)), "runs": [(sent(rng), None)]}
    if k < 0.25:
        return {"runs": [(sent(rng, 3), None), (sent(rng, 2), {"b": True}),
                         (sent(rng, 3), None)]}
    if k < 0.29:
        return ""
    if k < 0.37:
        return _table_item(rng)
    if k < 0.45:
        return (f"<w:p>{_txt(sent(rng, 3) + ' ')}{_img(rng.randrange(3))}"
                f"{_txt(' ' + sent(rng, 2))}</w:p>")
    if pending and k < 0.51:
        return _pending_inline(rng)
    if pending and k < 0.56:
        return _pending_deleted_para(rng)
    if pending and k < 0.60:
        return _pending_mark(rng)
    return sent(rng)


def mutate_text(rng, s: str) -> str:
    w = s.split(" ")
    for _ in range(rng.randint(1, 3)):
        op = rng.random()
        if op < .4 and w:
            w[rng.randrange(len(w))] = rng.choice(WORDS)
        elif op < .7:
            w.insert(rng.randint(0, len(w)), rng.choice(WORDS))
        elif w:
            del w[rng.randrange(len(w))]
    return " ".join(w)


def mutate(rng, body: list, pending: bool) -> list:
    body = list(body)
    for _ in range(rng.randint(1, 5)):
        op = rng.random()
        if op < .2 and body:
            del body[rng.randrange(len(body))]
        elif op < .4:
            body.insert(rng.randint(0, len(body)), item(rng, pending))
        elif op < .55 and len(body) > 1:
            x = body.pop(rng.randrange(len(body)))
            body.insert(rng.randint(0, len(body)), x)
        elif body:
            i = rng.randrange(len(body))
            x = body[i]
            if isinstance(x, dict):
                body[i] = {**x, "runs": [(mutate_text(rng, t), p)
                                         for t, p in x["runs"]]}
            elif isinstance(x, str) and not x.startswith("<"):
                body[i] = mutate_text(rng, x)
            elif "{IMG" in x and rng.random() < 0.5:
                k = rng.randrange(3)
                body[i] = x.replace(x[x.index("{IMG"):x.index("{IMG") + 6],
                                    _img(k))
            else:
                body[i] = x.replace("contrato", "acordo", 1).replace(
                    "prazo", "", 1)
    return body


def build(path, body: list, side: str):
    """Write a .docx; image k gets a side-specific id and media name."""
    rid = {k: f"rId{side}Img{k}" for k in range(3)}
    out = []
    for x in body:
        if isinstance(x, str):
            for k in range(3):
                x = x.replace(_img(k), drawing(rid[k], 10 + k))
        out.append(x)
    make_docx(path, out, numbering=NUMBERING)
    return add_parts(
        path, {f"word/media/{side}{k}.png": IMAGES[k] for k in range(3)},
        [(rid[k], REL_IMAGE, f"media/{side}{k}.png") for k in range(3)],
        defaults={"png": "image/png"})


# --- views ---------------------------------------------------------------------

def view(path, side=ACCEPT) -> list[str]:
    """Body paragraph texts after Accept/Reject All, images included as
    "[img:<hash of the bytes>]"."""
    parts = load_package(path)
    rels = {r.get("Id"): "word/" + r.get("Target") for r in
            read_back(path, "word/_rels/document.xml.rels")}
    out = []
    for p in _resolve(read_back(path), *side).find(qn("w:body")).iter(
            qn("w:p")):
        text = []
        for el in p.iter(qn("w:t"), qn("w:delText"), qn("w:tab"),
                         qn("w:br"), f"{{{A_NS}}}blip"):
            if el.tag in (qn("w:t"), qn("w:delText")):
                text.append(el.text or "")
            elif el.tag == qn("w:tab"):
                text.append("\t")
            elif el.tag == qn("w:br"):
                text.append("\n")
            else:
                data = parts[rels[el.get(f"{{{NS['r']}}}embed")]]
                text.append(f"[img:{hashlib.sha1(data).hexdigest()[:8]}]")
        out.append("".join(text))
    return out


def numbered_view(path) -> list[str]:
    """An input document as Word shows it with every revision accepted:
    automatic numbers as "label<tab>"."""
    labels = [p.number for p in
              _body_paras(read_docx(path).stories["body"].blocks)]
    texts = view(path)
    assert len(labels) == len(texts)
    return [f"{n}\t{t}" if n else t for n, t in zip(labels, texts)]


# --- the test ------------------------------------------------------------------

def check_seed(tmp_path, seed: int) -> None:
    rng = random.Random(seed)
    pending = seed % 2 == 1
    o_body = [item(rng, pending) for _ in range(rng.randint(1, 12))]
    m_body = mutate(rng, o_body, pending) + [END]
    o_body = o_body + [END]
    o = build(tmp_path / f"o{seed}.docx", o_body, "O")
    m = build(tmp_path / f"m{seed}.docx", m_body, "M")
    cmp_ = compare(read_docx(o), read_docx(m))
    for keep in (False, True):
        out = write_redline(cmp_, tmp_path / f"out{seed}{keep}.docx",
                            keep_auto_numbering=keep)
        if keep:
            expected_a, expected_r = view(m), view(o)
        else:
            expected_a, expected_r = numbered_view(m), numbered_view(o)
        context = f"seed {seed}, keep={keep}\no={o_body}\nm={m_body}"
        assert view(out, ACCEPT) == expected_a, context
        assert view(out, REJECT) == expected_r, context


CHUNK = 50


@pytest.mark.parametrize("first", range(0, 400, CHUNK))
def test_accept_and_reject_all_round_trip(tmp_path, first):
    for seed in range(first, first + CHUNK):
        check_seed(tmp_path, seed)

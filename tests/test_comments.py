"""Comments in the redline: native Word comments anchored by text offsets."""
from __future__ import annotations

import shutil
import subprocess
import zipfile
from datetime import datetime

import pytest
from lxml import etree

from bc_compare.differ import anchor_uid, compare
from bc_compare.docx_reader import read_docx
from bc_compare.model import Comment, TableOp
from bc_compare.ooxml import NS, qn
from bc_compare.redline_writer import redline_text, write_redline
from tests.docx_factory import make_docx
from tests.test_writer import (PAIRS, accepted_text, read_back, rejected_text,
                               numbered_text)

COMMENTS = "word/comments.xml"
A = "Objeto do contrato de prestação de serviços."
B = "O prazo de 30 dias corridos será contado da assinatura."
B2 = "O prazo de 45 dias úteis será contado da assinatura."
C = "Cláusula final sem alterações."


def _cmp(tmp_path, orig_body, mod_body, **kw):
    o = make_docx(tmp_path / "o.docx", orig_body, **kw)
    m = make_docx(tmp_path / "m.docx", mod_body, **kw)
    return o, m, compare(read_docx(o), read_docx(m))


def _all_ops(ops):
    for op in ops:
        if isinstance(op, TableOp):
            for row in op.rows:
                for cell in row.cells:
                    yield from _all_ops(cell)
        else:
            yield op


def _find(cmp, text):
    """The paragraph op whose redline text is ``text``."""
    for ops in cmp.stories.values():
        for op in _all_ops(ops):
            if redline_text(op) == text:
                return op
    raise AssertionError(text)


def _modify(cmp):
    return next(op for op in _all_ops(cmp.stories["body"])
                if op.op == "modify")


def _uid(op):
    return anchor_uid(op)


def _part(path, name):
    return etree.fromstring(zipfile.ZipFile(path).read(name))


def _w(tag):
    return qn(f"w:{tag}")


def _text_between(p, cid):
    """Text of the runs between a comment's range start and end."""
    out, on = [], False
    for el in p.iter():
        if el.tag == _w("commentRangeStart") and el.get(_w("id")) == cid:
            on = True
        elif el.tag == _w("commentRangeEnd") and el.get(_w("id")) == cid:
            on = False
        elif on and el.tag in (_w("t"), _w("delText")):
            out.append(el.text)
    return "".join(out)


def test_comment_on_equal_text(tmp_path):
    o, m, cmp = _cmp(tmp_path, [A, B], [A, B2])
    uid = _uid(_find(cmp, A))
    out = write_redline(cmp, tmp_path / "out.docx", author="Ana",
                        date=datetime(2026, 1, 2, 3, 4, 5),
                        comments=[Comment(7, uid, 0, 6, "Definir objeto")])
    comments = _part(out, COMMENTS).findall(_w("comment"))
    assert len(comments) == 1
    c = comments[0]
    assert c.get(_w("author")) == "Ana"
    assert c.get(_w("date")) == "2026-01-02T03:04:05"
    assert "".join(t.text for t in c.iter(_w("t"))) == "Definir objeto"
    cid = c.get(_w("id"))
    root = read_back(out)
    p = next(p for p in root.iter(_w("p")) if "Objeto" in "".join(
        t.text for t in p.iter(_w("t"))))
    assert len(p.findall(_w("commentRangeStart"))) == 1
    assert len(p.findall(_w("commentRangeEnd"))) == 1
    assert p.find(_w("commentRangeStart")).get(_w("id")) == cid
    assert _text_between(p, cid) == "Objeto"
    ref = p.find(f"{_w('r')}/{_w('commentReference')}")
    assert ref.get(_w("id")) == cid
    # The reference run follows the range end.
    assert p.find(_w("commentRangeEnd")).getnext() is ref.getparent()
    assert accepted_text(out) == numbered_text(m)
    assert rejected_text(out) == numbered_text(o)


def test_comment_spanning_insert_and_delete(tmp_path):
    o, m, cmp = _cmp(tmp_path, [A, B], [A, B2])
    op = _modify(cmp)
    text = redline_text(op)
    assert text == "O prazo de 3045 dias corridosúteis será contado da assinatura."
    start, end = text.index("30"), text.index("úteis") + len("úteis")
    out = write_redline(cmp, tmp_path / "out.docx", comments=[
        Comment(1, _uid(op), start, end, "Prazo mudou")])
    root = read_back(out)
    p = next(p for p in root.iter(_w("p")) if p.find(f".//{_w('del')}") is not None)
    cid = _part(out, COMMENTS).find(_w("comment")).get(_w("id"))
    assert _text_between(p, cid) == text[start:end]
    # Markers sit at paragraph level, never inside a revision.
    for tag in ("commentRangeStart", "commentRangeEnd"):
        for el in p.iter(_w(tag)):
            assert el.getparent() is p
    assert accepted_text(out) == numbered_text(m)
    assert rejected_text(out) == numbered_text(o)


def test_comment_package_parts(tmp_path):
    o, m, cmp = _cmp(tmp_path, [A, B], [A, B2])
    uid = _uid(_find(cmp, A))
    out = write_redline(cmp, tmp_path / "out.docx",
                        comments=[Comment(1, uid, 0, 6, "x")])
    types = _part(out, "[Content_Types].xml")
    overrides = [o for o in types if o.get("PartName") == "/word/comments.xml"]
    assert len(overrides) == 1
    assert overrides[0].get("ContentType") == (
        "application/vnd.openxmlformats-officedocument.wordprocessingml."
        "comments+xml")
    rels = _part(out, "word/_rels/document.xml.rels")
    found = [r for r in rels if r.get("Type").endswith("/comments")]
    assert len(found) == 1 and found[0].get("Target") == "comments.xml"


def _doc_with_comment(path, body, cid="3", text="Comentário antigo"):
    """A .docx whose first paragraph carries an existing comment."""
    make_docx(path, body)
    from bc_compare.ooxml import load_package, save_package
    parts = load_package(path)
    w = NS["w"]
    doc = parts["word/document.xml"].decode()
    first = body[0]
    marked = (f'<w:commentRangeStart w:id="{cid}"/><w:r><w:t xml:space="preserve">'
              f'{first}</w:t></w:r><w:commentRangeEnd w:id="{cid}"/>'
              f'<w:r><w:commentReference w:id="{cid}"/></w:r>')
    old = f'<w:r><w:t xml:space="preserve">{first}</w:t></w:r>'
    assert old in doc
    parts["word/document.xml"] = doc.replace(old, marked, 1).encode()
    parts["word/comments.xml"] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:comments xmlns:w="{w}"><w:comment w:id="{cid}" w:author="Outro" '
        f'w:date="2025-01-01T00:00:00"><w:p><w:r><w:t>{text}</w:t></w:r></w:p>'
        f'</w:comment></w:comments>').encode()
    ct = parts["[Content_Types].xml"].decode().replace(
        "</Types>", '<Override PartName="/word/comments.xml" ContentType="'
        'application/vnd.openxmlformats-officedocument.wordprocessingml.'
        'comments+xml"/></Types>')
    parts["[Content_Types].xml"] = ct.encode()
    rels = parts["word/_rels/document.xml.rels"].decode().replace(
        "</Relationships>", f'<Relationship Id="rIdCm" Type="{NS["r"]}/comments"'
        ' Target="comments.xml"/></Relationships>')
    parts["word/_rels/document.xml.rels"] = rels.encode()
    save_package(parts, path)
    return path


def test_existing_comments_preserved_and_ids_do_not_collide(tmp_path):
    o = make_docx(tmp_path / "o.docx", [A, B])
    m = _doc_with_comment(tmp_path / "m.docx", [A, B2], cid="3")
    cmp = compare(read_docx(o), read_docx(m))
    op = _modify(cmp)
    # Id 3 is taken by the existing comment: the new one must not reuse it.
    out = write_redline(cmp, tmp_path / "out.docx",
                        comments=[Comment(3, _uid(op), 0, 7, "Novo")])
    comments = _part(out, COMMENTS).findall(_w("comment"))
    ids = [c.get(_w("id")) for c in comments]
    assert len(ids) == 2 and len(set(ids)) == 2 and "3" in ids
    old = next(c for c in comments if c.get(_w("id")) == "3")
    assert old.get(_w("author")) == "Outro"
    rels = _part(out, "word/_rels/document.xml.rels")
    assert len([r for r in rels if r.get("Type").endswith("/comments")]) == 1
    types = _part(out, "[Content_Types].xml")
    assert len([x for x in types
                if x.get("PartName") == "/word/comments.xml"]) == 1
    _assert_no_dangling(out)


def test_multiline_comment_text(tmp_path):
    o, m, cmp = _cmp(tmp_path, [A], [A])
    out = write_redline(cmp, tmp_path / "out.docx", comments=[
        Comment(1, _uid(_find(cmp, A)), 0, 6, "linha 1\nlinha 2")])
    c = _part(out, COMMENTS).find(_w("comment"))
    paras = c.findall(_w("p"))
    assert len(paras) == 2
    assert ["".join(t.text for t in p.iter(_w("t"))) for p in paras] == [
        "linha 1", "linha 2"]


def test_comments_on_several_paragraphs_and_overlapping(tmp_path):
    o, m, cmp = _cmp(tmp_path, [A, B, C], [A, B2, C])
    opb = _modify(cmp)
    out = write_redline(cmp, tmp_path / "out.docx", comments=[
        Comment(1, _uid(_find(cmp, A)), 0, 6, "um"),
        Comment(2, _uid(_find(cmp, C)), 10, 15, "dois"),
        Comment(3, _uid(opb), 0, 5, "três"),
        Comment(4, _uid(opb), 2, 12, "quatro")])
    assert len(_part(out, COMMENTS).findall(_w("comment"))) == 4
    _assert_no_dangling(out)
    assert accepted_text(out) == numbered_text(m)
    assert rejected_text(out) == numbered_text(o)


def _assert_no_dangling(path):
    ids = {c.get(_w("id")) for c in _part(path, COMMENTS).findall(_w("comment"))}
    root = read_back(path)
    seen = set()
    for tag in ("commentReference", "commentRangeStart", "commentRangeEnd"):
        for el in root.iter(_w(tag)):
            assert el.get(_w("id")) in ids, tag
            seen.add(el.get(_w("id")))
    return seen


def test_no_dangling_references_when_original_comment_is_deleted(tmp_path):
    o = _doc_with_comment(tmp_path / "o.docx", [A, B], cid="5")
    m = make_docx(tmp_path / "m.docx", [B])
    cmp = compare(read_docx(o), read_docx(m))
    out = write_redline(cmp, tmp_path / "out.docx")
    root = read_back(out)
    for tag in ("commentReference", "commentRangeStart", "commentRangeEnd"):
        assert root.find(f".//{_w(tag)}") is None
    # And with a new comment of ours, only ours is referenced.
    op = _find(cmp, B)
    out = write_redline(cmp, tmp_path / "out2.docx",
                        comments=[Comment(5, _uid(op), 0, 5, "ok")])
    assert len(_assert_no_dangling(out)) == 1


_NO_TEXT = dict.fromkeys(map(ord, "\t\n\ufffc\u2011\u00ad"))


@pytest.mark.parametrize("case", sorted(PAIRS))
def test_comment_covers_exactly_the_redline_text(tmp_path, case):
    """A comment over the whole redline text of every body paragraph covers
    exactly that text (so offsets match what the writer emits) and changes
    neither the accepted nor the rejected text."""
    args = PAIRS[case]
    kw_o = args[2] if len(args) > 2 else {}
    kw_m = args[3] if len(args) > 3 else None
    o = make_docx(tmp_path / "o.docx", args[0], **kw_o)
    m = make_docx(tmp_path / "m.docx", args[1],
                  **(kw_o if kw_m is None else kw_m))
    cmp = compare(read_docx(o), read_docx(m))
    plain = write_redline(cmp, tmp_path / "plain.docx")
    comments, expected = [], {}
    for op in _all_ops(cmp.stories["body"]):
        text = redline_text(op)
        if text.strip() and not (op.mod is None and any(
                (q.mod is not None and q.mod.uid == op.orig.uid)
                for q in _all_ops(cmp.stories["body"]))):
            n = len(comments) + 1
            comments.append(Comment(n, _uid(op), 0, len(text), f"c{n}"))
            expected[str(n)] = text.translate(_NO_TEXT)
    if not comments:
        return
    out = write_redline(cmp, tmp_path / "out.docx", comments=comments)
    assert accepted_text(out) == accepted_text(plain)
    assert rejected_text(out) == rejected_text(plain)
    _assert_no_dangling(out)
    root = read_back(out)
    covered = {}
    for p in root.iter(_w("p")):
        for el in p.iter(_w("commentRangeStart")):
            covered[el.get(_w("id"))] = _text_between(p, el.get(_w("id")))
    assert covered == expected


@pytest.mark.parametrize("bad", [
    Comment(1, "body:999", 0, 3, "x"),
    Comment(1, "UID", -1, 3, "x"),
    Comment(1, "UID", 3, 3, "x"),
    Comment(1, "UID", 5, 2, "x"),
    Comment(1, "UID", 0, 10_000, "x"),
])
def test_comment_out_of_range_raises(tmp_path, bad):
    o, m, cmp = _cmp(tmp_path, [A], [A])
    if bad.uid == "UID":
        bad.uid = _uid(_find(cmp, A))
    with pytest.raises(ValueError, match="Comentário"):
        write_redline(cmp, tmp_path / "out.docx", comments=[bad])


def test_redline_text_rules(tmp_path):
    o, m, cmp = _cmp(tmp_path, [A, B], [A, B2])
    assert redline_text(_modify(cmp)) == (
        "O prazo de 3045 dias corridosúteis será contado da assinatura.")


def test_redline_text_move_to_excludes_deleted(tmp_path):
    D = "Quarta cláusula do contrato, com texto suficiente para ser movida."
    D2 = "Quinta cláusula do contrato, com texto suficiente para ser movida."
    o, m, cmp = _cmp(tmp_path, [A, B, C, D], [A, C, D2, B])
    moves = [op for op in _all_ops(cmp.stories["body"]) if op.op == "move_to"
             and any(x.kind == "delete" for x in op.segments)]
    assert len(moves) == 1
    # "Quarta" (deleted) is not shown at the destination, only "Quinta".
    expected = "Quinta cláusula do contrato, com texto suficiente para ser movida."
    assert redline_text(moves[0]) == expected
    out = write_redline(cmp, tmp_path / "out.docx", comments=[
        Comment(1, _uid(moves[0]), 0, len(expected), "movido")])
    root = read_back(out)
    p = next(p for p in root.iter(_w("p"))
             if p.find(f".//{_w('commentRangeStart')}") is not None)
    assert _text_between(p, _part(out, COMMENTS).find(
        _w("comment")).get(_w("id"))) == expected


def test_same_raw_uid_in_both_documents(tmp_path):
    """A deleted original paragraph and a different modified paragraph can
    share the raw uid "body:1"; each comment resolves to its own op."""
    o, m, cmp = _cmp(tmp_path, [A, B, C], [A, C, "Texto novo e diferente."])
    ops = list(_all_ops(cmp.stories["body"]))
    deleted = next(op for op in ops if op.op == "delete" and op.orig.uid
                   == "body:1")
    other = next(op for op in ops if op.mod is not None
                 and op.mod.uid == "body:1")
    assert _uid(deleted) == "o:body:1" and _uid(other) == "m:body:1"
    out = write_redline(cmp, tmp_path / "out.docx", comments=[
        Comment(1, "o:body:1", 0, 5, "no apagado"),
        Comment(2, "m:body:1", 0, 5, "no mantido")])
    root = read_back(out)
    got = {}
    for p in root.iter(_w("p")):
        for el in p.iter(_w("commentRangeStart")):
            got[el.get(_w("id"))] = _text_between(p, el.get(_w("id")))
    texts = {c.get(_w("id")): "".join(t.text for t in c.iter(_w("t")))
             for c in _part(out, COMMENTS).findall(_w("comment"))}
    by_text = {texts[k]: v for k, v in got.items()}
    assert by_text == {"no apagado": B[:5], "no mantido": C[:5]}
    assert accepted_text(out) == numbered_text(m)
    assert rejected_text(out) == numbered_text(o)


def test_comment_on_story_not_in_output_raises(tmp_path):
    o = make_docx(tmp_path / "o.docx", [A], headers=[["Cabeçalho original"]])
    m = make_docx(tmp_path / "m.docx", [A])
    cmp = compare(read_docx(o), read_docx(m))
    op = next(op for key, ops in cmp.stories.items() if key.startswith("header")
              for op in _all_ops(ops))
    with pytest.raises(ValueError, match="Não é possível comentar"):
        write_redline(cmp, tmp_path / "out.docx",
                      comments=[Comment(1, _uid(op), 0, 3, "x")])
    assert not (tmp_path / "out.docx").exists()


def test_comment_reference_style_defined(tmp_path):
    o, m, cmp = _cmp(tmp_path, [A], [A])
    out = write_redline(cmp, tmp_path / "out.docx", comments=[
        Comment(1, _uid(_find(cmp, A)), 0, 6, "x")])
    ids = [s.get(_w("styleId")) for s in _part(out, "word/styles.xml")]
    assert ids.count("CommentReference") == 1


@pytest.mark.skipif(shutil.which("soffice") is None,
                    reason="LibreOffice não instalado")
def test_libreoffice_opens_commented_redline(tmp_path):
    o, m, cmp = _cmp(tmp_path, [A, B], [A, B2])
    op = _find(cmp, redline_text(next(
        x for x in _all_ops(cmp.stories["body"]) if "45" in redline_text(x))))
    out = write_redline(cmp, tmp_path / "out.docx", comments=[
        Comment(1, _uid(_find(cmp, A)), 0, 6, "um"),
        Comment(2, _uid(op), 2, 20, "dois\ntrês")])
    r = subprocess.run(
        ["soffice", "--headless", "--convert-to", "pdf", "--outdir",
         str(tmp_path / "pdf"), str(out)],
        capture_output=True, timeout=180,
        env={"HOME": str(tmp_path), "PATH": "/usr/bin:/bin"})
    assert r.returncode == 0, r.stderr
    assert (tmp_path / "pdf" / "out.pdf").stat().st_size > 0


def test_comment_offsets_count_dropped_original_references(tmp_path):
    """A reference to an original comment inside deleted text is not
    written, yet the offsets after it still match redline_text."""
    o = _doc_with_comment(tmp_path / "o.docx", [A, B], cid="5")
    m = make_docx(tmp_path / "m.docx", ["Objeto do contrato de locação.", B])
    cmp = compare(read_docx(o), read_docx(m))
    op = _modify(cmp)
    text = redline_text(op)
    assert "￼" in text  # the deleted reference token
    out = write_redline(cmp, tmp_path / "out.docx", comments=[
        Comment(1, _uid(op), len(text) - 1, len(text), "fim")])
    assert len(_assert_no_dangling(out)) == 1
    assert "￼" not in "".join(
        t.text for t in read_back(out).iter(_w("t"), _w("delText")))
    assert accepted_text(out) == numbered_text(m)
    assert rejected_text(out)[1:] == numbered_text(o)[1:]

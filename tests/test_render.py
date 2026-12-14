import re

from lxml import html as lhtml

from bc_compare.differ import anchor_uid, compare
from bc_compare.docx_reader import read_docx
from bc_compare.model import TableOp
from bc_compare.redline_writer import redline_text
from bc_compare.render import changes_json, render_views, summary
from tests.docx_factory import make_docx
from tests.test_differ import A, B, C, D, E, NUMBERING, _num, _tbl


def _cmp(tmp_path, orig_body, mod_body, **kw):
    o = read_docx(make_docx(tmp_path / "o.docx", orig_body, **kw))
    m = read_docx(make_docx(tmp_path / "m.docx", mod_body, **kw))
    return compare(o, m)


def _frag(markup):
    return lhtml.fragment_fromstring(markup, create_parent="div")


def _plain(el):
    """Text of an element as the writer counts it (no number labels)."""
    out = [] if el.tag != "br" else ["\n"]
    if el.get("class") == "num":
        return ""
    if el.get("class") == "obj":
        out.append("￼")
    elif el.text:
        out.append(el.text)
    for child in el:
        out.append(_plain(child))
        if child.tail:
            out.append(child.tail)
    return "".join(out)


def _paras(markup):
    return _frag(markup).xpath("//p[@data-uid]")


def test_escapes_document_text(tmp_path):
    cmp = _cmp(tmp_path, ["<script>alert(1)</script> & co"],
               ["<script>alert(1)</script> & co!"])
    for view in render_views(cmp).values():
        assert "<script" not in view
        assert "&lt;script&gt;alert(1)&lt;/script&gt; &amp; co" in view


def test_change_spans_have_ids(tmp_path):
    cmp = _cmp(tmp_path, ["prazo de 30 dias"], ["prazo de 45 dias"])
    views = render_views(cmp)
    assert '<span class="del" data-change="1">30</span>' in views["redline"]
    assert '<span class="ins" data-change="1">45</span>' in views["redline"]
    assert 'class="del" data-change="1"' in views["original"]
    assert 'class="ins"' not in views["original"]
    assert 'class="ins" data-change="1"' in views["modified"]
    assert 'class="del"' not in views["modified"]


def _all_kinds(tmp_path):
    numbering = NUMBERING.format(start=13)
    moved = "As partes elegem o foro da comarca de São Paulo para dirimir dúvidas."
    orig = [_num("Objeto"), _num("Prazo"), A, B, C, moved, D, "x\ty￼z"]
    mod = [_num("Objeto"), _num("Garantias do contrato"), _num("Prazo"),
           moved.replace("dirimir", "resolver"), A,
           B.replace("mensais", "anuais"), D + " Extra.", "x\ty￼z"]
    return _cmp(tmp_path, orig, mod, numbering=numbering)


def test_redline_text_order_matches_writer(tmp_path):
    cmp = _all_kinds(tmp_path)
    kinds = {op.op for op in cmp.stories["body"]}
    assert {"modify", "insert", "delete", "move_from", "move_to",
            "renumber"} <= kinds
    redline = render_views(cmp)["redline"]
    paras = {p.get("data-uid"): p for p in _paras(redline)}
    assert len(paras) == len(cmp.stories["body"])
    for op in cmp.stories["body"]:
        p = paras[anchor_uid(op)]
        assert _plain(p) == redline_text(op), op.op
        assert p.get("data-rtext-len") == str(len(redline_text(op)))


def test_move_classes_and_anchors(tmp_path):
    cmp = _all_kinds(tmp_path)
    views = render_views(cmp)
    ops = {op.op: op for op in cmp.stories["body"]}
    assert 'class="movdel"' in views["original"]
    assert 'class="mov"' in views["modified"]
    assert 'class="mov"' in views["redline"] and "movdel" in views["redline"]
    # The deleted word of a move_to shows only in the moved-from paragraph.
    to_p = [p for p in _paras(views["redline"])
            if p.get("data-uid") == anchor_uid(ops["move_to"])][0]
    assert "dirimir" not in _plain(to_p) and "resolver" in _plain(to_p)
    # Anchors are shared across views.
    o = {p.get("data-uid") for p in _paras(views["original"])}
    m = {p.get("data-uid") for p in _paras(views["modified"])}
    assert anchor_uid(ops["modify"]) in o & m
    assert anchor_uid(ops["insert"]) in m - o
    assert anchor_uid(ops["delete"]) in o - m
    assert anchor_uid(ops["move_from"]) in o - m
    assert anchor_uid(ops["move_to"]) in m - o


def test_special_characters(tmp_path):
    cmp = _all_kinds(tmp_path)
    for view in render_views(cmp).values():
        assert "￼" not in view
        assert '<span class="tab">\t</span>' in view
        assert '<span class="obj">◻</span>' in view
    cmp = _cmp(tmp_path, ["a\nb"], ["a\nb"])
    assert "a<br>b" in render_views(cmp)["modified"]


def test_numbers(tmp_path):
    cmp = _all_kinds(tmp_path)
    views = render_views(cmp)
    ops = cmp.stories["body"]
    rn = [op for op in ops if op.op == "renumber"][0]
    uid = anchor_uid(rn)

    def num(view, **kw):
        p = [p for p in _paras(render_views(cmp, **kw)[view])
             if p.get("data-uid") == uid][0]
        return p.xpath("./span[@class='num']")[0]

    assert num("original").text_content() == rn.old_number
    assert num("modified").text_content() == rn.new_number
    n = num("redline")
    assert [(s.get("class"), s.text) for s in n] == [
        ("del", rn.old_number), ("ins", rn.new_number)]
    assert num("redline", keep_auto_numbering=True).text_content() == rn.new_number
    assert len(num("redline", keep_auto_numbering=True)) == 0  # no spans
    assert views["original"] != views["modified"]


def test_stories_sections(tmp_path):
    # An original-only header and a note only in the original.
    ref = '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
    o = read_docx(make_docx(tmp_path / "o.docx", [A, ref],
                            headers=[["Cabeçalho antigo"]],
                            footers=[["Rodapé"]],
                            footnotes={1: ["Nota que some"]}))
    m = read_docx(make_docx(tmp_path / "m.docx", [A, "ref"],
                            footers=[["Rodapé"]]))
    cmp = compare(o, m)
    views = render_views(cmp)
    assert list(cmp.stories)[0] == "body"
    assert any(":del:" in k for k in cmp.stories)
    assert "Cabeçalho antigo" in views["original"]
    assert "Cabeçalho antigo" in views["redline"]
    assert "Cabeçalho antigo" not in views["modified"]
    assert "Nota que some" in views["original"]
    assert "Nota que some" not in views["modified"]
    assert "Rodapé" in views["modified"]
    sections = _frag(views["redline"]).xpath("//section")
    assert sections[0].get("data-story") == "body"
    assert sections[0].xpath("./h3")[0].get("hidden") is not None
    assert len(sections) > 3
    for s in sections:
        kind = s.get("data-story").split(":")[0]
        assert (s.get("data-commentable") == "true") == (
            kind in ("body", "footnote", "endnote"))


def test_tables(tmp_path):
    t_o = _tbl(["Preço", "100"], ["Prazo", "30"])
    t_m = _tbl(["Preço", "100"], ["Multa", "10%"], ["Prazo", "31"])
    cmp = _cmp(tmp_path, [A, t_o], [A, t_m])
    assert any(isinstance(op, TableOp) for op in cmp.stories["body"])
    views = render_views(cmp)
    rows = lambda v: _frag(views[v]).xpath("//table[@class='doc']/tr")
    assert [r.get("data-op") for r in rows("modified")] == [
        "equal", "insert", "modify"]
    assert [r.get("data-op") for r in rows("original")] == ["equal", "modify"]
    assert [r.get("data-op") for r in rows("redline")] == [
        "equal", "insert", "modify"]
    assert "Multa" not in views["original"]
    assert "<td>" in views["redline"]


def test_summary_and_changes_json(tmp_path):
    cmp = _all_kinds(tmp_path)
    s = summary(cmp)
    assert s["total"] == len(cmp.changes)
    assert s["move"] == 1 and s["renumber"] == 1
    assert sum(v for k, v in s.items() if k != "total") == s["total"]
    assert set(s) == {"insert", "delete", "replace", "move", "renumber",
                      "total"}
    js = changes_json(cmp)
    assert [j["id"] for j in js] == [c.id for c in cmp.changes]
    assert set(js[0]) == {"id", "kind", "location", "old_text", "new_text",
                          "uid"}
    assert all(j["uid"] == c.uid for j, c in zip(js, cmp.changes))
    assert summary(_cmp(tmp_path, [A], [A])) == {
        "insert": 0, "delete": 0, "replace": 0, "move": 0, "renumber": 0,
        "total": 0}


def _labels(markup):
    return {s.get("data-story"): s.xpath("./h3")[0].text
            for s in _frag(markup).xpath("//section")}


def test_original_pane_shows_original_note_numbers(tmp_path):
    # A note inserted before the others renumbers them: the paired note is
    # "Nota de rodapé 2" in the modified document but 1 in the original.
    first = "Nota sobre o reajuste anual pelo IPCA acumulado."
    new = "Nota nova sobre a confidencialidade das informações."
    ref = lambda text, nid: (f'<w:p><w:r><w:t>{text}</w:t></w:r><w:r>'
                             f'<w:footnoteReference w:id="{nid}"/></w:r></w:p>')
    o = read_docx(make_docx(tmp_path / "o.docx", [A, ref(B, 1)],
                            footnotes={1: [first]}))
    m = read_docx(make_docx(tmp_path / "m.docx", [ref(A, 1), ref(B, 2)],
                            footnotes={1: [new], 2: [first]}))
    views = render_views(compare(o, m))
    assert _labels(views["original"]) == {
        "body": "Corpo", "footnote:2": "Nota de rodapé 1"}
    assert _labels(views["modified"])["footnote:2"] == "Nota de rodapé 2"
    assert _labels(views["redline"])["footnote:2"] == "Nota de rodapé 2"
    assert _labels(views["redline"])["footnote:1"] == "Nota de rodapé 1"


def test_commentable_is_an_allow_list(tmp_path):
    cmp = _cmp(tmp_path, [A], [A + " Mais."])
    cmp.stories["comments:1"] = cmp.stories["body"]  # an unknown story kind
    for view in render_views(cmp).values():
        sections = {s.get("data-story"): s.get("data-commentable")
                    for s in _frag(view).xpath("//section")}
        assert sections == {"body": "true", "comments:1": None}

from bc_compare.differ import compare, diff_para, tokenize
from bc_compare.docx_reader import read_docx
from bc_compare.model import Para, ParaOp, Run, TableOp
from bc_compare.ooxml import qn
from tests.docx_factory import make_docx

A = "Cláusula primeira: objeto do contrato de prestação de serviços."
B = "Cláusula segunda: o preço será pago em parcelas mensais."
C = "Cláusula terceira: o contrato vigorará por doze meses."
D = "Cláusula quarta: foro da comarca de São Paulo."


def _cmp(tmp_path, orig_body, mod_body, **kw):
    o = read_docx(make_docx(tmp_path / "o.docx", orig_body, **kw))
    m = read_docx(make_docx(tmp_path / "m.docx", mod_body, **kw))
    return compare(o, m)


def _seg_text(op, kind):
    return "".join(s.text for s in op.segments if s.kind == kind)


def test_tokenize():
    assert tokenize("prazo de 30 (trinta) dias") == [
        "prazo", " ", "de", " ", "30", " ", "(", "trinta", ")", " ", "dias"]
    assert tokenize("ação, já") == ["ação", ",", " ", "já"]


def test_identical_documents_have_no_changes(tmp_path):
    body = [A, "", B, {"runs": [("negrito", {"b": True}), (" normal", {})]}, C]
    cmp = _cmp(tmp_path, body, body)
    assert cmp.changes == []
    ops = cmp.stories["body"]
    assert len(ops) == 5
    assert all(op.op == "equal" for op in ops)
    assert all(s.kind == "equal" for op in ops for s in op.segments)


def test_word_change_inside_paragraph(tmp_path):
    cmp = _cmp(tmp_path, ["prazo de 30 (trinta) dias"],
               ["prazo de 45 (quarenta e cinco) dias"])
    ops = cmp.stories["body"]
    assert [op.op for op in ops] == ["modify"]
    assert _seg_text(ops[0], "delete") == "30 (trinta)"
    assert _seg_text(ops[0], "insert") == "45 (quarenta e cinco)"
    assert _seg_text(ops[0], "equal") == "prazo de  dias"
    assert len(cmp.changes) == 1
    ch = cmp.changes[0]
    assert ch.kind == "replace"
    assert ch.uid == ops[0].mod.uid
    assert ops[0].change_ids == [ch.id]


def test_paragraph_inserted_and_deleted(tmp_path):
    cmp = _cmp(tmp_path, [A, B, C], [A, C, D])
    ops = cmp.stories["body"]
    assert [op.op for op in ops] == ["equal", "delete", "equal", "insert"]
    assert ops[1].orig.text == B and ops[1].mod is None
    assert ops[3].mod.text == D and ops[3].orig is None
    assert _seg_text(ops[1], "delete") == B
    assert _seg_text(ops[3], "insert") == D
    assert sorted(c.kind for c in cmp.changes) == ["delete", "insert"]


def test_blank_paragraphs_do_not_misalign(tmp_path):
    cmp = _cmp(tmp_path, [A, B, C], [A, "", "", B, C])
    ops = cmp.stories["body"]
    pairs = [(op.op, op.orig.text if op.orig else None,
              op.mod.text if op.mod else None) for op in ops]
    assert pairs == [("equal", A, A), ("insert", None, ""), ("insert", None, ""),
                     ("equal", B, B), ("equal", C, C)]
    assert cmp.changes == []


def test_modified_paragraphs_pair_inside_replace_block(tmp_path):
    b2 = B.replace("mensais", "trimestrais")
    cmp = _cmp(tmp_path, [A, B, C], [A, D, b2, C])
    ops = cmp.stories["body"]
    assert [op.op for op in ops] == ["equal", "insert", "modify", "equal"]
    assert ops[2].orig.text == B and ops[2].mod.text == b2


def test_segments_keep_source_formatting(tmp_path):
    orig = [{"runs": [("O prazo é ", {}), ("curto", {"b": True}), (" mesmo.", {})]}]
    mod = [{"runs": [("O prazo é ", {}), ("longo", {"b": True}), (" mesmo.", {})]}]
    cmp = _cmp(tmp_path, orig, mod)
    op = cmp.stories["body"][0]
    ins = [s for s in op.segments if s.kind == "insert"]
    dels = [s for s in op.segments if s.kind == "delete"]
    assert [s.text for s in ins] == ["longo"]
    assert ins[0].run.rpr.find(qn("w:b")) is not None
    assert ins[0].run is op.mod.runs[1]
    assert dels[0].run is op.orig.runs[1]
    assert all(s.run in op.mod.runs for s in op.segments if s.kind == "equal")


def _para(uid, runs):
    return Para(uid=uid, runs=runs, element=None)


def test_word_spanning_runs_is_sliced_per_run():
    o = _para("o:0", [Run("a pra", None), Run("", None), Run("zo b", None)])
    m = _para("m:0", [Run("a prazo c", None)])
    segs = diff_para(o, m)
    assert [(s.kind, s.text) for s in segs] == [
        ("equal", "a prazo "), ("delete", "b"), ("insert", "c")]
    assert all(s.text for s in segs)


def test_special_runs_are_never_split():
    tab = object()
    o = _para("o:0", [Run("a", None), Run("\t", None, special=tab), Run(" b", None)])
    m = _para("m:0", [Run("a", None), Run(" b", None)])
    segs = diff_para(o, m)
    assert [(s.kind, s.text) for s in segs] == [
        ("equal", "a"), ("delete", "\t"), ("equal", " b")]
    assert segs[1].run is o.runs[1]


def test_story_only_in_one_document(tmp_path):
    o = read_docx(make_docx(tmp_path / "o.docx", [A]))
    m = read_docx(make_docx(tmp_path / "m.docx", [A], headers=[["Topo novo"]]))
    cmp = compare(o, m)
    hdr = cmp.stories["header:default:0"]
    assert [op.op for op in hdr] == ["insert"]
    assert [(c.kind, c.location) for c in cmp.changes] == [("insert", "Cabeçalho")]


def test_location_uses_nearest_number(tmp_path):
    numbering = ('<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">'
                 '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>'
                 '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>')
    clause = {"runs": [("Prazo", None)], "num": (1, 0)}
    cmp = _cmp(tmp_path, ["Intro", clause, B], ["Intro", clause, B + " Novo."],
               numbering=numbering)
    assert [c.location for c in cmp.changes] == ["Cl. 1"]


def test_tables_equal_and_changed(tmp_path):
    def tbl(*rows):
        return ("<w:tbl>" + "".join(
            "<w:tr>" + "".join(f"<w:tc><w:p><w:r><w:t>{c}</w:t></w:r></w:p></w:tc>"
                               for c in row) + "</w:tr>" for row in rows)
            + "</w:tbl>")
    same = tbl(["a", "b"], ["c", "d"])
    cmp = _cmp(tmp_path, [A, same], [A, same])
    assert cmp.changes == []
    top = cmp.stories["body"][1]
    assert isinstance(top, TableOp)
    assert [r.op for r in top.rows] == ["equal", "equal"]
    assert all(isinstance(p, ParaOp) and p.op == "equal"
               for r in top.rows for cell in r.cells for p in cell)

    cmp = _cmp(tmp_path, [A, same], [A, tbl(["a", "b"], ["c", "e"])])
    top = cmp.stories["body"][1]
    assert isinstance(top, TableOp)
    assert top.orig is not None and top.mod is not None
    assert [r.op for r in top.rows] == ["delete", "delete", "insert", "insert"]
    assert cmp.changes
    assert all(c.story == "body" for c in cmp.changes)


def test_modify_with_only_inserted_words_is_insert_change(tmp_path):
    cmp = _cmp(tmp_path, ["Pagar em 10 dias."], ["Pagar em 10 dias úteis."])
    op = cmp.stories["body"][0]
    assert op.op == "modify"
    assert [(s.kind, s.text) for s in op.segments] == [
        ("equal", "Pagar em 10 dias"), ("insert", " úteis"), ("equal", ".")]
    assert [c.kind for c in cmp.changes] == ["insert"]


def test_kept_special_run_between_edits_stays_equal():
    ref_o, ref_m = object(), object()
    o = _para("o:0", [Run("pagar 30", None), Run("￼", None, special=ref_o),
                      Run(" dias", None)])
    m = _para("m:0", [Run("pagar 45", None), Run("￼", None, special=ref_m),
                      Run(" meses", None)])
    segs = diff_para(o, m)
    refs = [s for s in segs if s.text == "￼"]
    assert len(refs) == 1
    assert refs[0].kind == "equal" and refs[0].run is m.runs[1]
    assert [(s.kind, s.text) for s in segs] == [
        ("equal", "pagar "), ("delete", "30"), ("insert", "45"),
        ("equal", "￼"), ("equal", " "), ("delete", "dias"),
        ("insert", "meses")]

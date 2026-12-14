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
    assert ch.uid == "m:" + ops[0].mod.uid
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
    assert [r.op for r in top.rows] == ["equal", "modify"]
    assert [p.op for c in top.rows[1].cells for p in c] == ["equal", "modify"]
    assert [c.kind for c in cmp.changes] == ["replace"]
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


# --- Task 5: moves, renumbering, tables, stories, change list ---------------

import time

from bc_compare.model import RowOp

E = "Cláusula quinta: as partes elegem o foro central."

NUMBERING = (
    '<w:abstractNum w:abstractNumId="0">'
    '<w:lvl w:ilvl="0"><w:start w:val="{start}"/><w:numFmt w:val="decimal"/>'
    '<w:lvlText w:val="%1."/></w:lvl>'
    '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
    '<w:lvlText w:val="%1.%2"/></w:lvl>'
    '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>')


def _num(text, level=0):
    return {"runs": [(text, None)], "num": (1, level)}


def _tbl(*rows):
    return ("<w:tbl>" + "".join(
        "<w:tr>" + "".join(f"<w:tc><w:p><w:r><w:t>{c}</w:t></w:r></w:p></w:tc>"
                           for c in row) + "</w:tr>" for row in rows)
        + "</w:tbl>")


def _ops(cmp, story="body"):
    return [(op.op, op.orig.text if op.orig else None,
             op.mod.text if op.mod else None) for op in cmp.stories[story]]


def test_move_detected(tmp_path):
    cmp = _cmp(tmp_path, [A, B, C, E, D], [E, A, B, C, D])
    ops = cmp.stories["body"]
    assert [op.op for op in ops] == [
        "move_to", "equal", "equal", "equal", "move_from", "equal"]
    to, frm = ops[0], ops[4]
    assert to.move_id is not None and to.move_id == frm.move_id
    assert to.mod.text == E and frm.orig.text == E and frm.mod is None
    assert all(s.kind == "equal" for s in to.segments)
    assert all(s.kind == "delete" for s in frm.segments)
    assert [c.kind for c in cmp.changes] == ["move"]
    ch = cmp.changes[0]
    assert ch.uid == "m:" + to.mod.uid
    assert to.change_ids == [ch.id] and frm.change_ids == [ch.id]


def test_move_with_small_edit(tmp_path):
    p = "As partes elegem o foro da comarca de São Paulo para dirimir dúvidas."
    p2 = p.replace("dirimir", "resolver")
    cmp = _cmp(tmp_path, [A, B, C, p, D], [p2, A, B, C, D])
    ops = cmp.stories["body"]
    assert [op.op for op in ops] == [
        "move_to", "equal", "equal", "equal", "move_from", "equal"]
    assert _seg_text(ops[0], "delete") == "dirimir"
    assert _seg_text(ops[0], "insert") == "resolver"
    assert [c.kind for c in cmp.changes] == ["move"]


def test_moved_paragraph_keeps_special_run_equal():
    from bc_compare.differ import story_ops
    ref_o, ref_m = object(), object()
    text = "As partes elegem o foro da comarca de São Paulo"
    po = _para("o:4", [Run(text, None), Run("￼", None, special=ref_o),
                       Run(" para dirimir dúvidas.", None)])
    pm = _para("m:0", [Run(text, None), Run("￼", None, special=ref_m),
                       Run(" para resolver dúvidas.", None)])
    others = [_para(f"x:{i}", [Run(t, None)]) for i, t in enumerate([A, B, C])]
    ops = story_ops(others + [po], [pm] + others)
    to = ops[0]
    assert to.op == "move_to"
    refs = [s for s in to.segments if s.text == "￼"]
    assert len(refs) == 1 and refs[0].kind == "equal" and refs[0].run is pm.runs[1]


def test_short_paragraph_not_move(tmp_path):
    cmp = _cmp(tmp_path, [A, B, C, "Sim.", D], ["Sim.", A, B, C, D])
    ops = [op.op for op in cmp.stories["body"]]
    assert "move_to" not in ops and "move_from" not in ops
    assert sorted(c.kind for c in cmp.changes) == ["delete", "insert"]


def test_auto_renumber(tmp_path):
    numbering = NUMBERING.format(start=13)
    orig = [_num("Objeto"), _num("Prazo")]
    mod = [_num("Objeto"), _num("Garantias do contrato"), _num("Prazo")]
    cmp = _cmp(tmp_path, orig, mod, numbering=numbering)
    ops = cmp.stories["body"]
    assert [op.op for op in ops] == ["equal", "insert", "renumber"]
    rn = ops[2]
    assert (rn.old_number, rn.new_number) == ("14.", "15.")
    assert all(s.kind == "equal" for s in rn.segments)
    changes = [(c.kind, c.old_text, c.new_text) for c in cmp.changes]
    assert changes == [("insert", "", "Garantias do contrato"),
                       ("renumber", "14.", "15.")]
    assert rn.change_ids == [cmp.changes[1].id]


def test_typed_renumber(tmp_path):
    cmp = _cmp(tmp_path, ["14. Prazo"], ["15. Prazo"])
    op = cmp.stories["body"][0]
    assert op.op == "renumber"
    assert (op.old_number, op.new_number) == ("14.", "15.")
    assert [(c.kind, c.old_text, c.new_text) for c in cmp.changes] == [
        ("renumber", "14.", "15.")]


def test_typed_number_with_text_change_is_modify(tmp_path):
    cmp = _cmp(tmp_path, ["14. Prazo de vigência"], ["15. Prazo de validade"])
    op = cmp.stories["body"][0]
    assert op.op == "modify"
    assert [(c.kind, c.old_text, c.new_text) for c in cmp.changes][0] == (
        "renumber", "14.", "15.")
    assert [c.kind for c in cmp.changes] == ["renumber", "replace"]


def _segs(op):
    return [(s.kind, s.text) for s in op.segments]


def test_typed_label_is_one_segment(tmp_path):
    cmp = _cmp(tmp_path, ["14.1. Os pagamentos serão mensais."],
               ["15.1. Os pagamentos serão quinzenais."])
    op = cmp.stories["body"][0]
    assert _segs(op) == [
        ("delete", "14.1."), ("insert", "15.1."),
        ("equal", " Os pagamentos serão "), ("delete", "mensais"),
        ("insert", "quinzenais"), ("equal", ".")]
    # Pure renumber: still a renumber op, label as one delete + one insert.
    cmp = _cmp(tmp_path, ["16.2. Fica eleito o foro."],
               ["17.1. Fica eleito o foro."])
    op = cmp.stories["body"][0]
    assert op.op == "renumber"
    assert _segs(op)[:2] == [("delete", "16.2."), ("insert", "17.1.")]


def test_typed_labels_not_split_in_table_cells(tmp_path):
    t = lambda a: _tbl([a])
    cmp = _cmp(tmp_path, [t("14.1 metros quadrados")], [t("15.1 metros quadrados")])
    para = cmp.stories["body"][0].rows[0].cells[0][0]
    assert ("delete", "14.1") not in _segs(para)


def test_renumbered_clause_with_deletion_reports_both(tmp_path):
    cmp = _cmp(tmp_path,
               ["14.3. Em caso de atraso, incidirá multa, sem prejuízo de perdas."],
               ["15.3. Em caso de atraso, incidirá multa."])
    op = cmp.stories["body"][0]
    kinds = [(c.kind, c.old_text, c.new_text) for c in cmp.changes]
    assert kinds[0] == ("renumber", "14.3.", "15.3.")
    assert kinds[1][0] == "delete"
    assert "sem prejuízo" in kinds[1][1]
    # The text change comes first in change_ids (render marks with it).
    assert op.change_ids == [cmp.changes[1].id, cmp.changes[0].id]
    assert {c.uid for c in cmp.changes} == {"m:body:0"}


def test_renumbered_clause_with_insertion(tmp_path):
    cmp = _cmp(tmp_path, ["15.1. A CONTRATADA executará os serviços."],
               ["16.1. A CONTRATADA executará os serviços e a obra."])
    assert [c.kind for c in cmp.changes] == ["renumber", "insert"]


def test_auto_renumber_with_text_edit(tmp_path):
    numbering = NUMBERING.format(start=13)
    orig = [_num("Objeto do contrato"), _num("Prazo de vigência do contrato")]
    mod = [_num("Objeto do contrato"), _num("Garantias exigidas da contratada"),
           _num("Prazo de validade do contrato")]
    cmp = _cmp(tmp_path, orig, mod, numbering=numbering)
    op = cmp.stories["body"][2]
    assert op.op == "modify"
    assert (op.old_number, op.new_number) == ("14.", "15.")
    assert [(c.kind, c.old_text, c.new_text) for c in cmp.changes
            if c.uid == "m:body:2"][0] == ("renumber", "14.", "15.")
    assert sorted(c.kind for c in cmp.changes) == [
        "insert", "renumber", "replace"]


def test_table_row_inserted(tmp_path):
    t_o = _tbl(["a", "b"], ["c", "d"], ["e", "f"])
    t_m = _tbl(["a", "b"], ["x", "y"], ["c", "d"], ["e", "f"])
    cmp = _cmp(tmp_path, [A, t_o], [A, t_m])
    top = cmp.stories["body"][1]
    assert isinstance(top, TableOp)
    assert [r.op for r in top.rows] == ["equal", "insert", "equal", "equal"]
    assert all(isinstance(r, RowOp) for r in top.rows)
    ins = top.rows[1]
    assert [p.op for c in ins.cells for p in c] == ["insert", "insert"]
    assert len(cmp.changes) == 1
    ch = cmp.changes[0]
    assert ch.kind == "insert" and "x" in ch.new_text and "y" in ch.new_text
    assert ins.change_ids == [ch.id]


def test_table_brief_three_rows_middle_insert(tmp_path):
    t_o = _tbl(["Preço", "100"], ["Prazo", "30"])
    t_m = _tbl(["Preço", "100"], ["Multa", "10%"], ["Prazo", "30"])
    cmp = _cmp(tmp_path, [t_o], [t_m])
    assert [r.op for r in cmp.stories["body"][0].rows] == ["equal", "insert", "equal"]


def test_table_cell_text_changed(tmp_path):
    t_o = _tbl(["Preço total", "cem reais por mês"], ["Prazo", "30 dias"])
    t_m = _tbl(["Preço total", "duzentos reais por mês"], ["Prazo", "30 dias"])
    cmp = _cmp(tmp_path, [t_o], [t_m])
    top = cmp.stories["body"][0]
    assert [r.op for r in top.rows] == ["modify", "equal"]
    cells = top.rows[0].cells
    assert [[p.op for p in c] for c in cells] == [["equal"], ["modify"]]
    assert _seg_text(cells[1][0], "delete") == "cem"
    assert _seg_text(cells[1][0], "insert") == "duzentos"
    assert [c.kind for c in cmp.changes] == ["replace"]
    assert top.rows[0].change_ids == [cmp.changes[0].id]


def test_table_reshaped(tmp_path):
    t_o = _tbl(["a", "b"], ["c", "d"])
    t_m = _tbl(["a", "b", "1"], ["c", "d", "2"])
    cmp = _cmp(tmp_path, [A, t_o], [A, t_m])
    top = cmp.stories["body"][1]
    assert isinstance(top, TableOp)
    assert top.orig is not None and top.mod is not None
    assert [r.op for r in top.rows] == ["delete", "delete", "insert", "insert"]


def test_header_and_footnote_changes(tmp_path):
    ref = '<w:r><w:footnoteReference w:id="1"/></w:r>'
    body = [f"<w:p><w:r><w:t>Texto</w:t></w:r>{ref}</w:p>"]
    o = read_docx(make_docx(tmp_path / "o.docx", body,
                            headers=[["Contrato de serviços"]],
                            footnotes={1: ["Conforme a lei vigente."]}))
    m = read_docx(make_docx(tmp_path / "m.docx", body,
                            headers=[["Contrato de obras"]],
                            footnotes={1: ["Conforme a lei aplicável."]}))
    cmp = compare(o, m)
    assert [(c.story, c.location, c.kind) for c in cmp.changes] == [
        ("header:default:0", "Cabeçalho", "replace"),
        ("footnote:1", "Nota de rodapé 1", "replace")]


def test_change_location_uses_clause_number(tmp_path):
    numbering = NUMBERING.format(start=15)
    orig = [_num("Pagamento"), _num("Primeiro item", 1), _num("O preço é fixo.", 1)]
    mod = [_num("Pagamento"), _num("Primeiro item", 1), _num("O preço é variável.", 1)]
    cmp = _cmp(tmp_path, orig, mod, numbering=numbering)
    assert [c.location for c in cmp.changes] == ["Cl. 15.2"]


def test_deleted_clause_location_uses_own_number(tmp_path):
    numbering = NUMBERING.format(start=4)
    orig = [_num("Objeto do contrato"), _num("Penalidades por atraso na entrega"),
            "Texto final do contrato."]
    mod = [_num("Objeto do contrato"), "Texto final do contrato."]
    cmp = _cmp(tmp_path, orig, mod, numbering=numbering)
    assert [(c.kind, c.location) for c in cmp.changes] == [("delete", "Cl. 5")]


def test_short_word_edit_pairs_as_modify(tmp_path):
    cmp = _cmp(tmp_path, [A, "Objeto", C], [A, "Objetivo", C])
    ops = cmp.stories["body"]
    assert [op.op for op in ops] == ["equal", "modify", "equal"]
    assert [c.kind for c in cmp.changes] == ["replace"]


def test_changes_in_document_order(tmp_path):
    ref = '<w:r><w:footnoteReference w:id="1"/></w:r>'
    o_body = [A, f"<w:p><w:r><w:t>{B}</w:t></w:r>{ref}</w:p>", C]
    m_body = [A + " Novo.", f"<w:p><w:r><w:t>{B}</w:t></w:r>{ref}</w:p>",
              C.replace("doze", "vinte")]
    kw_o = dict(headers=[["Topo antigo"]], footers=[["Rodapé antigo"]],
                footnotes={1: ["Nota antiga."]})
    kw_m = dict(headers=[["Topo novo"]], footers=[["Rodapé novo"]],
                footnotes={1: ["Nota nova."]})
    o = read_docx(make_docx(tmp_path / "o.docx", o_body, **kw_o))
    m = read_docx(make_docx(tmp_path / "m.docx", m_body, **kw_m))
    cmp = compare(o, m)
    ids = [c.id for c in cmp.changes]
    assert ids == sorted(ids) == list(range(1, len(ids) + 1))
    stories = [c.story.split(":")[0] for c in cmp.changes]
    assert stories == ["body", "body", "header", "footer", "footnote"]
    assert list(cmp.stories)[:4] == [
        "body", "header:default:0", "footer:default:0", "footnote:1"]
    assert cmp.changes[0].uid == "m:" + cmp.stories["body"][0].mod.uid


def test_change_snippets_are_short(tmp_path):
    long_o = "Introdução " + "palavra " * 60 + "valor antigo " + "fim " * 40
    long_m = long_o.replace("valor antigo", "valor novo")
    cmp = _cmp(tmp_path, [long_o, A], [long_m, A, "Inserido " * 40])
    assert [c.kind for c in cmp.changes] == ["replace", "insert"]
    for c in cmp.changes:
        assert len(c.old_text) <= 120 and len(c.new_text) <= 120
    assert "antigo" in cmp.changes[0].old_text
    assert "novo" in cmp.changes[0].new_text
    assert cmp.changes[1].new_text.startswith("Inserido")


def test_performance_1500_paragraphs(tmp_path):
    import random
    rnd = random.Random(7)
    vocab = ("contrato parte preço prazo multa foro serviço pagamento obrigação "
             "rescisão vigência cláusula garantia entrega aviso").split()
    paras = [" ".join(rnd.choice(vocab) for _ in range(rnd.randint(15, 40)))
             + f" item {i}." for i in range(1500)]
    mod = list(paras)
    for k, i in enumerate(sorted(rnd.sample(range(1500), 75), reverse=True)):
        if k % 3 == 0:
            mod[i] = "alterado " + mod[i].split(" ", 1)[1]
        elif k % 3 == 1:
            del mod[i]
        else:
            mod.insert(i, "Parágrafo inserido número " + str(i))
    # 10 long paragraphs moved elsewhere, half with a one-word edit
    for k in range(10):
        p = mod.pop(100 + k * 120)
        if k % 2:
            p = p.replace(" ", " ajustado ", 1)
        mod.insert(rnd.randrange(len(mod)), p)
    numbering = NUMBERING.format(start=1)
    o = read_docx(make_docx(tmp_path / "o.docx", [_num(p) for p in paras],
                            numbering=numbering))
    m = read_docx(make_docx(tmp_path / "m.docx", [_num(p) for p in mod],
                            numbering=numbering))
    t0 = time.perf_counter()
    cmp = compare(o, m)
    elapsed = time.perf_counter() - t0
    assert elapsed < 5
    kinds = {c.kind for c in cmp.changes}
    assert {"insert", "delete", "replace", "renumber", "move"} <= kinds
    assert sum(c.kind == "move" for c in cmp.changes) == 10


# --- Task 5 review fixes -----------------------------------------------------

def test_move_with_spread_out_accent_fixes(tmp_path):
    p = ("A contratada devera observar a clausula especifica sobre "
         "responsabilidade tecnica e garantia contratual durante a vigencia")
    p2 = (p.replace("devera", "deverá").replace("clausula", "cláusula")
          .replace("especifica", "específica").replace("tecnica", "técnica")
          .replace("vigencia", "vigência"))
    cmp = _cmp(tmp_path, [A, B, C, p], [p2, A, B, C])
    ops = cmp.stories["body"]
    assert [op.op for op in ops] == [
        "move_to", "equal", "equal", "equal", "move_from"]
    assert [c.kind for c in cmp.changes] == ["move"]


AMOUNTS = [("1.500", "2.000"), ("10.5", "12.5"),
           ("1.000 unidades", "2.000 unidades"), ("A. Silva", "B. Silva")]


def test_amounts_in_table_cells_are_not_renumber(tmp_path):
    t_o = _tbl(*[["Item", old] for old, _ in AMOUNTS])
    t_m = _tbl(*[["Item", new] for _, new in AMOUNTS])
    cmp = _cmp(tmp_path, [t_o], [t_m])
    rows = cmp.stories["body"][0].rows
    assert [r.cells[1][0].op for r in rows] == ["modify"] * 4
    assert [c.kind for c in cmp.changes] == ["replace"] * 4


def test_amounts_in_body_are_not_renumber(tmp_path):
    pairs = AMOUNTS[:3]
    cmp = _cmp(tmp_path, [A] + [o for o, _ in pairs] + [B],
               [A] + [m for _, m in pairs] + [B])
    ops = cmp.stories["body"]
    assert [op.op for op in ops] == ["equal"] + ["modify"] * 3 + ["equal"]
    assert [c.kind for c in cmp.changes] == ["replace"] * 3


def test_location_falls_back_to_typed_number(tmp_path):
    cmp = _cmp(tmp_path,
               ["14. Prazo de vigência", "O prazo é de doze meses.",
                "15. Multa por atraso na entrega"],
               ["14. Prazo de vigência", "O prazo é de vinte meses."])
    assert [(c.kind, c.location) for c in cmp.changes] == [
        ("replace", "Cl. 14"), ("delete", "Cl. 15")]


def _notes_body(ids):
    refs = "".join(f'<w:r><w:t>T{i}</w:t></w:r>'
                   f'<w:r><w:footnoteReference w:id="{i}"/></w:r>' for i in ids)
    return [f"<w:p>{refs}</w:p>"]


N1 = "Conforme a Lei 8.666 de 1993 e alterações."
N2 = "Ver anexo técnico de especificações do serviço."
N3 = "Valores corrigidos anualmente pelo IPCA."
N_NEW = "Nova nota sobre garantias e seguros exigidos."


def test_footnote_inserted_before_existing_notes(tmp_path):
    o = read_docx(make_docx(tmp_path / "o.docx", _notes_body([1, 2]),
                            footnotes={1: [N1], 2: [N2]}))
    m = read_docx(make_docx(tmp_path / "m.docx", _notes_body([3, 1, 2]),
                            footnotes={1: [N1], 2: [N2], 3: [N_NEW]}))
    cmp = compare(o, m)
    notes = [k for k in cmp.stories if k.startswith("footnote")]
    assert notes == ["footnote:1", "footnote:2", "footnote:3"]
    assert [op.op for op in cmp.stories["footnote:1"]] == ["insert"]
    assert [op.op for op in cmp.stories["footnote:2"]] == ["equal"]
    assert [op.op for op in cmp.stories["footnote:3"]] == ["equal"]
    note_changes = [c for c in cmp.changes if c.story.startswith("footnote")]
    assert [(c.story, c.kind, c.location) for c in note_changes] == [
        ("footnote:1", "insert", "Nota de rodapé 1")]


def test_footnote_deleted_in_the_middle(tmp_path):
    o = read_docx(make_docx(tmp_path / "o.docx", _notes_body([1, 2, 3]),
                            footnotes={1: [N1], 2: [N2], 3: [N3]}))
    m = read_docx(make_docx(tmp_path / "m.docx", _notes_body([1, 3]),
                            footnotes={1: [N1], 3: [N3]}))
    cmp = compare(o, m)
    notes = [k for k in cmp.stories if k.startswith("footnote")]
    assert notes == ["footnote:1", "footnote:del:2", "footnote:2"]
    assert [op.op for op in cmp.stories["footnote:del:2"]] == ["delete"]
    assert [op.op for op in cmp.stories["footnote:2"]] == ["equal"]
    note_changes = [c for c in cmp.changes if c.story.startswith("footnote")]
    assert [(c.story, c.kind, c.location) for c in note_changes] == [
        ("footnote:del:2", "delete", "Nota de rodapé 2")]


def _accent_every_other_word(text):
    swap = {"a": "á", "e": "é", "o": "ó"}
    words = text.split(" ")
    for k in range(0, len(words), 2):
        w = words[k]
        pos = next((p for p, ch in enumerate(w) if ch in swap), None)
        if pos is not None:
            words[k] = w[:pos] + swap[w[pos]] + w[pos + 1:]
    return " ".join(words)


def _random_paras(rnd, n, vocab, lo=15, hi=40):
    return [" ".join(rnd.choice(vocab) for _ in range(rnd.randint(lo, hi)))
            for _ in range(n)]


def test_move_with_spread_edits_found_among_many_leftovers():
    """Accents on every other word break all word bigrams; the move must
    still be found with 30 unrelated deleted/inserted paragraphs per side."""
    import random
    from difflib import SequenceMatcher
    from bc_compare.differ import _move_scores
    rnd = random.Random(11)
    vocab = ("contrato parte preco prazo multa foro servico pagamento "
             "obrigacao rescisao vigencia clausula garantia entrega aviso"
             ).split()
    p = " ".join(rnd.choice(vocab) for _ in range(32))
    p2 = _accent_every_other_word(p)
    assert SequenceMatcher(None, p, p2, autojunk=False).ratio() > 0.9
    for n in (5, 30, 60):
        dels = list(enumerate(_random_paras(rnd, n, vocab, 28, 36))) + [(n, p)]
        ins = [(100 + k, t) for k, t in
               enumerate(_random_paras(rnd, n, vocab, 28, 36))] + [(200, p2)]
        found = {(i, j) for _, i, j in _move_scores(dels, ins)}
        assert (n, 200) in found


def test_move_check_covers_200_leftovers_per_side():
    """200 deleted and 200 inserted ~300-character paragraphs: every pair
    is examined and the moved ones are found within the time limit."""
    import random
    from bc_compare.differ import _move_scores
    rnd = random.Random(12)
    vocab = ["".join(rnd.choice("abcdefghilmnoprstuvç") for _ in
                     range(rnd.randint(2, 10))) for _ in range(2000)]
    dels = list(enumerate(_random_paras(rnd, 200, vocab, 45, 60)))
    ins = [(1000 + k, t) for k, t in
           enumerate(_random_paras(rnd, 200, vocab, 45, 60))]
    for k in range(0, 200, 20):  # 10 moves with spread accents
        ins[k] = (ins[k][0], _accent_every_other_word(dels[k][1]))
    t0 = time.perf_counter()
    found = {(i, j) for _, i, j in _move_scores(dels, ins)}
    assert time.perf_counter() - t0 < 5
    for k in range(0, 200, 20):
        assert (k, 1000 + k) in found


def test_text_inserted_right_after_label_is_not_label(tmp_path):
    for new in ["15.1. Nota: Os pagamentos serão mensais.",
                "15.1. (a) Os pagamentos serão mensais."]:
        cmp = _cmp(tmp_path, ["14.1. Os pagamentos serão mensais."], [new])
        op = cmp.stories["body"][0]
        assert _segs(op)[:2] == [("delete", "14.1."), ("insert", "15.1.")]
        changes = [(c.kind, c.uid) for c in cmp.changes]
        assert changes == [("renumber", "m:body:0"), ("insert", "m:body:0")]
    # Deleted right after the label, likewise.
    cmp = _cmp(tmp_path, ["14.1. Nota: Os pagamentos serão mensais."],
               ["15.1. Os pagamentos serão mensais."])
    assert [c.kind for c in cmp.changes] == ["renumber", "delete"]


def test_label_without_space_before_text(tmp_path):
    cmp = _cmp(tmp_path, ["14.1.Os pagamentos serão mensais."],
               ["15.1.Os pagamentos serão mensais."])
    op = cmp.stories["body"][0]
    assert op.op == "renumber"
    assert (op.old_number, op.new_number) == ("14.1.", "15.1.")
    assert _segs(op)[:2] == [("delete", "14.1."), ("insert", "15.1.")]
    # Decimals, amounts and abbreviations are not labels.
    for o, m in [("2.5kg de areia por metro.", "3.5kg de areia por metro."),
                 ("1.500.Reais por mês.", "2.500.Reais por mês."),
                 ("e.g. algo assim.", "i.e. algo assim.")]:
        assert _cmp(tmp_path, [o], [m]).stories["body"][0].op == "modify"

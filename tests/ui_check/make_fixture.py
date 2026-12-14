"""Build the canned `comparar` result used by the UI check (check.mjs).

Runs the real pipeline (docx_factory -> read_docx -> compare -> render_views)
on a small contract pair and writes it as JSON. Not shipped; not a pytest
module.

    python tests/ui_check/make_fixture.py OUT.json
"""
from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from bc_compare.differ import anchor_uid, compare  # noqa: E402
from bc_compare.docx_reader import read_docx  # noqa: E402
from bc_compare.redline_writer import _para_ops, redline_text  # noqa: E402
from bc_compare.render import changes_json, render_views, summary  # noqa: E402
from tests.docx_factory import make_docx  # noqa: E402

B = {"b": True}
SEGURO = ("A CONTRATADA manterá seguro de responsabilidade civil durante toda "
          "a vigência deste Contrato.")


def _title(text):
    return {"runs": [(text, B)]}


def _ref(text, nid, tail=""):
    return (f'<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r>'
            f'<w:r><w:footnoteReference w:id="{nid}"/></w:r>'
            f'<w:r><w:t xml:space="preserve">{tail}</w:t></w:r></w:p>')


ORIGINAL = [
    _title("14. Prazo de Pagamento"),
    "14.1. Os pagamentos serão efetuados mediante apresentação de nota "
    "fiscal, acompanhada do relatório de medição aprovado pela CONTRATANTE.",
    _ref("14.2. A CONTRATANTE pagará cada fatura no prazo de 30 (trinta) dias "
         "contados do recebimento da nota fiscal", 1, "."),
    "14.3. Em caso de atraso, incidirá multa de 2% sobre o valor devido, sem "
    "prejuízo de perdas e danos.",
    _title("15. Obrigações da Contratada"),
    "15.1. A CONTRATADA executará os serviços com diligência, observando as "
    "normas técnicas aplicáveis.",
    "15.2. A CONTRATADA\tmanterá equipe técnica qualificada.",
    "",
    _title("16. Disposições Gerais"),
    "16.1. " + SEGURO,
    "16.2. Fica eleito o foro da Comarca de São Paulo para dirimir dúvidas.",
]

MODIFIED = [
    _title("14. Confidencialidade"),
    "14.1. As Partes manterão sigilo sobre todas as informações recebidas em "
    "razão deste Contrato.",
    _title("15. Prazo de Pagamento"),
    "15.1. Os pagamentos serão efetuados mediante apresentação de nota "
    "fiscal, acompanhada do relatório de medição aprovado pela CONTRATANTE.",
    _ref("15.2. A CONTRATANTE pagará cada fatura no prazo de 45 (quarenta e "
         "cinco) dias contados do recebimento da nota fiscal", 1, "."),
    "15.3. Em caso de atraso, incidirá multa de 2% sobre o valor devido.",
    _title("16. Obrigações da Contratada"),
    SEGURO,
    "16.1. A CONTRATADA executará os serviços com diligência, observando as "
    "normas técnicas aplicáveis e a legislação vigente.",
    "16.2. A CONTRATADA\tmanterá equipe técnica qualificada.",
    "",
    _title("17. Disposições Gerais"),
    "17.1. Fica eleito o foro da Comarca de São Paulo para dirimir dúvidas.",
]


def build(out: Path) -> dict:
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        o = read_docx(make_docx(
            tmp / "o.docx", ORIGINAL, headers=[["Contrato de Prestação de Serviços"]],
            footnotes={1: ["Prazo conforme a política de pagamentos."]}))
        m = read_docx(make_docx(
            tmp / "m.docx", MODIFIED,
            headers=[["Contrato de Prestação de Serviços — minuta revisada"]],
            footnotes={1: ["Prazo conforme a política de pagamentos de 2026."]}))
        cmp = compare(o, m)
    result = {"ok": True, "views": render_views(cmp),
              "views_numeracao": render_views(cmp, keep_auto_numbering=True),
              "alteracoes": changes_json(cmp), "resumo": summary(cmp),
              "nomes": ["Contrato_Servicos_v3.docx",
                        "Contrato_Servicos_v4_revisado.docx"],
              # Python's redline text per anchor: the check compares the
              # UI's comment offsets against it.
              "rtext": {anchor_uid(op): redline_text(op)
                        for ops in cmp.stories.values()
                        for op in _para_ops(ops)}}
    out.write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")
    return result


if __name__ == "__main__":
    res = build(Path(sys.argv[1]))
    print(res["resumo"])
    for c in res["alteracoes"]:
        print(c["id"], c["kind"], c["location"], c["uid"], "|", c["old_text"][:40], "|", c["new_text"][:40])

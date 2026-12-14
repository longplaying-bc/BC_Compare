"""Command line: python -m bc_compare ORIGINAL MODIFICADO -o SAIDA.docx"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from bc_compare.differ import compare
from bc_compare.docx_reader import READ_ERRORS, read_docx
from bc_compare.redline_writer import write_redline


def _parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="bc_compare",
        description="Compara dois documentos Word e gera um .docx com "
                    "alterações controladas (revisões nativas do Word).")
    p.add_argument("original", help="documento original (.docx)")
    p.add_argument("modificado", help="documento modificado (.docx)")
    p.add_argument("-o", "--saida", required=True,
                   help="arquivo .docx de saída com as alterações")
    p.add_argument("--autor", default="BC Compare",
                   help="autor das alterações controladas (padrão: BC Compare)")
    p.add_argument("--manter-numeracao", action="store_true",
                   help="manter a numeração automática do Word "
                        "(por padrão ela é convertida em texto)")
    return p


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    docs = []
    for label, path in (("original", args.original),
                        ("modificado", args.modificado)):
        try:
            docs.append(read_docx(path))
        except READ_ERRORS as exc:
            print(f"Erro: não foi possível ler o documento {label} "
                  f"'{Path(path).name}': {exc}", file=sys.stderr)
            return 2
    try:
        cmp = compare(docs[0], docs[1])
    except Exception as exc:  # noqa: BLE001 - internal; never a traceback
        print(f"Erro: não foi possível comparar os documentos: {exc}",
              file=sys.stderr)
        return 2
    try:
        out = write_redline(cmp, args.saida, author=args.autor,
                            keep_auto_numbering=args.manter_numeracao)
    except OSError as exc:
        print(f"Erro: não foi possível gravar '{args.saida}': {exc}",
              file=sys.stderr)
        return 2
    except Exception as exc:  # noqa: BLE001 - internal; never a traceback
        print(f"Erro: não foi possível gerar o redline: {exc}",
              file=sys.stderr)
        return 2
    n = len(cmp.changes)
    print(f"{n} alteração" if n == 1 else f"{n} alterações")
    print(out)
    return 0


if __name__ == "__main__":
    sys.exit(main())

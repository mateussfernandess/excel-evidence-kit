"""Interface de linha de comando: `excel-evidence compare A B --key id -o evidencia.xlsx`."""

from __future__ import annotations

import argparse
import os
import sys

from . import __version__
from .diff import DuplicateKeyError, compare_tables
from .reader import load_table
from .report import write_evidence


def _split(values: list[str] | None) -> list[str]:
    out: list[str] = []
    for v in values or []:
        out.extend(p.strip() for p in v.split(",") if p.strip())
    return out


def _same_file(a: str, b: str) -> bool:
    """True se os dois caminhos apontam para o mesmo arquivo (considera maiúsculas no Windows, `..` e links)."""
    try:
        return os.path.samefile(a, b)
    except OSError:  # algum dos dois não existe: não pode ser o mesmo arquivo
        return False


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel-evidence",
        description="Compara duas planilhas (xlsx/csv) e gera um workbook Excel de evidência.",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    cmp_ = sub.add_parser("compare", help="compara o arquivo A (antes) com o B (depois)")
    cmp_.add_argument("file_a", help="arquivo A: antes / origem (.xlsx, .xlsm ou .csv)")
    cmp_.add_argument("file_b", help="arquivo B: depois / destino (.xlsx, .xlsm ou .csv)")
    cmp_.add_argument("-k", "--key", action="append", required=True,
                      help="coluna chave; repita ou separe por vírgula para chave composta")
    cmp_.add_argument("-o", "--output", default="evidencia.xlsx", help="workbook de saída (padrão: evidencia.xlsx)")
    cmp_.add_argument("-t", "--tolerance", type=float, default=0.0,
                      help="diferença numérica absoluta tolerada (padrão: 0)")
    cmp_.add_argument("-i", "--ignore", action="append", help="coluna a ignorar; repita ou separe por vírgula")
    cmp_.add_argument("--sheet-a", help="aba do arquivo A (padrão: primeira)")
    cmp_.add_argument("--sheet-b", help="aba do arquivo B (padrão: primeira)")
    cmp_.add_argument("--fail-on-diff", action="store_true",
                      help="sai com código 1 se houver diferenças (útil em CI/pipelines)")
    return parser


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):  # consoles Windows antigos (cp1252/cp850)
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    args = build_parser().parse_args(argv)
    for label, source in (("A", args.file_a), ("B", args.file_b)):
        if _same_file(args.output, source):  # gravar a evidência apagaria o arquivo de entrada
            print(f"erro: a saída {args.output!r} é o próprio arquivo {label} ({source!r}); "
                  "escolha outro caminho com -o para não sobrescrever a entrada.", file=sys.stderr)
            return 2
    try:
        left = load_table(args.file_a, sheet=args.sheet_a)
        right = load_table(args.file_b, sheet=args.sheet_b)
        result = compare_tables(left, right, _split(args.key),
                                tolerance=args.tolerance, ignore_columns=_split(args.ignore))
    except (FileNotFoundError, KeyError, ValueError, DuplicateKeyError) as exc:
        print(f"erro: {exc}", file=sys.stderr)
        return 2
    try:
        out = write_evidence(result, args.output)
    except OSError as exc:  # ex.: arquivo de saída aberto no Excel (PermissionError no Windows)
        print(f"erro: não foi possível gravar {args.output!r} ({exc.strerror or exc}). "
              "Feche o arquivo se estiver aberto no Excel ou escolha outro caminho com -o.", file=sys.stderr)
        return 2

    print(f"Linhas iguais:      {result.unchanged_count}")
    print(f"Adicionadas (B):    {len(result.added)}")
    print(f"Removidas (A):      {len(result.removed)}")
    print(f"Alteradas:          {len(result.changed)} ({result.cell_change_count} célula(s))")
    if result.columns_only_left or result.columns_only_right:
        print(f"Colunas só em A:    {', '.join(result.columns_only_left) or '-'}")
        print(f"Colunas só em B:    {', '.join(result.columns_only_right) or '-'}")
    print(f"Evidência gerada:   {out}")
    return 1 if (args.fail_on_diff and result.has_differences) else 0


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())

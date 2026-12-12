"""excel-evidence-kit: compara duas planilhas e gera um workbook de evidência."""

from .diff import CellChange, DiffResult, DuplicateKeyError, RowChange, compare_tables
from .reader import FileMeta, Table, load_table
from .report import write_evidence

__all__ = [
    "CellChange",
    "DiffResult",
    "DuplicateKeyError",
    "FileMeta",
    "RowChange",
    "Table",
    "compare",
    "compare_tables",
    "load_table",
    "write_evidence",
]

__version__ = "0.1.0"


def compare(
    left_path,
    right_path,
    keys,
    output=None,
    *,
    tolerance=0.0,
    ignore_columns=(),
    left_sheet=None,
    right_sheet=None,
):
    """Atalho de alto nível: lê os dois arquivos, compara e (opcionalmente) grava a evidência."""
    left = load_table(left_path, sheet=left_sheet)
    right = load_table(right_path, sheet=right_sheet)
    result = compare_tables(left, right, keys, tolerance=tolerance, ignore_columns=ignore_columns)
    if output is not None:
        write_evidence(result, output)
    return result

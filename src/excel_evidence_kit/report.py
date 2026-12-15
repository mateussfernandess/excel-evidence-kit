"""Geração do workbook Excel de evidência (openpyxl)."""

from __future__ import annotations

import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .diff import DiffResult, _as_number

AUTHOR = "excel-evidence-kit"

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
ADDED_FILL = PatternFill("solid", fgColor="C6EFCE")
REMOVED_FILL = PatternFill("solid", fgColor="FFC7CE")
CHANGED_FILL = PatternFill("solid", fgColor="FFEB9C")
KEY_FILL = PatternFill("solid", fgColor="DDEBF7")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _visible_control(match: re.Match) -> str:
    return f"\\x{ord(match.group()):02x}"


def _safe(value: Any) -> Any:
    """Evita que textos sejam interpretados como fórmula e converte tipos não suportados.

    Caracteres de controle que o formato xlsx não aceita (ex.: `\\x0b`, `\\x00`) viram o
    texto `\\x0b`. Sem isso, o openpyxl levanta IllegalCharacterError e a evidência não sai.
    """
    if value is None or isinstance(value, (int, float, bool, datetime)):
        return value
    if not isinstance(value, str):
        value = str(value)
    return ILLEGAL_CHARACTERS_RE.sub(_visible_control, value)


def _set(ws: Worksheet, row: int, col: int, value: Any):
    cell = ws.cell(row=row, column=col, value=_safe(value))
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"  # evidência não deve executar fórmulas vindas dos dados
    return cell


def _header(ws: Worksheet, row: int, values: Iterable[str], fill: PatternFill = HEADER_FILL) -> None:
    for col, v in enumerate(values, start=1):
        c = _set(ws, row, col, v)
        c.fill, c.font, c.border = fill, HEADER_FONT, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _autofit(ws: Worksheet, min_w: int = 8, max_w: int = 60) -> None:
    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                widths[c.column] = max(widths.get(c.column, 0), len(str(c.value)))
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(min_w, min(max_w, w + 2))


def _table_sheet(wb: Workbook, title: str, columns: list[str], rows: list[dict], fill: PatternFill) -> Worksheet:
    ws = wb.create_sheet(title)
    _header(ws, 1, columns)
    for r, row in enumerate(rows, start=2):
        for c, col in enumerate(columns, start=1):
            cell = _set(ws, r, c, row.get(col))
            cell.fill, cell.border = fill, BORDER
    if not rows:
        _set(ws, 2, 1, "(nenhuma linha)").font = Font(italic=True, color="808080")
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(rows) + 1}"
    _autofit(ws)
    return ws


def _summary(wb: Workbook, result: DiffResult, generated_at: str) -> None:
    ws = wb.active
    ws.title = "Resumo"
    ws["A1"] = "Evidência de comparação de planilhas"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ws["A2"] = f"Gerado em {generated_at} (UTC) por {AUTHOR}"
    ws["A2"].font = Font(italic=True, color="808080")

    status = "COM DIFERENÇAS" if result.has_differences else "SEM DIFERENÇAS"
    ws["A4"], ws["B4"] = "Status", status
    ws["A4"].font = Font(bold=True)
    ws["B4"].font = Font(bold=True, color="FFFFFF")
    ws["B4"].fill = PatternFill("solid", fgColor="C00000" if result.has_differences else "00B050")

    lm, rm = result.left_meta, result.right_meta
    info = [
        ("Arquivo A (antes/origem)", lm.name if lm else "-"),
        ("Arquivo B (depois/destino)", rm.name if rm else "-"),
        ("Coluna(s) chave", ", ".join(result.keys)),
        ("Tolerância numérica", result.tolerance),
        ("Colunas ignoradas", ", ".join(result.ignored_columns) or "-"),
        ("Colunas comparadas", len(result.columns)),
    ]
    r = 6
    for label, value in info:
        _set(ws, r, 1, label).font = Font(bold=True)
        _set(ws, r, 2, value)
        r += 1

    r += 1
    _header(ws, r, ["Indicador", "Quantidade"])
    first = r + 1
    counts = [
        ("Linhas iguais", result.unchanged_count),
        ("Linhas adicionadas (só em B)", len(result.added)),
        ("Linhas removidas (só em A)", len(result.removed)),
        ("Linhas alteradas", len(result.changed)),
        ("Células alteradas", result.cell_change_count),
        ("Colunas só em A", len(result.columns_only_left)),
        ("Colunas só em B", len(result.columns_only_right)),
    ]
    for label, value in counts:
        r += 1
        _set(ws, r, 1, label).border = BORDER
        _set(ws, r, 2, value).border = BORDER
    # Formatação condicional: diferenças > 0 ficam em vermelho; a linha "iguais" fica verde.
    ws.conditional_formatting.add(
        f"B{first + 1}:B{r}",
        CellIsRule(operator="greaterThan", formula=["0"], fill=REMOVED_FILL, font=Font(bold=True, color="9C0006")),
    )
    ws.conditional_formatting.add(
        f"B{first}", CellIsRule(operator="greaterThan", formula=["0"], fill=ADDED_FILL)
    )

    if result.columns_only_left or result.columns_only_right:
        r += 2
        _set(ws, r, 1, "Colunas só em A").font = Font(bold=True)
        _set(ws, r, 2, ", ".join(result.columns_only_left) or "-")
        _set(ws, r + 1, 1, "Colunas só em B").font = Font(bold=True)
        _set(ws, r + 1, 2, ", ".join(result.columns_only_right) or "-")

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 48


def _changed_sheet(wb: Workbook, result: DiffResult) -> None:
    """Linhas alteradas com o valor novo e destaque + comentário (valor antigo) nas células alteradas."""
    ws = wb.create_sheet("Alteradas")
    columns = result.keys + result.columns
    _header(ws, 1, columns)
    col_idx = {c: i for i, c in enumerate(columns, start=1)}
    for r, rc in enumerate(result.changed, start=2):
        for c in columns:
            cell = _set(ws, r, col_idx[c], rc.after.get(c))
            cell.border = BORDER
            if c in result.keys:
                cell.fill = KEY_FILL
        for ch in rc.changes:
            cell = ws.cell(row=r, column=col_idx[ch.column])
            cell.fill = CHANGED_FILL
            cell.font = Font(bold=True, color="9C5700")
            cell.comment = Comment(f"Antes: {ch.before!r}\nDepois: {ch.after!r}", AUTHOR, width=260, height=80)
    if not result.changed:
        _set(ws, 2, 1, "(nenhuma linha)").font = Font(italic=True, color="808080")
    ws.freeze_panes = ws.cell(row=2, column=len(result.keys) + 1)
    _autofit(ws)


def _detail_sheet(wb: Workbook, result: DiffResult) -> None:
    """Uma linha por célula alterada (formato longo), com delta e formatação condicional."""
    ws = wb.create_sheet("Detalhe_Celulas")
    _header(ws, 1, ["Chave", "Coluna", "Antes", "Depois", "Delta", "Delta %"])
    r = 1
    for rc in result.changed:
        key = " | ".join(rc.key)
        for ch in rc.changes:
            r += 1
            delta = ch.delta
            pct = None
            if delta is not None:
                before = _as_number(ch.before)
                pct = (delta / before) if before else None
            for col, value in enumerate([key, ch.column, ch.before, ch.after, delta, pct], start=1):
                _set(ws, r, col, value).border = BORDER
            ws.cell(row=r, column=6).number_format = "0.00%"
    if r > 1:
        ws.auto_filter.ref = f"A1:F{r}"
        ws.conditional_formatting.add(
            f"E2:E{r}", CellIsRule(operator="lessThan", formula=["0"], fill=REMOVED_FILL, font=Font(color="9C0006"))
        )
        ws.conditional_formatting.add(
            f"E2:E{r}", CellIsRule(operator="greaterThan", formula=["0"], fill=ADDED_FILL, font=Font(color="006100"))
        )
        ws.conditional_formatting.add(
            f"F2:F{r}",
            ColorScaleRule(start_type="num", start_value=-0.5, start_color="F8696B",
                           mid_type="num", mid_value=0, mid_color="FFFFFF",
                           end_type="num", end_value=0.5, end_color="63BE7B"),
        )
        # Destaca mudanças de texto (sem delta numérico)
        ws.conditional_formatting.add(
            f"A2:D{r}", FormulaRule(formula=["ISBLANK($E2)"], fill=CHANGED_FILL)
        )
    else:
        _set(ws, 2, 1, "(nenhuma célula alterada)").font = Font(italic=True, color="808080")
    ws.freeze_panes = "A2"
    _autofit(ws)


def _meta_sheet(wb: Workbook, result: DiffResult, generated_at: str) -> None:
    from . import __version__

    ws = wb.create_sheet("Metadados")
    _header(ws, 1, ["Campo", "Arquivo A", "Arquivo B"])
    lm, rm = result.left_meta, result.right_meta
    fields = [
        ("Nome", "name"),
        ("Caminho", "path"),
        ("Aba lida", "sheet"),
        ("Tamanho (bytes)", "size_bytes"),
        ("SHA-256", "sha256"),
        ("Modificado em (UTC)", "modified_at"),
        ("Linhas de dados", "row_count"),
        ("Colunas", "column_count"),
    ]
    r = 1
    for label, attr in fields:
        r += 1
        _set(ws, r, 1, label).font = Font(bold=True)
        _set(ws, r, 2, getattr(lm, attr, None) if lm else None)
        _set(ws, r, 3, getattr(rm, attr, None) if rm else None)
    r += 2
    for label, value in [
        ("Gerado em (UTC)", generated_at),
        ("Ferramenta", f"{AUTHOR} {__version__}"),
        ("Colunas A", ", ".join(result.left_columns)),
        ("Colunas B", ", ".join(result.right_columns)),
    ]:
        _set(ws, r, 1, label).font = Font(bold=True)
        _set(ws, r, 2, value)
        r += 1
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 70
    ws.column_dimensions["C"].width = 70


def write_evidence(result: DiffResult, output: str | Path) -> Path:
    """Grava o workbook de evidência e devolve o caminho gerado."""
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    generated_at = datetime.now(timezone.utc).isoformat(timespec="seconds")

    wb = Workbook()
    _summary(wb, result, generated_at)
    _table_sheet(wb, "Adicionadas", result.right_columns, result.added, ADDED_FILL)
    _table_sheet(wb, "Removidas", result.left_columns, result.removed, REMOVED_FILL)
    _changed_sheet(wb, result)
    _detail_sheet(wb, result)
    _meta_sheet(wb, result, generated_at)
    wb.save(output)
    return output

"""Leitura de planilhas (xlsx/csv) para uma estrutura tabular simples + metadados."""

from __future__ import annotations

import csv
import hashlib
import re
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

SUPPORTED = {".xlsx", ".xlsm", ".csv"}
_INT = re.compile(r"^-?(0|[1-9]\d*)$")
_FLOAT = re.compile(r"^-?(0|[1-9]\d*)\.\d+$")


def coerce_csv_value(value: str):
    """Converte texto numérico do CSV em int/float, preservando códigos com zero à esquerda ("0012")."""
    s = value.strip()
    if s == "":
        return None
    if _INT.match(s):
        return int(s)
    if _FLOAT.match(s):
        return float(s)
    return s


@dataclass
class FileMeta:
    """Metadados do arquivo de entrada, usados na aba de evidência."""

    path: str
    name: str
    size_bytes: int
    sha256: str
    modified_at: str
    sheet: str | None
    row_count: int = 0
    column_count: int = 0


@dataclass
class Table:
    columns: list[str]
    rows: list[dict[str, Any]]
    meta: FileMeta | None = field(default=None)


def sha256_of(path: Path, chunk: int = 1 << 16) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        while block := fh.read(chunk):
            h.update(block)
    return h.hexdigest()


def _clean_header(values) -> list[str]:
    cols: list[str] = []
    for i, v in enumerate(values, start=1):
        name = str(v).strip() if v is not None and str(v).strip() else f"col_{i}"
        base, n = name, 2
        while name in cols:  # cabeçalhos duplicados viram "nome_2", "nome_3"...
            name = f"{base}_{n}"
            n += 1
        cols.append(name)
    return cols


def _read_csv(path: Path) -> tuple[list[str], list[list[Any]]]:
    text = path.read_text(encoding="utf-8-sig")
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    reader = csv.reader(text.splitlines(), dialect)
    data = [r for r in reader if any(c.strip() for c in r)]
    if not data:
        return [], []
    return data[0], data[1:]


def _read_xlsx(path: Path, sheet: str | None) -> tuple[list[str], list[list[Any]], str]:
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except (zipfile.BadZipFile, KeyError):  # CSV/.xls renomeado, arquivo corrompido ou baixado pela metade
        raise ValueError(
            f"{path.name}: não é um arquivo Excel válido (.xlsx/.xlsm). Se for um CSV ou .xls renomeado, "
            "use a extensão correta ou salve de novo como .xlsx no Excel."
        ) from None
    try:
        if sheet and sheet not in wb.sheetnames:
            raise ValueError(f"{path.name}: aba {sheet!r} não encontrada (abas: {', '.join(wb.sheetnames)})")
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        title = ws.title
    finally:
        wb.close()
    rows = [r for r in rows if any(v is not None and str(v).strip() != "" for v in r)]
    if not rows:
        return [], [], title
    return rows[0], rows[1:], title


def load_table(path: str | Path, sheet: str | None = None) -> Table:
    """Lê um arquivo xlsx/csv. A primeira linha não vazia é o cabeçalho."""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix not in SUPPORTED:
        raise ValueError(f"Formato não suportado: {suffix!r} (use {', '.join(sorted(SUPPORTED))})")
    if not path.exists():
        raise FileNotFoundError(path)

    if suffix == ".csv":
        header, body = _read_csv(path)
        body = [[coerce_csv_value(v) for v in r] for r in body]
        sheet_name = None
    else:
        header, body, sheet_name = _read_xlsx(path, sheet)

    columns = _clean_header(header)
    rows = []
    for raw in body:
        raw = list(raw) + [None] * (len(columns) - len(raw))
        rows.append(dict(zip(columns, raw[: len(columns)])))

    stat = path.stat()
    meta = FileMeta(
        path=str(path.resolve()),
        name=path.name,
        size_bytes=stat.st_size,
        sha256=sha256_of(path),
        modified_at=datetime.fromtimestamp(stat.st_mtime, tz=timezone.utc).isoformat(timespec="seconds"),
        sheet=sheet_name,
        row_count=len(rows),
        column_count=len(columns),
    )
    return Table(columns=columns, rows=rows, meta=meta)

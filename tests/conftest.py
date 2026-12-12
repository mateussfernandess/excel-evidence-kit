from pathlib import Path

import pytest
from openpyxl import Workbook


def write_xlsx(path: Path, rows: list[list], sheet: str = "Dados") -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


@pytest.fixture
def make_xlsx(tmp_path):
    def _make(name: str, rows: list[list], sheet: str = "Dados") -> Path:
        return write_xlsx(tmp_path / name, rows, sheet)

    return _make


@pytest.fixture
def make_csv(tmp_path):
    def _make(name: str, text: str) -> Path:
        p = tmp_path / name
        p.write_text(text, encoding="utf-8")
        return p

    return _make

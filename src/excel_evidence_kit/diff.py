"""Motor de comparação linha a linha / célula a célula."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from typing import Any, Iterable, Sequence

from .reader import FileMeta, Table


class DuplicateKeyError(ValueError):
    """A chave informada não identifica as linhas de forma única."""


@dataclass
class CellChange:
    column: str
    before: Any
    after: Any

    @property
    def delta(self) -> float | None:
        b, a = _as_number(self.before), _as_number(self.after)
        if b is None or a is None:
            return None
        return round(a - b, 10)


@dataclass
class RowChange:
    key: tuple
    before: dict[str, Any]
    after: dict[str, Any]
    changes: list[CellChange]


@dataclass
class DiffResult:
    keys: list[str]
    columns: list[str]  # colunas comparadas (comuns, sem chave e sem ignoradas)
    added: list[dict[str, Any]] = field(default_factory=list)
    removed: list[dict[str, Any]] = field(default_factory=list)
    changed: list[RowChange] = field(default_factory=list)
    unchanged_count: int = 0
    columns_only_left: list[str] = field(default_factory=list)
    columns_only_right: list[str] = field(default_factory=list)
    ignored_columns: list[str] = field(default_factory=list)
    tolerance: float = 0.0
    left_columns: list[str] = field(default_factory=list)
    right_columns: list[str] = field(default_factory=list)
    left_meta: FileMeta | None = None
    right_meta: FileMeta | None = None

    @property
    def cell_change_count(self) -> int:
        return sum(len(rc.changes) for rc in self.changed)

    @property
    def has_differences(self) -> bool:
        return bool(
            self.added or self.removed or self.changed or self.columns_only_left or self.columns_only_right
        )


# --------------------------------------------------------------------------- normalização

# Números com separador de milhar e decimal, nos dois formatos (grupos de 3 dígitos obrigatórios,
# para não confundir com listas ou códigos). "1.234" e "1,234" sozinhos continuam ambíguos e
# seguem a regra antiga (ponto = decimal; vírgula = decimal pt-BR).
_MILHAR_PT_BR = re.compile(r"^[-+]?\d{1,3}(\.\d{3})+,\d+$")
_MILHAR_EN_US = re.compile(r"^[-+]?\d{1,3}(,\d{3})+\.\d+$")


def _as_number(value: Any) -> float | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float, Decimal)):
        f = float(value)
        return None if math.isnan(f) else f
    if isinstance(value, str):
        s = value.strip().replace(" ", "")
        if not s:
            return None
        if "," in s and "." not in s:  # "1234,56" (decimal pt-BR simples)
            s = s.replace(",", ".")
        elif _MILHAR_PT_BR.match(s):  # "1.234,56" / "12.345.678,9"
            s = s.replace(".", "").replace(",", ".")
        elif _MILHAR_EN_US.match(s):  # "1,234.56"
            s = s.replace(",", "")
        try:
            f = float(s)
        except ValueError:
            return None
        return None if math.isnan(f) or math.isinf(f) else f
    return None


def normalize(value: Any) -> Any:
    """Normaliza um valor para comparação: vazio -> None, números -> float, texto sem espaços nas bordas."""
    if value is None:
        return None
    if isinstance(value, str):
        value = value.strip()
        if value == "":
            return None
    num = _as_number(value)
    if num is not None:
        return num
    if isinstance(value, datetime):
        return value.isoformat() if value.time() != datetime.min.time() else value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return value


def _key_part(value: Any) -> str:
    v = normalize(value)
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v)


def values_equal(a: Any, b: Any, tolerance: float = 0.0) -> bool:
    na, nb = normalize(a), normalize(b)
    if isinstance(na, float) and isinstance(nb, float):
        return abs(na - nb) <= tolerance + 1e-12
    if isinstance(na, str) and isinstance(nb, str):
        # datas em xlsx vs. texto ISO no csv (ex.: "2026-01-31 00:00:00" vs "2026-01-31")
        return na == nb or na.replace("T", " ").removesuffix(" 00:00:00") == nb.replace("T", " ").removesuffix(" 00:00:00")
    return na == nb


# --------------------------------------------------------------------------- comparação


def _index(table: Table, keys: Sequence[str], side: str) -> dict[tuple, dict[str, Any]]:
    index: dict[tuple, dict[str, Any]] = {}
    dups: list[tuple] = []
    for row in table.rows:
        k = tuple(_key_part(row.get(c)) for c in keys)
        if k in index:
            dups.append(k)
        index[k] = row
    if dups:
        sample = ", ".join(str(d) for d in dups[:5])
        raise DuplicateKeyError(f"Chave duplicada no arquivo {side} ({len(dups)} ocorrência(s)): {sample}")
    return index


def compare_tables(
    left: Table,
    right: Table,
    keys: str | Sequence[str],
    *,
    tolerance: float = 0.0,
    ignore_columns: Iterable[str] = (),
) -> DiffResult:
    """Compara `left` (antes/origem) com `right` (depois/destino) usando a(s) coluna(s) chave."""
    keys = [keys] if isinstance(keys, str) else list(keys)
    if not keys:
        raise ValueError("Informe ao menos uma coluna chave.")
    if tolerance < 0:
        raise ValueError("A tolerância não pode ser negativa.")
    for side, table in (("A", left), ("B", right)):
        missing = [k for k in keys if k not in table.columns]
        if missing:
            raise KeyError(f"Coluna(s) chave ausente(s) no arquivo {side}: {missing}")

    ignored = [c for c in ignore_columns if c not in keys]
    skip = set(keys) | set(ignored)
    right_set = set(right.columns)
    left_set = set(left.columns)
    compared = [c for c in left.columns if c in right_set and c not in skip]

    result = DiffResult(
        keys=keys,
        columns=compared,
        columns_only_left=[c for c in left.columns if c not in right_set and c not in skip],
        columns_only_right=[c for c in right.columns if c not in left_set and c not in skip],
        ignored_columns=ignored,
        tolerance=tolerance,
        left_columns=list(left.columns),
        right_columns=list(right.columns),
        left_meta=left.meta,
        right_meta=right.meta,
    )

    li = _index(left, keys, "A")
    ri = _index(right, keys, "B")

    for k, lrow in li.items():
        rrow = ri.get(k)
        if rrow is None:
            result.removed.append(lrow)
            continue
        changes = [
            CellChange(c, lrow.get(c), rrow.get(c))
            for c in compared
            if not values_equal(lrow.get(c), rrow.get(c), tolerance)
        ]
        if changes:
            result.changed.append(RowChange(k, lrow, rrow, changes))
        else:
            result.unchanged_count += 1

    result.added = [row for k, row in ri.items() if k not in li]
    return result

"""Gera planilhas SINTÉTICAS de exemplo (estoque fictício) para demonstrar o excel-evidence-kit.

Uso: python examples/generate_samples.py [pasta_saida]
Saída: estoque_antes.xlsx, estoque_depois.xlsx e estoque_depois.csv
Todos os dados são aleatórios (seed fixa) — nenhum dado real.
"""

from __future__ import annotations

import csv
import random
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

COLUMNS = ["filial", "sku", "produto", "categoria", "quantidade", "preco_unitario", "atualizado_em"]
FILIAIS = ["F01", "F02", "F03"]
CATEGORIAS = ["Papelaria", "Informática", "Limpeza", "Copa"]
ITENS = ["Caneta azul", "Caderno A4", "Mouse sem fio", "Teclado", "Detergente", "Café 500g",
         "Copo descartável", "Grampeador", "Pen drive 32GB", "Papel sulfite", "Álcool 70%", "Filtro de café"]


def build_before(rng: random.Random) -> list[dict]:
    rows = []
    base = date(2026, 1, 31)
    for filial in FILIAIS:
        for i, item in enumerate(ITENS, start=1):
            rows.append({
                "filial": filial,
                "sku": f"SKU-{i:04d}",
                "produto": item,
                "categoria": CATEGORIAS[i % len(CATEGORIAS)],
                "quantidade": rng.randint(0, 500),
                "preco_unitario": round(rng.uniform(1, 250), 2),
                "atualizado_em": (base - timedelta(days=rng.randint(0, 30))).isoformat(),
            })
    return rows


def build_after(before: list[dict], rng: random.Random) -> list[dict]:
    after = [dict(r) for r in before]
    for r in after:  # todas as linhas recebem nova data -> coluna boa para --ignore
        r["atualizado_em"] = "2026-02-28"
    # ruído de arredondamento (some com --tolerance 0.01)
    for r in rng.sample(after, 5):
        r["preco_unitario"] = round(r["preco_unitario"] + 0.004, 3)
    # alterações reais
    for r in rng.sample(after, 6):
        r["quantidade"] = max(0, r["quantidade"] + rng.choice([-40, -15, 10, 25, 60]))
    for r in rng.sample(after, 3):
        r["preco_unitario"] = round(r["preco_unitario"] * 1.1, 2)
    after[4]["categoria"] = "Escritório"
    # remoções e inclusões
    removed = {("F02", "SKU-0003"), ("F03", "SKU-0011")}
    after = [r for r in after if (r["filial"], r["sku"]) not in removed]
    after.append({"filial": "F01", "sku": "SKU-0013", "produto": "Marca-texto", "categoria": "Papelaria",
                  "quantidade": 120, "preco_unitario": 4.9, "atualizado_em": "2026-02-28"})
    after.append({"filial": "F03", "sku": "SKU-0014", "produto": "Webcam HD", "categoria": "Informática",
                  "quantidade": 15, "preco_unitario": 189.9, "atualizado_em": "2026-02-28"})
    return after


def write_xlsx(rows: list[dict], path: Path, sheet: str = "Estoque") -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(COLUMNS)
    for r in rows:
        ws.append([r[c] for c in COLUMNS])
    wb.save(path)


def write_csv(rows: list[dict], path: Path) -> None:
    with path.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=COLUMNS, delimiter=";")
        w.writeheader()
        w.writerows(rows)


def main(out_dir: str | Path = Path(__file__).parent / "data") -> Path:
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    rng = random.Random(42)
    before = build_before(rng)
    after = build_after(before, rng)
    write_xlsx(before, out / "estoque_antes.xlsx")
    write_xlsx(after, out / "estoque_depois.xlsx")
    write_csv(after, out / "estoque_depois.csv")
    print(f"Planilhas sintéticas geradas em {out.resolve()}")
    return out


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else Path(__file__).parent / "data")

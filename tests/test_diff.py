import pytest

from excel_evidence_kit import DuplicateKeyError, Table, compare_tables, load_table
from excel_evidence_kit.diff import normalize, values_equal


def table(columns, *rows):
    return Table(columns=columns, rows=[dict(zip(columns, r)) for r in rows])


def test_added_removed_changed():
    a = table(["id", "nome", "valor"], (1, "A", 10), (2, "B", 20), (3, "C", 30))
    b = table(["id", "nome", "valor"], (1, "A", 10), (2, "B", 25), (4, "D", 40))
    r = compare_tables(a, b, "id")
    assert r.unchanged_count == 1
    assert [row["id"] for row in r.added] == [4]
    assert [row["id"] for row in r.removed] == [3]
    assert len(r.changed) == 1
    ch = r.changed[0].changes[0]
    assert (ch.column, ch.before, ch.after, ch.delta) == ("valor", 20, 25, 5)
    assert r.has_differences


def test_identical_tables_have_no_differences():
    a = table(["id", "v"], (1, "x"), (2, "y"))
    r = compare_tables(a, a, ["id"])
    assert not r.has_differences
    assert r.unchanged_count == 2


def test_composite_key():
    a = table(["filial", "sku", "qtd"], ("F1", "S1", 1), ("F2", "S1", 2))
    b = table(["filial", "sku", "qtd"], ("F1", "S1", 1), ("F2", "S1", 3))
    r = compare_tables(a, b, ["filial", "sku"])
    assert len(r.changed) == 1
    assert r.changed[0].key == ("F2", "S1")


def test_tolerance():
    a = table(["id", "preco"], (1, 10.00), (2, 5.0))
    b = table(["id", "preco"], (1, 10.004), (2, 5.5))
    assert len(compare_tables(a, b, "id").changed) == 2
    r = compare_tables(a, b, "id", tolerance=0.01)
    assert [rc.key for rc in r.changed] == [("2",)]


def test_ignore_columns():
    a = table(["id", "v", "ts"], (1, "x", "2026-01-01"))
    b = table(["id", "v", "ts"], (1, "x", "2026-02-01"))
    assert compare_tables(a, b, "id").changed
    assert not compare_tables(a, b, "id", ignore_columns=["ts"]).has_differences


def test_columns_only_on_one_side():
    a = table(["id", "v", "velha"], (1, "x", 1))
    b = table(["id", "v", "nova"], (1, "x", 2))
    r = compare_tables(a, b, "id")
    assert r.columns_only_left == ["velha"]
    assert r.columns_only_right == ["nova"]
    assert r.columns == ["v"]
    assert r.has_differences


def test_duplicate_key_raises():
    a = table(["id", "v"], (1, "x"), (1, "y"))
    with pytest.raises(DuplicateKeyError):
        compare_tables(a, a, "id")


def test_missing_key_column_raises():
    a = table(["id", "v"], (1, "x"))
    b = table(["codigo", "v"], (1, "x"))
    with pytest.raises(KeyError):
        compare_tables(a, b, "id")


def test_type_normalization_between_csv_and_xlsx_values():
    assert values_equal(1, "1")
    assert values_equal(1.5, "1,5")
    assert values_equal(None, "")
    assert values_equal("  texto ", "texto")
    assert not values_equal("a", "b")
    assert normalize("  ") is None
    # chave "1" (texto) casa com 1 (número)
    a = table(["id", "v"], ("1", "x"))
    b = table(["id", "v"], (1, "x"))
    assert not compare_tables(a, b, "id").has_differences


@pytest.mark.parametrize("texto, numero", [
    ("1.234,56", 1234.56),
    ("-12.345.678,9", -12345678.9),
    (" 1.000,00 ", 1000.0),
    ("1,234.56", 1234.56),
    ("1,234,567.5", 1234567.5),
])
def test_numbers_with_thousands_separator(texto, numero):
    assert values_equal(texto, numero)
    assert normalize(texto) == pytest.approx(numero)


@pytest.mark.parametrize("texto", ["1.23,4", "12.34,5", "1,23.4", "1.234.5,6"])
def test_malformed_thousands_stay_text(texto):
    # agrupamento fora do padrão de 3 dígitos não vira número (evita falso "igual")
    assert isinstance(normalize(texto), str)


def test_ambiguous_without_both_separators_keeps_previous_rule():
    assert normalize("1.234") == pytest.approx(1.234)
    assert normalize("1,5") == pytest.approx(1.5)


def test_thousands_separator_does_not_create_false_change():
    a = table(["id", "valor"], ("1", "1.234,56"))
    b = table(["id", "valor"], ("1", 1234.56))
    assert not compare_tables(a, b, "id").has_differences
    c = table(["id", "valor"], ("1", 1234.57))
    assert compare_tables(a, c, "id").cell_change_count == 1


def test_load_csv_semicolon_and_xlsx(make_csv, make_xlsx):
    c = make_csv("a.csv", "id;nome;valor;codigo\n1;Ana;10,5;0012\n2;Bia;20;0013\n")
    x = make_xlsx("b.xlsx", [["id", "nome", "valor", "codigo"], [1, "Ana", 10.5, "0012"], [2, "Bia", 21, "0013"]])
    ta, tb = load_table(c), load_table(x)
    assert ta.columns == ["id", "nome", "valor", "codigo"]
    assert ta.rows[0]["codigo"] == "0012"  # zero à esquerda preservado
    assert ta.meta.row_count == 2 and len(ta.meta.sha256) == 64
    assert tb.meta.sheet == "Dados"
    r = compare_tables(ta, tb, "id")
    assert [(rc.key, [c.column for c in rc.changes]) for rc in r.changed] == [(("2",), ["valor"])]


def test_load_unsupported_extension(tmp_path):
    p = tmp_path / "x.txt"
    p.write_text("a")
    with pytest.raises(ValueError):
        load_table(p)

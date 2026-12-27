"""Arquivo .xlsx inválido ou aba inexistente: erro claro (código 2), nunca traceback."""

import zipfile

import pytest

from excel_evidence_kit.cli import main
from excel_evidence_kit.reader import load_table

ROWS = [["id", "qtd"], [1, 10], [2, 20]]


def test_csv_renomeado_para_xlsx(tmp_path):
    falso = tmp_path / "falso.xlsx"
    falso.write_text("id;qtd\n1;10\n", encoding="utf-8")
    with pytest.raises(ValueError, match="não é um arquivo Excel válido"):
        load_table(falso)


def test_zip_que_nao_e_planilha(tmp_path):
    falso = tmp_path / "outro.xlsx"
    with zipfile.ZipFile(falso, "w") as z:
        z.writestr("leia-me.txt", "não sou uma planilha")
    with pytest.raises(ValueError, match="não é um arquivo Excel válido"):
        load_table(falso)


def test_xlsx_truncado(make_xlsx, tmp_path):
    bom = make_xlsx("bom.xlsx", ROWS)
    truncado = tmp_path / "truncado.xlsx"
    truncado.write_bytes(bom.read_bytes()[:200])  # download interrompido
    with pytest.raises(ValueError, match="não é um arquivo Excel válido"):
        load_table(truncado)


def test_aba_inexistente_lista_as_abas(make_xlsx):
    x = make_xlsx("a.xlsx", ROWS, sheet="Estoque")
    with pytest.raises(ValueError, match=r"aba 'Vendas' não encontrada \(abas: Estoque\)"):
        load_table(x, sheet="Vendas")


def test_cli_xlsx_invalido_sai_com_codigo_2(make_xlsx, tmp_path, capsys):
    falso = tmp_path / "falso.xlsx"
    falso.write_text("id;qtd\n1;10\n", encoding="utf-8")
    bom = make_xlsx("bom.xlsx", ROWS)
    out = tmp_path / "evidencia.xlsx"

    assert main(["compare", str(falso), str(bom), "-k", "id", "-o", str(out)]) == 2

    err = capsys.readouterr().err
    assert "falso.xlsx: não é um arquivo Excel válido" in err
    assert not out.exists()


def test_aba_existente_continua_funcionando(make_xlsx):
    x = make_xlsx("a.xlsx", ROWS, sheet="Estoque")
    t = load_table(x, sheet="Estoque")
    assert t.meta.sheet == "Estoque"
    assert len(t.rows) == 2

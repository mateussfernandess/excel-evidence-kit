"""A saída (-o) nunca pode sobrescrever um dos arquivos comparados."""

import pytest

from excel_evidence_kit.cli import main
from excel_evidence_kit.reader import sha256_of

ROWS_A = [["id", "qtd"], [1, 10], [2, 20]]
ROWS_B = [["id", "qtd"], [1, 10], [2, 25]]


@pytest.mark.parametrize("lado", ["A", "B"])
def test_saida_igual_a_entrada_e_recusada(make_xlsx, capsys, lado):
    a = make_xlsx("antes.xlsx", ROWS_A)
    b = make_xlsx("depois.xlsx", ROWS_B)
    alvo = a if lado == "A" else b
    hash_antes = sha256_of(alvo)

    assert main(["compare", str(a), str(b), "-k", "id", "-o", str(alvo)]) == 2

    assert sha256_of(alvo) == hash_antes  # arquivo de entrada intacto
    err = capsys.readouterr().err
    assert f"próprio arquivo {lado}" in err


def test_saida_igual_a_entrada_por_outro_caminho(make_xlsx, tmp_path, capsys):
    a = make_xlsx("antes.xlsx", ROWS_A)
    b = make_xlsx("depois.xlsx", ROWS_B)
    (tmp_path / "sub").mkdir()
    outro_caminho = tmp_path / "sub" / ".." / "antes.xlsx"
    hash_antes = sha256_of(a)

    assert main(["compare", str(a), str(b), "-k", "id", "-o", str(outro_caminho)]) == 2
    assert sha256_of(a) == hash_antes


def test_saida_nova_continua_funcionando(make_xlsx, tmp_path):
    a = make_xlsx("antes.xlsx", ROWS_A)
    b = make_xlsx("depois.xlsx", ROWS_B)
    out = tmp_path / "evidencia.xlsx"

    assert main(["compare", str(a), str(b), "-k", "id", "-o", str(out)]) == 0
    assert out.exists()

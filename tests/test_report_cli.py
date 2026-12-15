import sys
from pathlib import Path

from openpyxl import load_workbook

from excel_evidence_kit import compare
from excel_evidence_kit.cli import main
from excel_evidence_kit.diff import compare_tables
from excel_evidence_kit.reader import Table
from excel_evidence_kit.report import write_evidence

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "examples"))
import generate_samples  # noqa: E402

EXPECTED_SHEETS = ["Resumo", "Adicionadas", "Removidas", "Alteradas", "Detalhe_Celulas", "Metadados"]


def test_evidence_workbook_structure(make_xlsx, make_csv, tmp_path):
    a = make_xlsx("a.xlsx", [["id", "nome", "valor"], [1, "A", 10], [2, "B", 20], [3, "C", 30]])
    b = make_csv("b.csv", "id,nome,valor\n1,A,10\n2,B,25\n4,=1+1,40\n")
    out = tmp_path / "ev.xlsx"
    result = compare(a, b, "id", out)
    assert result.has_differences
    wb = load_workbook(out)
    assert wb.sheetnames == EXPECTED_SHEETS

    resumo = {r[0]: r[1] for r in wb["Resumo"].iter_rows(values_only=True) if r[0]}
    assert resumo["Status"] == "COM DIFERENÇAS"
    assert resumo["Linhas adicionadas (só em B)"] == 1
    assert resumo["Linhas removidas (só em A)"] == 1
    assert resumo["Linhas alteradas"] == 1
    assert len(wb["Resumo"].conditional_formatting) >= 1

    alt = wb["Alteradas"]
    assert [c.value for c in alt[1]] == ["id", "nome", "valor"]
    cell = alt["C2"]
    assert cell.value == 25
    assert cell.fill.fgColor.rgb.endswith("FFEB9C")
    assert "Antes: 20" in cell.comment.text

    det = list(wb["Detalhe_Celulas"].iter_rows(values_only=True))
    assert det[1] == ("2", "valor", 20, 25, 5, 0.25)
    assert len(wb["Detalhe_Celulas"].conditional_formatting) >= 2

    # valor que parece fórmula é gravado como texto, não como fórmula
    add = wb["Adicionadas"]
    assert add["B2"].value == "=1+1" and add["B2"].data_type == "s"

    meta = {r[0]: r[1:] for r in wb["Metadados"].iter_rows(values_only=True) if r[0]}
    assert meta["Nome"] == ("a.xlsx", "b.csv")
    assert len(meta["SHA-256"][0]) == 64


def test_no_differences_status(make_xlsx, tmp_path):
    a = make_xlsx("a.xlsx", [["id", "v"], [1, "x"]])
    out = tmp_path / "ev.xlsx"
    assert not compare(a, a, ["id"], out).has_differences
    resumo = {r[0]: r[1] for r in load_workbook(out)["Resumo"].iter_rows(values_only=True) if r[0]}
    assert resumo["Status"] == "SEM DIFERENÇAS"


def test_cli_end_to_end_with_samples(tmp_path, capsys):
    data = generate_samples.main(tmp_path / "data")
    out = tmp_path / "evidencia.xlsx"
    code = main([
        "compare", str(data / "estoque_antes.xlsx"), str(data / "estoque_depois.csv"),
        "--key", "filial,sku", "--tolerance", "0.01", "--ignore", "atualizado_em", "-o", str(out),
    ])
    assert code == 0
    assert out.exists()
    stdout = capsys.readouterr().out
    assert "Adicionadas (B):    2" in stdout
    assert "Removidas (A):      2" in stdout
    # sem --ignore, a coluna de data altera todas as linhas; com --fail-on-diff o código é 1
    code = main(["compare", str(data / "estoque_antes.xlsx"), str(data / "estoque_depois.xlsx"),
                 "-k", "filial", "-k", "sku", "-o", str(out), "--fail-on-diff"])
    assert code == 1


def test_cli_errors_return_2(make_xlsx, tmp_path, capsys):
    a = make_xlsx("a.xlsx", [["id", "v"], [1, "x"]])
    assert main(["compare", str(a), str(a), "-k", "nao_existe", "-o", str(tmp_path / "o.xlsx")]) == 2
    assert main(["compare", str(a), str(tmp_path / "x.xlsx"), "-k", "id"]) == 2
    assert "erro:" in capsys.readouterr().err


def test_control_characters_do_not_break_evidence(tmp_path):
    # Antes, "\x0b" (comum em exportações de sistemas) derrubava o openpyxl com IllegalCharacterError.
    a = Table(["id", "obs"], [{"id": "1", "obs": "ok"}, {"id": "2", "obs": "x"}])
    b = Table(["id", "obs"], [{"id": "1", "obs": "linha\x0bquebrada"}, {"id": "3\x00", "obs": "y"}])
    out = write_evidence(compare_tables(a, b, "id"), tmp_path / "ev.xlsx")
    wb = load_workbook(out)
    assert wb["Alteradas"]["B2"].value == "linha\\x0bquebrada"
    assert wb["Adicionadas"]["A2"].value == "3\\x00"
    det = list(wb["Detalhe_Celulas"].iter_rows(values_only=True))
    assert det[1][3] == "linha\\x0bquebrada"


def test_cli_unwritable_output_returns_2(make_xlsx, tmp_path, capsys):
    a = make_xlsx("a.xlsx", [["id", "v"], [1, "x"]])
    pasta = tmp_path / "saida.xlsx"
    pasta.mkdir()  # caminho de saída é uma pasta: gravação falha com OSError
    assert main(["compare", str(a), str(a), "-k", "id", "-o", str(pasta)]) == 2
    err = capsys.readouterr().err
    assert "não foi possível gravar" in err and "Traceback" not in err

# 📊 excel-evidence-kit

> Compare duas planilhas (antes/depois, origem/destino) e gere **um workbook Excel de evidência** pronto para anexar em auditoria, homologação ou conciliação.

![Python](https://img.shields.io/badge/python-3.10%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)

Quem já precisou provar "o que mudou entre a planilha de ontem e a de hoje" sabe: `PROCV` em cima de `PROCV`, cores pintadas à mão e nenhum registro de **quais arquivos** foram comparados. O **excel-evidence-kit** faz isso em um comando e entrega um `.xlsx` com:

| Aba | Conteúdo |
|---|---|
| **Resumo** | Status (com/sem diferenças), chave usada, tolerância, colunas ignoradas e contagens com formatação condicional |
| **Adicionadas** | Linhas que só existem no arquivo B (verde) |
| **Removidas** | Linhas que só existem no arquivo A (vermelho) |
| **Alteradas** | Linhas com mudança, com as células alteradas destacadas e comentário `Antes/Depois` |
| **Detalhe_Celulas** | Uma linha por célula alterada: chave, coluna, antes, depois, delta e delta % (escala de cores) |
| **Metadados** | Nome, caminho, aba, tamanho, **SHA-256**, data de modificação, linhas e colunas de cada arquivo |

---

## ✨ Funcionalidades

- 📥 Entrada em **`.xlsx` / `.xlsm`** (escolha da aba) e **`.csv`** (detecta `,` `;` `\t` `|`, UTF-8 com ou sem BOM)
- 🔑 **Chave simples ou composta** (`--key filial,sku`)
- 🎯 **Tolerância numérica** para ignorar ruído de arredondamento (`--tolerance 0.01`)
- 🙈 **Ignorar colunas** voláteis, como datas de atualização (`--ignore atualizado_em`)
- 🔄 Normalização entre formatos: `1` = `"1"`, `"1,5"` = `1.5`, `"1.234,56"` = `"1,234.56"` = `1234.56`, vazio = `None`, espaços nas bordas ignorados
- 🧾 **Hash SHA-256** dos arquivos de entrada para rastreabilidade
- 🛡️ Textos que começam com `=` são gravados como texto (a evidência nunca executa fórmulas vindas dos dados)
- 🚦 `--fail-on-diff` devolve código de saída `1` quando há diferenças (útil em pipelines/CI)
- 🐍 API Python além da CLI

---

## 🏗️ Arquitetura

```mermaid
flowchart LR
    A[(Arquivo A<br/>antes/origem<br/>.xlsx/.csv)] --> R[reader.py<br/>load_table + SHA-256]
    B[(Arquivo B<br/>depois/destino<br/>.xlsx/.csv)] --> R
    R -->|Table + FileMeta| D[diff.py<br/>compare_tables<br/>chave composta · tolerância · ignorar]
    D -->|DiffResult| W[report.py<br/>write_evidence · openpyxl]
    W --> E[[evidencia.xlsx<br/>Resumo · Adicionadas · Removidas<br/>Alteradas · Detalhe_Celulas · Metadados]]
    CLI[cli.py<br/>excel-evidence compare] -.orquestra.-> R
    CLI -.-> D
    CLI -.-> W
```

1. **`reader`** lê a primeira linha não vazia como cabeçalho, trata cabeçalhos duplicados/vazios e calcula metadados (SHA-256, tamanho, data).
2. **`diff`** indexa as linhas pela chave (erro claro se a chave tiver duplicidade), separa adicionadas/removidas e compara célula a célula as colunas em comum.
3. **`report`** monta o workbook com estilos, comentários e regras de formatação condicional nativas do Excel.

---

## 🚀 Como rodar (passo a passo)

### 1. Clonar e criar o ambiente virtual

```bash
git clone https://github.com/mateussfernandess/excel-evidence-kit.git
cd excel-evidence-kit
python -m venv .venv
```

Ative o ambiente:

```bash
# Windows (PowerShell)
.venv\Scripts\Activate.ps1
# Linux / macOS
source .venv/bin/activate
```

### 2. Instalar o pacote

```bash
pip install -e ".[dev]"
```

### 3. Gerar as planilhas de exemplo (dados 100% sintéticos)

```bash
python examples/generate_samples.py
```

Cria em `examples/data/` um estoque fictício de 3 filiais × 12 itens: `estoque_antes.xlsx`, `estoque_depois.xlsx` e `estoque_depois.csv` (separador `;`). O "depois" tem inclusões, exclusões, alterações reais, ruído de centavos e uma coluna de data que muda em todas as linhas.

### 4. Comparar

```bash
excel-evidence compare examples/data/estoque_antes.xlsx examples/data/estoque_depois.csv \
  --key filial,sku --tolerance 0.01 --ignore atualizado_em -o evidencia.xlsx
```

Saída:

```text
Linhas iguais:      26
Adicionadas (B):    2
Removidas (A):      2
Alteradas:          8 (9 célula(s))
Evidência gerada:   evidencia.xlsx
```

> 💡 Rode sem `--tolerance` e sem `--ignore` para ver o efeito: o ruído de centavos e a coluna de data passam a aparecer como alterações.

### 5. Rodar os testes

```bash
pytest -q
```

---

## 🧰 Referência da CLI

```text
excel-evidence compare FILE_A FILE_B --key COL [opções]

  -k, --key COL        coluna chave (repita ou use vírgula para chave composta)  [obrigatório]
  -o, --output PATH    workbook de saída (padrão: evidencia.xlsx)
  -t, --tolerance N    diferença numérica absoluta tolerada (padrão: 0)
  -i, --ignore COL     coluna a ignorar (repita ou use vírgula)
  --sheet-a NOME       aba do arquivo A (padrão: primeira)
  --sheet-b NOME       aba do arquivo B (padrão: primeira)
  --fail-on-diff       sai com código 1 se houver diferenças
```

Códigos de saída: `0` sucesso · `1` diferenças encontradas (com `--fail-on-diff`) · `2` erro (arquivo inexistente, coluna chave ausente, chave duplicada, formato não suportado).

Também funciona como módulo: `python -m excel_evidence_kit compare ...`

## 🐍 Uso como biblioteca

```python
from excel_evidence_kit import compare, load_table, compare_tables, write_evidence

# atalho
result = compare("antes.xlsx", "depois.csv", keys=["filial", "sku"],
                 output="evidencia.xlsx", tolerance=0.01, ignore_columns=["atualizado_em"])
print(result.has_differences, len(result.added), result.cell_change_count)

# passo a passo
a = load_table("antes.xlsx", sheet="Estoque")
b = load_table("depois.xlsx")
result = compare_tables(a, b, "sku")
for row in result.changed:
    for cell in row.changes:
        print(row.key, cell.column, cell.before, "->", cell.after, cell.delta)
write_evidence(result, "evidencia.xlsx")
```

---

## 📁 Estrutura de pastas

```text
excel-evidence-kit/
├── src/excel_evidence_kit/
│   ├── __init__.py          # API pública + atalho compare()
│   ├── __main__.py          # python -m excel_evidence_kit
│   ├── cli.py               # CLI (argparse)
│   ├── reader.py            # leitura xlsx/csv + metadados/SHA-256
│   ├── diff.py              # motor de comparação
│   └── report.py            # geração do workbook de evidência
├── examples/
│   ├── generate_samples.py  # gera planilhas sintéticas
│   └── data/                # planilhas de exemplo geradas
├── tests/                   # pytest (motor, leitura, workbook e CLI)
├── pyproject.toml
├── LICENSE
└── README.md
```

---

## ⚠️ Limitações conhecidas

- Arquivos são carregados inteiros em memória (ok para dezenas/centenas de milhares de linhas, não para milhões).
- Fórmulas são lidas pelo **valor em cache** (`data_only`): planilhas geradas por script e nunca abertas no Excel podem vir sem valor.
- A comparação é por posição de nome de coluna; colunas renomeadas aparecem como "só em A" / "só em B".
- Códigos numéricos com zero à esquerda (`"0012"` vs `12`) são considerados iguais na normalização.
- Texto com um só separador é ambíguo: `"1.234"` é lido como 1,234 (ponto decimal) e `"1,234"` como 1,234 (vírgula decimal). Só com milhar **e** decimal (`"1.234,56"`, `"1,234.56"`) o milhar é reconhecido.
- `.xls` (formato antigo) não é suportado — converta para `.xlsx`.

## 🗺️ Próximos passos

- [ ] Mapeamento de colunas renomeadas (`--map nome_antigo=nome_novo`)
- [ ] Tolerância relativa (%) e por coluna
- [ ] Relatório HTML/Markdown resumido além do `.xlsx`
- [ ] Leitura em streaming / backend opcional com pandas ou polars para arquivos grandes
- [ ] Comparar todas as abas de dois workbooks de uma vez
- [ ] Assinatura do workbook de evidência (hash do próprio relatório)
- [ ] CI com GitHub Actions (pytest em Linux e Windows)
- [ ] Publicação no PyPI

## 📄 Licença

[MIT](LICENSE) © 2026 Mateus Fernandes

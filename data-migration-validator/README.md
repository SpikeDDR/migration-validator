# Validador de Migração de Dados

Sistema web para validação automática de migração de dados entre planilhas Excel ou CSV.
Compara dois arquivos linha a linha, identifica divergências e gera um relatório Excel formatado.

[![Streamlit App](https://static.streamlit.io/badges/streamlit_badge_black_white.svg)](https://spikeddr-data-migration-validator.streamlit.app)
[![Python 3.11](https://img.shields.io/badge/python-3.11-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

---

## Funcionalidades

| Funcionalidade | Detalhe |
|---|---|
| Upload flexível | Excel (.xlsx, .xls) e CSV com detecção automática de encoding |
| Chave única | Seleção interativa da coluna-chave |
| Comparação inteligente | Coluna por coluna com normalização e fast paths vetorizados |
| Dashboard | Métricas em tempo real: total, válidos, divergentes, breakdown por coluna |
| Destaque visual | Verde (TRUE) / Vermelho (FALSE) no Excel gerado |
| Exportação Excel | 3 abas: Resumo, Validação Completa, Divergências — com autofilter e largura automática |
| Configurável | Case, acentos, espaços, casas decimais, tolerância de tempo |

---

## Pré-requisitos

| Requisito | Versão mínima |
|---|---|
| Python | 3.9 |
| pip | qualquer |

---

## Executar localmente

```bash
# 1. Clone o repositório
git clone https://github.com/SpikeDDR/data-migration-validator.git
cd data-migration-validator

# 2. Crie e ative um ambiente virtual
python -m venv .venv

# Windows
.venv\Scripts\activate

# macOS / Linux
source .venv/bin/activate

# 3. Instale as dependências
pip install -r requirements.txt

# 4. Inicie a aplicação
streamlit run app.py
```

O navegador abrirá automaticamente em `http://localhost:8501`.

---

## Deploy no Streamlit Cloud

### Passo a passo

1. Acesse [share.streamlit.io](https://share.streamlit.io) e faça login com GitHub.
2. Clique em **"New app"**.
3. Selecione o repositório `SpikeDDR/data-migration-validator`.
4. Branch: `main` — Entry point: `app.py`.
5. Clique em **"Deploy!"**.

O deploy leva cerca de 2–3 minutos. A URL pública será:

```
https://spikeddr-data-migration-validator.streamlit.app
```

### Atualizar o deploy

Qualquer `git push` para a branch `main` dispara um re-deploy automático.

---

## Estrutura do projeto

```
data-migration-validator/
├── app.py                      # Aplicação Streamlit principal
├── requirements.txt            # Dependências Python
├── runtime.txt                 # Versão do Python para Streamlit Cloud
├── .streamlit/
│   └── config.toml             # Tema e configurações do Streamlit
├── services/
│   ├── file_reader.py          # Leitura de Excel / CSV
│   ├── validator.py            # Motor de comparação coluna a coluna
│   └── exporter.py             # Geração do relatório Excel
├── utils/
│   ├── date_utils.py           # Parsing e comparação de datas (14+ formatos)
│   ├── text_utils.py           # Normalização de strings
│   └── logger.py               # Configuração de logging
└── tests/
    ├── generate_test_data.py   # Gerador de planilhas de teste com divergências
    └── benchmark.py            # Benchmark de desempenho
```

---

## Estrutura do Excel gerado

| Aba | Conteúdo |
|---|---|
| **Resumo** | Data/hora, total de registros, válidos, divergentes, percentuais, colunas comparadas |
| **Validacao Completa** | Todas as linhas com `<col>_Sistema`, `<col>_Origem`, `Check_<col>` |
| **Divergencias** | Somente linhas com ao menos um campo `FALSE` |

---

## Regras de comparação

| Tipo de dado | Comportamento |
|---|---|
| Nulo × Nulo | TRUE |
| Nulo × Valor | FALSE |
| Datas | `01/01/2025` = `2025-01-01` = `01-01-2025` (14+ formatos suportados) |
| Datetime | Tolerância em segundos configurável |
| Números | Arredondados às casas decimais configuradas |
| Texto | Normalização de case, acentos e espaços conforme configuração |

---

## Gerar dados de teste

```bash
# Gera origem_500rows.xlsx e sistema_500rows.xlsx em tests/data/
python tests/generate_test_data.py

# Volume personalizado
python tests/generate_test_data.py --rows 5000 --out-dir tests/data
```

## Executar benchmark

```bash
# 10 000 linhas por padrão
python tests/benchmark.py

# Volume customizado
python tests/benchmark.py --rows 50000
```

Exemplo de saída:

```
=======================================================
  Benchmark — 10,000 rows
=======================================================
  Data generation   : 1.23 s
  Validation        : 0.84 s
    Rows processed  : 10,000
    Divergences     : 942 (9.4 %)
  Export (full)     : 3.11 s  (2847 KB)
  Export (diverg.)  : 0.38 s  (312 KB)
-------------------------------------------------------
  TOTAL             : 5.56 s
  Throughput        : 11,904 rows/s (validation only)
=======================================================
```

---

## Configuração avançada

### `.streamlit/config.toml`

```toml
[server]
maxUploadSize = 200          # Tamanho máximo de upload em MB

[theme]
base = "dark"
primaryColor = "#CBA6F7"
backgroundColor = "#1E1E2E"
secondaryBackgroundColor = "#313244"
textColor = "#CDD6F4"
```

### Opções de normalização (sidebar)

| Opção | Padrão | Descrição |
|---|---|---|
| Ignorar maiúsculas/minúsculas | Sim | `"abc" == "ABC"` |
| Ignorar acentos | Sim | `"café" == "cafe"` |
| Ignorar espaços extras | Sim | `"João  Silva" == "João Silva"` |
| Tolerância decimal | 2 | Casas decimais para arredondamento |
| Tolerância de tempo | 0 s | Diferença máxima aceita em datas com hora |

---

## Resolução de problemas

**Arquivo não carrega**
Verifique se a extensão é `.xlsx`, `.xls` ou `.csv`. CSVs devem usar vírgula como separador; se usar ponto-e-vírgula, converta antes.

**Nenhuma coluna em comum**
Os nomes das colunas são comparados exatamente (case-sensitive). Verifique se coincidem nos dois arquivos.

**Chave única com duplicatas**
O validador usa `inner join` na chave — duplicatas na chave produzem produto cartesiano. Garanta unicidade nos dois arquivos.

**Limite de upload excedido**
Aumente `maxUploadSize` em `.streamlit/config.toml`. No Streamlit Cloud, o máximo é 200 MB.

**Deploy falha no Streamlit Cloud**
Confirme que `runtime.txt` contém `python-3.11` e que todos os pacotes em `requirements.txt` são compatíveis com Python 3.11.

---

## Dependências

| Pacote | Versão mínima | Uso |
|---|---|---|
| `streamlit` | >= 1.35.0 | Interface web |
| `pandas` | >= 2.1.0 | Manipulação de DataFrames |
| `openpyxl` | >= 3.1.2 | Leitura/escrita de .xlsx |
| `xlrd` | >= 2.0.1 | Suporte a .xls legados |

---

## Atualizar dependências

```bash
pip install --upgrade streamlit pandas openpyxl xlrd
pip freeze | grep -E "streamlit|pandas|openpyxl|xlrd" > requirements.txt
```

---

## Licença

MIT — use livremente para projetos internos e comerciais.

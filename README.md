# ERP de Obras — gestão orientada ao escopo contratado

Sistema de gestão de obras para empreiteiras e construtoras, construído em torno de uma ideia central: **tudo é filtrado pelo escopo efetivamente contratado**. O que está fora do contrato não entra em compras, custos nem no dashboard — atacando o descontrole clássico de obra.

Projeto real do negócio ERIGE, publicado aqui com **dados de exemplo fictícios**.

## O problema

Empreiteiras pequenas e médias controlam obra em planilhas soltas (ou no caderno): não sabem, em tempo real, quanto do escopo já foi executado, se os custos estão dentro do previsto, nem o que precisa ser comprado com urgência. O resultado é retrabalho, compra emergencial e margem que evapora.

## A solução

Dois formatos do mesmo motor:

### 1. ERP em Excel — gerado por Python

Dois scripts em Python (`openpyxl`) que montam a planilha `.xlsm` inteira **por código**: tabelas estruturadas, fórmulas vivas (`INDEX`/`MATCH`/`SUMIFS`), validações de dados, formatação condicional e gráficos nativos do Excel.

- **`build_erp.py`** — versão completa (camadas 0 a 6): cadastros, escopo contratado, plano executivo, medições, custos e dashboard executivo.
- **`build_erp_simples.py`** — versão enxuta: alimentação por uma única aba (`1_LANCAR`) + cronograma com **gráfico de Gantt** e painel de indicadores.

### 2. ERP Web — `index.html`

Página única (HTML/CSS/JS) com dashboard de gestão: obras e contratos, plano semanal, medições, materiais, compras, diário de obra e um relatório executivo gerado automaticamente a partir dos dados. Usa Chart.js (gráficos), SheetJS (leitura de planilhas) e pdf.js.

## Stack

- **Python** — `openpyxl` (geração de Excel por código)
- **Web** — HTML, CSS e JavaScript (Chart.js, SheetJS, pdf.js)

## Como rodar

Gerar as planilhas (a planilha é criada na mesma pasta do script):

```bash
pip install openpyxl
python build_erp.py            # versão completa
python build_erp_simples.py    # versão simples + Gantt
```

Abrir o ERP web: basta abrir o `index.html` no navegador.

> Todos os dados exibidos são **fictícios**, apenas para demonstração.

---

Feito por **Lucas Thibes** — engenheiro civil.

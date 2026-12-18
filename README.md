# 📊 Dashboard de Vendas em Excel

Dashboard interativo que transforma uma base bruta de **1.500 pedidos (jan–dez/2025)** em indicadores e gráficos para analisar o desempenho comercial e apoiar decisões baseadas em dados.

> Pré-visualização estática: [`docs/dashboard_preview.pdf`](docs/dashboard_preview.pdf)

---

## 🎯 Objetivo

Organizar dados brutos de vendas e apresentá-los de forma visual e clara, respondendo perguntas como:

- Quanto vendemos e quanto lucramos? Qual a margem?
- Como a receita evolui ao longo do ano, e em quais meses a meta foi batida?
- Quais categorias, produtos, regiões e canais mais contribuem para o resultado?
- Quem são os vendedores com melhor desempenho?

## 📁 Estrutura do repositório

```
├── dashboard_vendas.xlsx       # Arquivo final: Dashboard + Calculos + Dados
├── dados/
│   └── vendas_2025.csv         # Base bruta (separador ";", UTF-8)
├── docs/
│   └── dashboard_preview.pdf   # Exportação do dashboard para visualização rápida
├── scripts/
│   └── gerar_dashboard.py      # Script que gera a base e a planilha
└── README.md
```

## 🗂️ Os dados

A base é **fictícia**, gerada pelo script com semente fixa (`SEED = 2025`), portanto é sempre a mesma. Ela simula uma varejista de eletrônicos, informática, móveis e utilidades com vendas nas 5 regiões do Brasil, sazonalidade realista (Fevereiro mais fraco; pico em Novembro com a Black Friday e em Dezembro com o Natal) e descontos de 0% a 15%.

| Coluna | Tipo | Descrição |
|---|---|---|
| Pedido | texto | Identificador do pedido (`PED-00001`) |
| Data | data | Data da venda |
| Mês | fórmula | `=MÊS(Data)` |
| Região / Estado | texto | Sudeste, Sul, Nordeste, Centro-Oeste, Norte / UF |
| Vendedor | texto | 9 vendedores, cada um atuando em uma região |
| Canal | texto | E-commerce, Loja Física, Televendas |
| Categoria / Produto | texto | 5 categorias, 15 produtos |
| Quantidade | número | Unidades vendidas no pedido |
| Preço Unitário | R$ | Preço de tabela |
| Desconto | % | Desconto concedido |
| **Receita** | fórmula | `Quantidade × Preço Unitário × (1 − Desconto)` |
| Custo Unitário | R$ | Custo do produto |
| **Custo Total** | fórmula | `Quantidade × Custo Unitário` |
| **Lucro** | fórmula | `Receita − Custo Total` |

## 🧱 Como a planilha está organizada

| Aba | Função |
|---|---|
| **Dashboard** | Painel visual: filtros, cartões de KPI, 5 gráficos e tabela Top 5 |
| **Calculos** | Tabelas de apoio (por mês, categoria, região, canal, vendedor e produto) calculadas com `SOMASES`/`CONT.SES` |
| **Dados** | Base de pedidos formatada como Tabela do Excel (`tbVendas`) |

**Indicadores (cartões):** Receita total · Lucro · Margem de lucro · Nº de pedidos · Unidades · Ticket médio · % da meta anual · Melhor mês.

**Gráficos:**
1. Receita e lucro por mês, com linha da meta mensal (linha)
2. Receita por canal (rosca)
3. Receita e lucro por categoria (colunas)
4. Receita por região (barras)
5. Ranking de vendedores (barras, ordenado automaticamente)

Mais a tabela **Top 5 produtos por receita**, com barras de dados.

### Interatividade

As células amarelas do topo do Dashboard são editáveis:

- **Região** e **Canal**: listas suspensas (validação de dados). Ao escolher, por exemplo, `Sul` + `E-commerce`, todos os cartões, gráficos e rankings são recalculados.
- **Meta anual (R$)**: valor de exemplo (R$ 6.000.000) usado no cartão “% da meta” e na linha de meta mensal (meta ÷ 12). A meta não é dividida pela região filtrada.

### Técnicas utilizadas

- `SOMASES` / `CONT.SES` com o curinga `"*"` para que a opção “Todas/Todos” some tudo.
- Ranking dinâmico com `MAIOR` + `ÍNDICE`/`CORRESP` (com uma chave de desempate `LIN()/1000000`).
- Formatação condicional (barras de dados), validação de dados, Tabela do Excel e painéis congelados.
- Nenhum valor do dashboard é digitado: tudo é fórmula sobre a aba **Dados**. Se a base mudar, o painel acompanha.

## 💡 Principais insights (cenário sem filtros)

- **Receita de R$ 5,39 mi** e **lucro de R$ 1,51 mi** → margem de **28,1%**, em 1.500 pedidos (ticket médio de R$ 3.594).
- **Novembro** é o melhor mês (R$ 656 mil), puxado pela Black Friday; Fevereiro é o mais fraco.
- **Informática** e **Eletrônicos** respondem por cerca de 3/4 da receita.
- **Sudeste** concentra cerca de 40% das vendas; **E-commerce** é o principal canal (58%).
- O **Notebook Pro 14** é o produto de maior receita.

## ▶️ Como reproduzir

**Só usar o dashboard:** baixe `dashboard_vendas.xlsx` e abra no Microsoft Excel (2010 ou superior). Use os filtros amarelos no topo.

**Gerar tudo do zero:**

```bash
git clone <url-deste-repositorio>
cd <pasta-do-repositorio>
pip install openpyxl
python scripts/gerar_dashboard.py
```

O script recria `dados/vendas_2025.csv` e `dashboard_vendas.xlsx`. Na primeira abertura, o Excel calcula as fórmulas automaticamente (se não calcular, pressione `Ctrl+Alt+F9`).

Para ajustar o cenário, edite as constantes no início do script: `N_PEDIDOS`, `SEED`, `PRODUTOS` (preços e custos), `REGIOES`, `CANAIS`, `SAZONAL` e `DESCONTOS`.

## 🛠️ Ferramentas

- Microsoft Excel
- Python 3 + [openpyxl](https://openpyxl.readthedocs.io/) (geração da base e da planilha)

---

*Projeto desenvolvido como entrega de desafio de criação de dashboard de vendas. Os dados são fictícios.*

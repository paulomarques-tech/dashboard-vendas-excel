"""
Gera a base de vendas (dados fictícios) e o arquivo dashboard_vendas.xlsx.

Uso:
    pip install openpyxl
    python scripts/gerar_dashboard.py

Saídas (na raiz do repositório):
    dados/vendas_2025.csv     -> base bruta em CSV
    dashboard_vendas.xlsx     -> planilha com abas Dashboard, Calculos e Dados
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

RAIZ = Path(__file__).resolve().parent.parent
SEED = 2025
N_PEDIDOS = 1500

# ---------------------------------------------------------------- dados
REGIOES = {
    "Sudeste": (["SP", "RJ", "MG", "ES"], 0.42),
    "Sul": (["PR", "SC", "RS"], 0.18),
    "Nordeste": (["BA", "PE", "CE", "MA"], 0.20),
    "Centro-Oeste": (["DF", "GO", "MT", "MS"], 0.11),
    "Norte": (["AM", "PA", "TO"], 0.09),
}
VENDEDORES = {
    "Sudeste": ["Ana Souza", "Bruno Lima", "Carla Mendes"],
    "Sul": ["Diego Rocha", "Elisa Prado"],
    "Nordeste": ["Felipe Araújo", "Gabriela Nunes"],
    "Centro-Oeste": ["Henrique Alves"],
    "Norte": ["Isabela Costa"],
}
CANAIS = [("E-commerce", 0.55), ("Loja Física", 0.30), ("Televendas", 0.15)]
# categoria -> [(produto, preço unitário, custo unitário, qtd máx)]
PRODUTOS = {
    "Informática": [("Notebook Pro 14", 5899.0, 4300.0, 3), ("Monitor 27\"", 1499.0, 980.0, 4),
                    ("Teclado Mecânico", 389.0, 210.0, 6)],
    "Eletrônicos": [("Smartphone X", 3299.0, 2350.0, 3), ("Fone Bluetooth", 299.0, 140.0, 8),
                    ("Smart TV 55\"", 3599.0, 2700.0, 2)],
    "Eletrodomésticos": [("Geladeira Frost Free", 4199.0, 3150.0, 2), ("Micro-ondas 30L", 749.0, 520.0, 3),
                         ("Air Fryer 5L", 459.0, 270.0, 5)],
    "Móveis": [("Cadeira Ergonômica", 1290.0, 760.0, 4), ("Mesa de Escritório", 899.0, 540.0, 3),
               ("Estante Modular", 649.0, 380.0, 3)],
    "Acessórios": [("Mochila Notebook", 219.0, 95.0, 8), ("Carregador Turbo", 129.0, 48.0, 10),
                   ("Mouse sem Fio", 149.0, 62.0, 10)],
}
PESO_CATEGORIA = {"Informática": 0.26, "Eletrônicos": 0.27, "Eletrodomésticos": 0.17,
                  "Móveis": 0.12, "Acessórios": 0.18}
# sazonalidade: peso relativo de pedidos por mês (Black Friday e Natal em destaque)
SAZONAL = [0.85, 0.75, 0.90, 0.88, 0.95, 0.92, 1.00, 0.97, 0.93, 1.02, 1.45, 1.60]
DESCONTOS = [(0.00, 0.45), (0.05, 0.30), (0.10, 0.17), (0.15, 0.08)]


def escolher(pares):
    itens, pesos = zip(*pares)
    return random.choices(itens, weights=pesos, k=1)[0]


def gerar_registros():
    random.seed(SEED)
    dias = []
    d = date(2025, 1, 1)
    while d.year == 2025:
        dias.append(d)
        d += timedelta(days=1)
    pesos_dia = [SAZONAL[x.month - 1] * (0.8 if x.weekday() == 6 else 1.0) for x in dias]
    datas = sorted(random.choices(dias, weights=pesos_dia, k=N_PEDIDOS))

    regs = []
    for i, dt in enumerate(datas, start=1):
        regiao = escolher([(r, v[1]) for r, v in REGIOES.items()])
        estado = random.choice(REGIOES[regiao][0])
        vendedor = random.choice(VENDEDORES[regiao])
        canal = escolher(CANAIS)
        categoria = escolher(list(PESO_CATEGORIA.items()))
        produto, preco, custo, qmax = random.choice(PRODUTOS[categoria])
        qtd = random.randint(1, qmax)
        desconto = escolher(DESCONTOS)
        if dt.month == 11 and random.random() < 0.5:  # Black Friday
            desconto = max(desconto, 0.10)
        regs.append([f"PED-{i:05d}", dt, regiao, estado, vendedor, canal,
                     categoria, produto, qtd, preco, desconto, custo])
    return regs


# ---------------------------------------------------------------- estilos
FONTE = "Arial"
AZUL_ESCURO = "1F3864"
AZUL = "2F5597"
CINZA_FUNDO = "F2F4F8"
BRANCO = "FFFFFF"
SERIE = ["2F5597", "ED7D31", "70AD47", "FFC000", "5B9BD5", "A5A5A5"]

fino = Side(style="thin", color="D9D9D9")
borda = Border(left=fino, right=fino, top=fino, bottom=fino)


def f(size=10, bold=False, color="000000", italic=False):
    return Font(name=FONTE, size=size, bold=bold, color=color, italic=italic)


def fill(cor):
    return PatternFill("solid", start_color=cor, end_color=cor)


def cabecalho(ws, linha, col_ini, titulos):
    for j, t in enumerate(titulos):
        c = ws.cell(row=linha, column=col_ini + j, value=t)
        c.font = f(10, True, BRANCO)
        c.fill = fill(AZUL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = borda


FMT_BRL = '"R$" #,##0;-"R$" #,##0;"-"'
FMT_BRL2 = '"R$" #,##0.00;-"R$" #,##0.00;"-"'
FMT_INT = '#,##0;-#,##0;"-"'
FMT_PCT = '0.0%;-0.0%;"-"'


def estilo_graf(ch, titulo):
    ch.title = titulo
    ch.roundedCorners = False
    ch.style = 10
    if ch.legend is not None:
        ch.legend.overlay = False
        ch.legend.position = "b"


def grade_suave(ch):
    """Linhas de grade cinza-claro no eixo de valores."""
    from openpyxl.chart.axis import ChartLines
    from openpyxl.chart.shapes import GraphicalProperties
    gl = ChartLines()
    gl.spPr = GraphicalProperties()
    gl.spPr.line.solidFill = "D9D9D9"
    ch.y_axis.majorGridlines = gl


def barras_com_rotulo(ch):
    """Barras horizontais: oculta o eixo de valores e mostra o valor em cada barra."""
    ch.y_axis.delete = True
    ch.y_axis.majorGridlines = None
    ch.dataLabels = DataLabelList()
    ch.dataLabels.showVal = True
    for k in ("showSerName", "showCatName", "showPercent", "showLegendKey"):
        setattr(ch.dataLabels, k, False)
    ch.dataLabels.numFmt = '"R$" #,##0,"k"'
    ch.dataLabels.position = "outEnd"


# ---------------------------------------------------------------- planilha
def construir(regs):
    wb = Workbook()
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_calc = wb.create_sheet("Calculos")
    ws_dados = wb.create_sheet("Dados")

    # ---------- Dados
    cols = ["Pedido", "Data", "Mês", "Região", "Estado", "Vendedor", "Canal", "Categoria",
            "Produto", "Quantidade", "Preço Unitário", "Desconto", "Receita",
            "Custo Unitário", "Custo Total", "Lucro"]
    cabecalho(ws_dados, 1, 1, cols)
    for i, r in enumerate(regs, start=2):
        ped, dt, reg, uf, vend, canal, cat, prod, qtd, preco, desc, custo = r
        valores = [ped, dt, f"=MONTH(B{i})", reg, uf, vend, canal, cat, prod, qtd, preco, desc,
                   f"=J{i}*K{i}*(1-L{i})", custo, f"=J{i}*N{i}", f"=M{i}-O{i}"]
        for j, v in enumerate(valores, start=1):
            c = ws_dados.cell(row=i, column=j, value=v)
            c.font = f(10)
    ultima = len(regs) + 1
    for row in ws_dados.iter_rows(min_row=2, max_row=ultima):
        row[1].number_format = "dd/mm/yyyy"
        row[9].number_format = FMT_INT
        for k in (10, 12, 13, 14, 15):
            row[k].number_format = FMT_BRL2
        row[11].number_format = "0%"
    larguras = [11, 11, 6, 13, 7, 16, 13, 16, 22, 11, 14, 10, 13, 14, 13, 13]
    for j, w in enumerate(larguras, start=1):
        ws_dados.column_dimensions[get_column_letter(j)].width = w
    tab = Table(displayName="tbVendas", ref=f"A1:P{ultima}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws_dados.add_table(tab)
    ws_dados.freeze_panes = "A2"
    ws_dados["M1"].comment = Comment("Receita = Quantidade × Preço Unitário × (1 − Desconto)", "Dashboard")
    ws_dados["P1"].comment = Comment("Lucro = Receita − Custo Total", "Dashboard")

    rng = lambda col: f"Dados!${col}$2:${col}${ultima}"  # noqa: E731
    R_MES, R_REG, R_VEND, R_CANAL = rng("C"), rng("D"), rng("F"), rng("G")
    R_CAT, R_PROD, R_QTD, R_REC, R_LUC = rng("H"), rng("I"), rng("J"), rng("M"), rng("P")
    FILTRO = f"{R_REG},$C$4,{R_CANAL},$C$5"  # critérios de filtro comuns

    # ---------- Calculos
    ws = ws_calc
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Tabelas de apoio do dashboard (calculadas por fórmulas a partir da aba Dados)"
    ws["A1"].font = f(12, True, AZUL_ESCURO)
    ws["A3"] = "Critérios de filtro"
    ws["A3"].font = f(10, True)
    ws["A4"], ws["B4"] = "Região", "=Dashboard!D4"
    ws["A5"], ws["B5"] = "Canal", "=Dashboard!H4"
    ws["C3"] = "Critério SUMIFS"
    ws["C3"].font = f(10, True)
    ws["C4"] = '=IF(B4="Todas","*",B4)'
    ws["C5"] = '=IF(B5="Todos","*",B5)'
    for c in ("A4", "A5", "B4", "B5", "C4", "C5"):
        ws[c].font = f(10, color="008000" if c in ("B4", "B5") else "000000")
    ws["E4"] = '"*" = curinga: soma todas as regiões/canais quando o filtro é "Todas"/"Todos".'
    ws["E4"].font = f(9, italic=True, color="595959")

    # KPIs
    ws["A7"] = "Indicadores"
    ws["A7"].font = f(10, True)
    kpis = [
        ("Receita", f"=SUMIFS({R_REC},{FILTRO})", FMT_BRL),
        ("Lucro", f"=SUMIFS({R_LUC},{FILTRO})", FMT_BRL),
        ("Margem", "=IFERROR(B9/B8,0)", FMT_PCT),
        ("Pedidos", f"=COUNTIFS({FILTRO})", FMT_INT),
        ("Ticket médio", "=IFERROR(B8/B11,0)", FMT_BRL),
        ("Unidades", f"=SUMIFS({R_QTD},{FILTRO})", FMT_INT),
        ("Meta anual", "=Dashboard!D5", FMT_BRL),
        ("% da meta", "=IFERROR(B8/B14,0)", FMT_PCT),
    ]
    for k, (nome, formula, fmt) in enumerate(kpis):
        r = 8 + k
        ws.cell(row=r, column=1, value=nome).font = f(10)
        c = ws.cell(row=r, column=2, value=formula)
        c.number_format, c.font = fmt, f(10)

    # Mensal (A18)
    ws["A17"] = "Vendas por mês"
    ws["A17"].font = f(10, True)
    cabecalho(ws, 18, 1, ["Mês", "Nº", "Receita", "Lucro", "Pedidos", "Meta mensal", "Receita acumulada"])
    meses = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
    for m, nome in enumerate(meses, start=1):
        r = 18 + m
        ws.cell(row=r, column=1, value=nome)
        ws.cell(row=r, column=2, value=m)
        ws.cell(row=r, column=3, value=f"=SUMIFS({R_REC},{R_MES},$B{r},{FILTRO})")
        ws.cell(row=r, column=4, value=f"=SUMIFS({R_LUC},{R_MES},$B{r},{FILTRO})")
        ws.cell(row=r, column=5, value=f"=COUNTIFS({R_MES},$B{r},{FILTRO})")
        ws.cell(row=r, column=6, value="=$B$14/12")
        ws.cell(row=r, column=7, value=f"=SUM($C$19:C{r})")
    mes_fim = 30

    # Categoria (I18)
    ws["I17"] = "Vendas por categoria"
    ws["I17"].font = f(10, True)
    cabecalho(ws, 18, 9, ["Categoria", "Receita", "Lucro", "Margem"])
    cats = list(PRODUTOS)
    for k, cat in enumerate(cats):
        r = 19 + k
        ws.cell(row=r, column=9, value=cat)
        ws.cell(row=r, column=10, value=f"=SUMIFS({R_REC},{R_CAT},$I{r},{FILTRO})")
        ws.cell(row=r, column=11, value=f"=SUMIFS({R_LUC},{R_CAT},$I{r},{FILTRO})")
        ws.cell(row=r, column=12, value=f"=IFERROR(K{r}/J{r},0)")
    cat_fim = 18 + len(cats)

    # Região (I27)
    ws["I26"] = "Vendas por região"
    ws["I26"].font = f(10, True)
    cabecalho(ws, 27, 9, ["Região", "Receita", "Lucro", "Participação"])
    regs_nomes = list(REGIOES)
    for k, reg in enumerate(regs_nomes):
        r = 28 + k
        ws.cell(row=r, column=9, value=reg)
        ws.cell(row=r, column=10, value=f"=SUMIFS({R_REC},{R_REG},$I{r},{R_REG},$C$4,{R_CANAL},$C$5)")
        ws.cell(row=r, column=11, value=f"=SUMIFS({R_LUC},{R_REG},$I{r},{R_REG},$C$4,{R_CANAL},$C$5)")
        ws.cell(row=r, column=12, value=f"=IFERROR(J{r}/SUM($J$28:$J${27 + len(regs_nomes)}),0)")
    reg_fim = 27 + len(regs_nomes)

    # Canal (A34)
    ws["A33"] = "Vendas por canal"
    ws["A33"].font = f(10, True)
    cabecalho(ws, 34, 1, ["Canal", "Receita", "Participação"])
    canais = [c for c, _ in CANAIS]
    for k, can in enumerate(canais):
        r = 35 + k
        ws.cell(row=r, column=1, value=can)
        ws.cell(row=r, column=2, value=f"=SUMIFS({R_REC},{R_CANAL},$A{r},{R_REG},$C$4,{R_CANAL},$C$5)")
        ws.cell(row=r, column=3, value=f"=IFERROR(B{r}/SUM($B$35:$B${34 + len(canais)}),0)")
    can_fim = 34 + len(canais)

    # Vendedores (A41) + ranking (E41)
    ws["A40"] = "Receita por vendedor"
    ws["A40"].font = f(10, True)
    cabecalho(ws, 41, 1, ["Vendedor", "Receita", "Chave ranking"])
    vends = [v for lst in VENDEDORES.values() for v in lst]
    v_ini, v_fim = 42, 41 + len(vends)
    for k, v in enumerate(vends):
        r = v_ini + k
        ws.cell(row=r, column=1, value=v)
        ws.cell(row=r, column=2, value=f"=SUMIFS({R_REC},{R_VEND},$A{r},{FILTRO})")
        ws.cell(row=r, column=3, value=f"=B{r}+ROW()/1000000")  # desempate
    ws["E40"] = "Ranking de vendedores"
    ws["E40"].font = f(10, True)
    cabecalho(ws, 41, 5, ["Posição", "Vendedor", "Receita"])
    for k in range(len(vends)):
        r = v_ini + k
        ws.cell(row=r, column=5, value=k + 1)
        ws.cell(row=r, column=6, value=f"=INDEX($A${v_ini}:$A${v_fim},MATCH(LARGE($C${v_ini}:$C${v_fim},E{r}),$C${v_ini}:$C${v_fim},0))")
        ws.cell(row=r, column=7, value=f"=INDEX($B${v_ini}:$B${v_fim},MATCH(F{r},$A${v_ini}:$A${v_fim},0))")

    # Produtos (I41) + top 5 (N41)
    ws["I40"] = "Receita por produto"
    ws["I40"].font = f(10, True)
    cabecalho(ws, 41, 9, ["Produto", "Receita", "Unidades", "Chave ranking"])
    prods = [p[0] for lst in PRODUTOS.values() for p in lst]
    p_ini, p_fim = 42, 41 + len(prods)
    for k, p in enumerate(prods):
        r = p_ini + k
        ws.cell(row=r, column=9, value=p)
        ws.cell(row=r, column=10, value=f"=SUMIFS({R_REC},{R_PROD},$I{r},{FILTRO})")
        ws.cell(row=r, column=11, value=f"=SUMIFS({R_QTD},{R_PROD},$I{r},{FILTRO})")
        ws.cell(row=r, column=12, value=f"=J{r}+ROW()/1000000")
    ws["N40"] = "Top 5 produtos"
    ws["N40"].font = f(10, True)
    cabecalho(ws, 41, 14, ["Posição", "Produto", "Receita", "Unidades"])
    for k in range(5):
        r = p_ini + k
        ws.cell(row=r, column=14, value=k + 1)
        ws.cell(row=r, column=15, value=f"=INDEX($I${p_ini}:$I${p_fim},MATCH(LARGE($L${p_ini}:$L${p_fim},N{r}),$L${p_ini}:$L${p_fim},0))")
        ws.cell(row=r, column=16, value=f"=INDEX($J${p_ini}:$J${p_fim},MATCH(O{r},$I${p_ini}:$I${p_fim},0))")
        ws.cell(row=r, column=17, value=f"=INDEX($K${p_ini}:$K${p_fim},MATCH(O{r},$I${p_ini}:$I${p_fim},0))")

    # formatos da aba Calculos
    for row in ws.iter_rows(min_row=18, max_row=60):
        for c in row:
            if c.value is None:
                continue
            if not c.font.bold:
                c.font = f(10)
    for r in range(19, mes_fim + 1):
        for col in (3, 4, 6, 7):
            ws.cell(row=r, column=col).number_format = FMT_BRL
        ws.cell(row=r, column=5).number_format = FMT_INT
    for r in range(19, cat_fim + 1):
        ws.cell(row=r, column=10).number_format = FMT_BRL
        ws.cell(row=r, column=11).number_format = FMT_BRL
        ws.cell(row=r, column=12).number_format = FMT_PCT
    for r in range(28, reg_fim + 1):
        ws.cell(row=r, column=10).number_format = FMT_BRL
        ws.cell(row=r, column=11).number_format = FMT_BRL
        ws.cell(row=r, column=12).number_format = FMT_PCT
    for r in range(35, can_fim + 1):
        ws.cell(row=r, column=2).number_format = FMT_BRL
        ws.cell(row=r, column=3).number_format = FMT_PCT
    for r in range(v_ini, v_fim + 1):
        for col in (2, 3, 7):
            ws.cell(row=r, column=col).number_format = FMT_BRL
    for r in range(p_ini, p_fim + 1):
        ws.cell(row=r, column=10).number_format = FMT_BRL
        ws.cell(row=r, column=11).number_format = FMT_INT
        ws.cell(row=r, column=12).number_format = FMT_BRL
    for r in range(p_ini, p_ini + 5):
        ws.cell(row=r, column=16).number_format = FMT_BRL
        ws.cell(row=r, column=17).number_format = FMT_INT
    for col, w in zip("ABCDEFGHIJKLMNOPQ", [16, 16, 16, 12, 9, 17, 18, 3, 22, 14, 14, 14, 3, 9, 22, 14, 11]):
        ws.column_dimensions[col].width = w

    # ---------- Dashboard
    d = ws_dash
    d.sheet_view.showGridLines = False
    d.sheet_view.zoomScale = 90
    for col in range(1, 20):
        d.column_dimensions[get_column_letter(col)].width = 10.5
    d.column_dimensions["A"].width = 2
    for row in d.iter_rows(min_row=1, max_row=80, min_col=1, max_col=19):
        for c in row:
            c.fill = fill(CINZA_FUNDO)

    d.merge_cells("B2:R2")
    d["B2"] = "DASHBOARD DE VENDAS 2025"
    d["B2"].font = f(20, True, BRANCO)
    d["B2"].fill = fill(AZUL_ESCURO)
    d["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    d.row_dimensions[2].height = 38
    d["B3"] = "Desempenho comercial por mês, categoria, região, canal e vendedor · dados fictícios para fins de estudo"
    d["B3"].font = f(9, italic=True, color="595959")

    # filtros
    d["B4"] = "Região:"
    d["F4"] = "Canal:"
    d["B5"] = "Meta anual (R$):"
    for c in ("B4", "F4", "B5"):
        d[c].font = f(10, True, AZUL_ESCURO)
    d.merge_cells("D4:E4")
    d.merge_cells("H4:I4")
    d.merge_cells("D5:E5")
    d["D4"], d["H4"], d["D5"] = "Todas", "Todos", 6000000
    for c in ("D4", "H4", "D5"):
        d[c].font = f(10, True, "0000FF")
        d[c].fill = fill("FFF2CC")
        d[c].alignment = Alignment(horizontal="center")
        d[c].border = borda
    d["D5"].number_format = FMT_BRL
    d["K4"] = "◄ Células amarelas são editáveis: escolha a região e o canal na lista e ajuste a meta anual."
    d["K4"].font = f(9, italic=True, color="595959")
    d["D5"].comment = Comment("Meta anual de receita: valor de exemplo, premissa editável pelo usuário.", "Dashboard")

    dv_reg = DataValidation(type="list", formula1='"Todas,' + ",".join(REGIOES) + '"', allow_blank=False)
    dv_can = DataValidation(type="list", formula1='"Todos,' + ",".join(canais) + '"', allow_blank=False)
    d.add_data_validation(dv_reg)
    d.add_data_validation(dv_can)
    dv_reg.add("D4")
    dv_can.add("H4")

    # cartões de KPI: (título, célula em Calculos, formato, subtítulo)
    cards = [
        ("RECEITA TOTAL", "B8", FMT_BRL, '="Lucro: R$ "&FIXED(Calculos!B9,0)'),
        ("MARGEM DE LUCRO", "B10", FMT_PCT, '="Lucro / Receita"'),
        ("PEDIDOS", "B11", FMT_INT, '=FIXED(Calculos!B13,0)&" unidades vendidas"'),
        ("TICKET MÉDIO", "B12", FMT_BRL, '="Receita / Pedidos"'),
        ("% DA META", "B15", FMT_PCT, '="Meta: R$ "&FIXED(Calculos!B14,0)'),
        ("MELHOR MÊS", None, "@", None),
    ]
    col = 2
    for titulo, ref, fmt, sub in cards:
        a, b = get_column_letter(col), get_column_letter(col + 2)
        for r in (7, 8, 9):
            d.merge_cells(f"{a}{r}:{b}{r}")
            for cc in range(col, col + 3):
                cell = d.cell(row=r, column=cc)
                cell.fill = fill(BRANCO)
        d[f"{a}7"] = titulo
        d[f"{a}7"].font = f(9, True, "7F7F7F")
        if ref:
            d[f"{a}8"] = f"=Calculos!{ref}"
            d[f"{a}9"] = sub
        else:
            d[f"{a}8"] = f"=INDEX(Calculos!$A$19:$A$30,MATCH(MAX(Calculos!$C$19:$C$30),Calculos!$C$19:$C$30,0))"
            d[f"{a}9"] = '="Receita: R$ "&FIXED(MAX(Calculos!$C$19:$C$30),0)'
        d[f"{a}8"].number_format = fmt
        d[f"{a}8"].font = f(18, True, AZUL)
        d[f"{a}9"].font = f(9, color="595959")
        for r in (7, 8, 9):
            d[f"{a}{r}"].alignment = Alignment(horizontal="center", vertical="center")
        # barra colorida em cima do cartão
        for cc in range(col, col + 3):
            d.cell(row=6, column=cc).fill = fill(AZUL)
        col += 3
    d.row_dimensions[6].height = 4
    d.row_dimensions[8].height = 30

    # % da meta: barra de dados
    d.conditional_formatting.add("N8", DataBarRule(start_type="num", start_value=0, end_type="num",
                                                   end_value=1, color="70AD47"))

    # ---------- gráficos
    W, H = 15.6, 7.2  # cm

    # 1. Receita x Lucro mensal (linha)
    ch = LineChart()
    estilo_graf(ch, "Receita e lucro por mês")
    ch.add_data(Reference(ws_calc, min_col=3, max_col=4, min_row=18, max_row=mes_fim), titles_from_data=True)
    ch.add_data(Reference(ws_calc, min_col=6, min_row=18, max_row=mes_fim), titles_from_data=True)
    ch.set_categories(Reference(ws_calc, min_col=1, min_row=19, max_row=mes_fim))
    for s, cor in zip(ch.series, [SERIE[0], SERIE[2], "A5A5A5"]):
        s.graphicalProperties.line.solidFill = cor
        s.graphicalProperties.line.width = 28000
        s.smooth = False
    ch.series[2].graphicalProperties.line.dashStyle = "dash"
    ch.y_axis.numFmt = '"R$" #,##0,"k"'
    grade_suave(ch)
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.width, ch.height = W * 1.5 + 0.6, H
    d.add_chart(ch, "B11")

    # 2. Canal (rosca)
    pie = DoughnutChart()
    estilo_graf(pie, "Receita por canal")
    pie.add_data(Reference(ws_calc, min_col=2, min_row=34, max_row=can_fim), titles_from_data=True)
    pie.set_categories(Reference(ws_calc, min_col=1, min_row=35, max_row=can_fim))
    pie.holeSize = 55
    from openpyxl.chart.series import DataPoint
    for k in range(len(canais)):
        pt = DataPoint(idx=k)
        pt.graphicalProperties.solidFill = SERIE[k]
        pie.series[0].dPt.append(pt)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = False
    pie.dataLabels.showCatName = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLeaderLines = False
    pie.width, pie.height = W * 0.5 + 0.2, H
    d.add_chart(pie, "N11")

    # 3. Categoria (colunas)
    bar = BarChart()
    bar.type = "col"
    estilo_graf(bar, "Receita e lucro por categoria")
    bar.add_data(Reference(ws_calc, min_col=10, max_col=11, min_row=18, max_row=cat_fim), titles_from_data=True)
    bar.set_categories(Reference(ws_calc, min_col=9, min_row=19, max_row=cat_fim))
    bar.series[0].graphicalProperties.solidFill = SERIE[0]
    bar.series[1].graphicalProperties.solidFill = SERIE[2]
    bar.gapWidth = 80
    bar.y_axis.numFmt = '"R$" #,##0,"k"'
    bar.x_axis.delete = False
    bar.y_axis.delete = False
    grade_suave(bar)
    bar.width, bar.height = W, H
    d.add_chart(bar, "B26")

    # 4. Região (barras horizontais)
    bh = BarChart()
    bh.type = "bar"
    estilo_graf(bh, "Receita por região")
    bh.add_data(Reference(ws_calc, min_col=10, min_row=27, max_row=reg_fim), titles_from_data=True)
    bh.set_categories(Reference(ws_calc, min_col=9, min_row=28, max_row=reg_fim))
    bh.series[0].graphicalProperties.solidFill = SERIE[4]
    bh.legend = None
    bh.gapWidth = 60
    bh.x_axis.scaling.orientation = "maxMin"
    bh.y_axis.numFmt = '"R$" #,##0,"k"'
    bh.x_axis.delete = False
    barras_com_rotulo(bh)
    bh.width, bh.height = W, H
    d.add_chart(bh, "K26")

    # 5. Ranking de vendedores
    bv = BarChart()
    bv.type = "bar"
    estilo_graf(bv, "Ranking de vendedores (receita)")
    bv.add_data(Reference(ws_calc, min_col=7, min_row=41, max_row=v_fim), titles_from_data=True)
    bv.set_categories(Reference(ws_calc, min_col=6, min_row=42, max_row=v_fim))
    bv.series[0].graphicalProperties.solidFill = SERIE[1]
    bv.legend = None
    bv.gapWidth = 50
    bv.x_axis.scaling.orientation = "maxMin"
    bv.y_axis.numFmt = '"R$" #,##0,"k"'
    bv.x_axis.delete = False
    barras_com_rotulo(bv)
    bv.width, bv.height = W, H * 1.15
    d.add_chart(bv, "B41")

    # 6. Tabela Top 5 produtos (células, ao lado)
    d.merge_cells("K42:R42")
    d["K42"] = "TOP 5 PRODUTOS POR RECEITA"
    d["K42"].font = f(11, True, BRANCO)
    d["K42"].fill = fill(AZUL_ESCURO)
    d["K42"].alignment = Alignment(horizontal="center", vertical="center")
    d.row_dimensions[42].height = 22
    hdr = [("K", "K", "#"), ("L", "O", "Produto"), ("P", "Q", "Receita"), ("R", "R", "Unidades")]
    for r_off in range(6):
        r = 43 + r_off
        d.row_dimensions[r].height = 21
        for c1, c2, titulo in hdr:
            if c1 != c2:
                d.merge_cells(f"{c1}{r}:{c2}{r}")
            cell = d[f"{c1}{r}"]
            for cc in range(d[f"{c1}{r}"].column, d[f"{c2}{r}"].column + 1):
                x = d.cell(row=r, column=cc)
                x.fill = fill("DEEBF7" if r_off == 0 else BRANCO)
                x.border = Border(bottom=fino)
            if r_off == 0:
                cell.value = titulo
                cell.font = f(10, True, AZUL_ESCURO)
            else:
                src = 41 + r_off
                cell.value = {"K": f"=Calculos!N{src}", "L": f"=Calculos!O{src}",
                              "P": f"=Calculos!P{src}", "R": f"=Calculos!Q{src}"}[c1]
                cell.font = f(10, bold=(c1 == "L"))
                cell.number_format = {"K": "0", "L": "@", "P": FMT_BRL, "R": FMT_INT}[c1]
            cell.alignment = Alignment(horizontal="left" if c1 == "L" else "center", vertical="center")
    d.conditional_formatting.add("P44:P48", DataBarRule(start_type="num", start_value=0, end_type="max",
                                                        color="9DC3E6"))

    d["K51"] = "Notas"
    d["K51"].font = f(10, True, AZUL_ESCURO)
    notas = [
        "• Receita = Quantidade × Preço Unitário × (1 − Desconto).",
        "• Lucro = Receita − Quantidade × Custo Unitário.",
        "• Todos os números vêm de fórmulas (SUMIFS/COUNTIFS) sobre a aba Dados.",
        "• Os filtros de Região e Canal afetam todos os cartões e gráficos.",
        "• Base fictícia: 1.500 pedidos de jan a dez/2025.",
    ]
    for k, n in enumerate(notas):
        d[f"K{52 + k}"] = n
        d[f"K{52 + k}"].font = f(9, color="404040")

    d.freeze_panes = "A6"
    d.print_area = "A1:S58"
    d.page_setup.orientation = "landscape"
    d.page_setup.fitToWidth = 1
    d.page_setup.fitToHeight = 1
    d.sheet_properties.pageSetUpPr.fitToPage = True
    d.sheet_properties.tabColor = AZUL_ESCURO
    ws_calc.sheet_properties.tabColor = "A5A5A5"
    ws_dados.sheet_properties.tabColor = "70AD47"
    return wb


def salvar_csv(regs):
    pasta = RAIZ / "dados"
    pasta.mkdir(exist_ok=True)
    with open(pasta / "vendas_2025.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(["pedido", "data", "regiao", "estado", "vendedor", "canal", "categoria",
                    "produto", "quantidade", "preco_unitario", "desconto", "custo_unitario"])
        for r in regs:
            w.writerow([r[0], r[1].isoformat(), *r[2:]])


if __name__ == "__main__":
    registros = gerar_registros()
    salvar_csv(registros)
    construir(registros).save(RAIZ / "dashboard_vendas.xlsx")
    print(f"OK: {len(registros)} pedidos -> dashboard_vendas.xlsx e dados/vendas_2025.csv")

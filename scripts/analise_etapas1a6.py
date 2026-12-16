"""Gera planilhas/Base_RH_Analise_Etapas1a6.xlsx a partir de dados/Base_RH.xlsx (Etapas 1 a 6).

Uso (na raiz do repositório):  python scripts/analise_etapas1a6.py
"""
import pandas as pd, numpy as np, os
from pathlib import Path
from scipy import stats
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.drawing.image import Image as XLImage
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.comments import Comment

RAIZ = Path(__file__).resolve().parents[1]
SRC = RAIZ / "dados" / "Base_RH.xlsx"
OUT = RAIZ / "planilhas" / "Base_RH_Analise_Etapas1a6.xlsx"
IMG = str(RAIZ / "planilhas" / "_img_tmp"); os.makedirs(IMG, exist_ok=True)

df = pd.read_excel(SRC, sheet_name="Base", header=6)
y = df["Funcionário_deixou_a_empresa"] == "Sim"
N = len(df)

# ---------- estilos ----------
F = "Arial"
f_norm = Font(name=F, size=10)
f_bold = Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=14, bold=True, color="1F3864")
f_sub = Font(name=F, size=11, bold=True, color="1F3864")
f_note = Font(name=F, size=9, italic=True, color="595959")
f_head = Font(name=F, size=10, bold=True, color="FFFFFF")
f_input = Font(name=F, size=10, color="0000FF")
fill_head = PatternFill("solid", fgColor="1F3864")
fill_tot = PatternFill("solid", fgColor="D9E1F2")
fill_hi = PatternFill("solid", fgColor="FCE4D6")
thin = Side(style="thin", color="BFBFBF")
bord = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
PCT = "0.0%"
PP = '+0.0" p.p.";-0.0" p.p.";0.0" p.p."'
BLUE = "2F5597"; ORANGE = "C55A11"; GREY = "8C8C8C"


def R(col):
    return f"Base!${col}$8:${col}$1477"


TURN = R("B")


def hdr(ws, row, col, labels, widths=None):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=t)
        c.font = f_head; c.fill = fill_head; c.alignment = center; c.border = bord


def cell(ws, r, c, v, fmt=None, font=None, fill=None, align=None):
    x = ws.cell(row=r, column=c, value=v)
    x.font = font or f_norm; x.border = bord
    if fmt: x.number_format = fmt
    if fill: x.fill = fill
    if align: x.alignment = align
    return x


def bar_chart(ws, anchor, title, ytitle, xtitle, cats_ref, data_ref, fmt, color=BLUE, w=15, h=7.5):
    ch = BarChart(); ch.type = "col"; ch.style = 10
    ch.title = title; ch.y_axis.title = ytitle; ch.x_axis.title = xtitle
    ch.add_data(data_ref, titles_from_data=False); ch.set_categories(cats_ref)
    s = ch.series[0]; s.graphicalProperties.solidFill = color; s.graphicalProperties.line.solidFill = color
    s.dLbls = DataLabelList(); s.dLbls.showVal = True; s.dLbls.numFmt = fmt
    s.dLbls.showSerName = False; s.dLbls.showCatName = False; s.dLbls.showLegendKey = False
    ch.legend = None; ch.roundedCorners = False
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.y_axis.numFmt = fmt; ch.y_axis.majorGridlines = None
    ch.gapWidth = 60; ch.width = w; ch.height = h
    ws.add_chart(ch, anchor)
    return ch


wb = Workbook()
wb.remove(wb.active)

# =========================================================
# Metadados (Etapa 1)
# =========================================================
src = load_workbook(SRC)
ms = src["Metadados"]
wm = wb.create_sheet("Metadados")
tipos = {
    "ID": ("Qualitativa", "Identificador (matrícula). Números apenas rotulam; não entra nas análises estatísticas."),
    "Funcionário_deixou_a_empresa": ("Qualitativa binária", "Binária (Sim/Não). Variável-alvo do turnover."),
    "Idade": ("Quantitativa", "Tempo de vida; registrada em anos completos (inteiros), mas a grandeza é contínua."),
    "Frequência de Viagens": ("Qualitativa", "Categorias com ordem natural: Não viaja < Viaja raramente < Viaja frequentemente."),
    "Distância_do_trabalho": ("Quantitativa", "Distância em km; registrada arredondada para inteiros."),
    "Formação": ("Qualitativa", "Níveis de escolaridade ordenados: Médio < Técnico < Superior < Mestrado < Doutorado."),
    "E-Sat": ("Qualitativa", "Escala de satisfação: Baixo < Médio < Alto < Muito Alto."),
    "Gênero": ("Qualitativa binária", "Categorias sem ordem (H/M). Suposição: H = homem, M = mulher."),
    "Estado_Civil": ("Qualitativa", "Categorias sem ordem (Solteiro, Casado, Divorciado)."),
    "Salário": ("Quantitativa", "Valor monetário mensal; admite qualquer valor em um intervalo."),
    "Qte_Empresas_Trabalhadas": ("Quantitativa", "Contagem (0 a 9 empresas)."),
    "Faz_hora_extras?": ("Qualitativa binária", "Binária (Sim/Não)."),
    "Perc_de_aumento": ("Quantitativa", "Percentual de aumento; registrado arredondado para inteiros."),
    "Qte_ações_da_empresa": ("Quantitativa", "Contagem de lotes de ações (0 a 3)."),
    "Tempo_de_carreira": ("Quantitativa", "Tempo em anos; registrado em anos completos."),
    "Horas_de_treinamento": ("Quantitativa", "Valores inteiros de 0 a 6. Apesar do nome 'horas', a escala sugere contagem de treinamentos no ano; tratada como discreta (verificar com a fonte)."),
    "Equilibrio_de_Vida": ("Qualitativa", "Nota em escala ordenada: Ruim < Bom < Muito bom < Excelente."),
    "Tempo_de_empresa": ("Quantitativa", "Tempo em anos; registrado em anos completos."),
    "Anos_no_mesmo_cargo": ("Quantitativa", "Tempo em anos; registrado em anos completos."),
    "Anos_desde_a_ultima_promocao": ("Quantitativa", "Tempo em anos; registrado em anos completos."),
    "Anos_com_o_mesmo_chefe": ("Quantitativa", "Tempo em anos; registrado em anos completos."),
}
for row in ms.iter_rows(min_row=1, max_row=ms.max_row):
    for c in row:
        if c.value is not None:
            wm.cell(row=c.row, column=c.column, value=c.value)
hdr(wm, 1, 2, ["Variável", "Descrição", "Tipo de variável", "Justificativa / observação"])
for r in range(2, ms.max_row + 1):
    v = wm.cell(row=r, column=2).value
    if v is None: continue
    t, j = tipos[v]
    for c in range(2, 6): wm.cell(row=r, column=c).border = bord; wm.cell(row=r, column=c).font = f_norm
    wm.cell(row=r, column=4, value=t).font = f_bold
    wm.cell(row=r, column=5, value=j)
    for c in (3, 5): wm.cell(row=r, column=c).alignment = Alignment(wrap_text=True, vertical="top")
wm.column_dimensions["A"].width = 3; wm.column_dimensions["B"].width = 30
wm.column_dimensions["C"].width = 55; wm.column_dimensions["D"].width = 24; wm.column_dimensions["E"].width = 70
r0 = ms.max_row + 2
wm.cell(row=r0, column=2, value="Critério: classificação pela natureza do dado, não pelo formato. Qualitativa binária = apenas duas categorias (Sim/Não, H/M); "
        "Qualitativa = categorias (com ou sem ordem); Quantitativa = medidas ou contagens numéricas.").font = f_note
wm.cell(row=r0 + 1, column=2, value="Resumo: 3 qualitativas binárias (turnover, gênero, hora extra), 6 qualitativas (inclui ID) e 12 quantitativas.").font = f_note
wm.freeze_panes = "B2"

# =========================================================
# Base (cópia fiel dos dados originais)
# =========================================================
bs = src["Base"]
wbs = wb.create_sheet("Base")
for row in bs.iter_rows(min_row=1, max_row=bs.max_row):
    for c in row:
        if c.value is not None:
            x = wbs.cell(row=c.row, column=c.column, value=c.value); x.font = f_norm
wbs["A5"].font = f_title
hdr(wbs, 7, 1, [wbs.cell(row=7, column=i).value for i in range(1, 22)])
wbs.freeze_panes = "C8"; wbs.auto_filter.ref = "A7:U1477"
for i in range(1, 22):
    wbs.column_dimensions[wbs.cell(row=7, column=i).column_letter].width = 16
wbs["A3"] = "Cópia dos dados originais (aba Base de Base_RH.xlsx), sem alterações. Todas as fórmulas das abas de análise apontam para cá."
wbs["A3"].font = f_note

# =========================================================
# E2 – Qualitativas
# =========================================================
quals = [
    ("Funcionário deixou a empresa", "B", "Nominal", ["Não", "Sim"]),
    ("Frequência de viagens", "D", "Ordinal", ["Não viaja", "Viaja raramente", "Viaja frequentemente"]),
    ("Formação", "F", "Ordinal", ["Ensino Médio", "Ensino Técnico", "Ensino Superior", "Mestrado", "Doutorado"]),
    ("E-Sat (satisfação com o clima)", "G", "Ordinal", ["Baixo", "Médio", "Alto", "Muito Alto"]),
    ("Gênero", "H", "Nominal", ["H", "M"]),
    ("Estado civil", "I", "Nominal", ["Casado", "Solteiro", "Divorciado"]),
    ("Faz hora extra?", "L", "Nominal", ["Não", "Sim"]),
    ("Equilíbrio de vida", "Q", "Ordinal", ["Ruim", "Bom", "Muito bom", "Excelente"]),
]
w2 = wb.create_sheet("E2_Qualitativas")
w2["B1"] = "Etapa 2 — Distribuição das variáveis qualitativas"; w2["B1"].font = f_title
w2["B2"] = ("Frequências calculadas com CONT.SE sobre a aba Base (n = 1.470). Variáveis ordinais apresentadas na ordem natural, "
            "com frequência acumulada; nominais sem acumulada. 'Predominante' marca a moda da variável.")
w2["B2"].font = f_note
r = 4
for name, col, kind, cats in quals:
    w2.cell(row=r, column=2, value=f"{name}  ({'qualitativa binária' if len(cats) == 2 else 'qualitativa'})").font = f_sub
    hdr(w2, r + 1, 2, ["Categoria", "Freq. absoluta (n)", "Freq. relativa (%)", "Freq. relativa acumulada (%)", "Destaque"])
    first = r + 2; last = first + len(cats) - 1; tot = last + 1
    for i, cat in enumerate(cats):
        rr = first + i
        cell(w2, rr, 2, cat)
        cell(w2, rr, 3, f'=COUNTIF({R(col)},"{cat}")', "#,##0")
        cell(w2, rr, 4, f"=C{rr}/$C${tot}", PCT)
        if kind == "Ordinal":
            cell(w2, rr, 5, f"=SUM($D${first}:D{rr})", PCT)
        else:
            cell(w2, rr, 5, "—", align=center)
        cell(w2, rr, 6, f'=IF(C{rr}=MAX($C${first}:$C${last}),"Predominante","")', font=Font(name=F, size=10, bold=True, color=ORANGE))
    cell(w2, tot, 2, "Total", font=f_bold, fill=fill_tot)
    cell(w2, tot, 3, f"=SUM(C{first}:C{last})", "#,##0", f_bold, fill_tot)
    cell(w2, tot, 4, f"=SUM(D{first}:D{last})", PCT, f_bold, fill_tot)
    cell(w2, tot, 5, "", fill=fill_tot); cell(w2, tot, 6, "", fill=fill_tot)
    if name == "Gênero":
        w2.cell(row=tot + 1, column=2, value="Suposição: H = homem, M = mulher (a base não traz legenda).").font = f_note
    bar_chart(w2, f"H{r}", f"Distribuição de funcionários — {name}", "% dos funcionários", "Categoria",
              Reference(w2, min_col=2, min_row=first, max_row=last), Reference(w2, min_col=4, min_row=first, max_row=last), "0.0%")
    r += max(len(cats) + 5, 17)
for c, wdt in zip("ABCDEF", [3, 24, 16, 16, 20, 14]): w2.column_dimensions[c].width = wdt

# =========================================================
# E3 – Quantitativas
# =========================================================
quants = [
    ("Idade", "C", "Quantitativa", "anos"), ("Distância do trabalho", "E", "Quantitativa", "km"),
    ("Salário mensal", "J", "Quantitativa", "unid. monetária"), ("Qte de empresas trabalhadas", "K", "Quantitativa", "empresas"),
    ("Percentual de aumento", "M", "Quantitativa", "%"), ("Qte de ações da empresa", "N", "Quantitativa", "lotes"),
    ("Tempo de carreira", "O", "Quantitativa", "anos"), ("Horas de treinamento", "P", "Quantitativa", "unid."),
    ("Tempo de empresa", "R", "Quantitativa", "anos"), ("Anos no mesmo cargo", "S", "Quantitativa", "anos"),
    ("Anos desde a última promoção", "T", "Quantitativa", "anos"), ("Anos com o mesmo chefe", "U", "Quantitativa", "anos"),
]
colname = {"C": "Idade", "E": "Distância_do_trabalho", "J": "Salário", "K": "Qte_Empresas_Trabalhadas", "M": "Perc_de_aumento",
           "N": "Qte_ações_da_empresa", "O": "Tempo_de_carreira", "P": "Horas_de_treinamento", "R": "Tempo_de_empresa",
           "S": "Anos_no_mesmo_cargo", "T": "Anos_desde_a_ultima_promocao", "U": "Anos_com_o_mesmo_chefe"}
w3 = wb.create_sheet("E3_Quantitativas")
w3["B1"] = "Etapa 3 — Medidas-resumo das variáveis quantitativas"; w3["B1"].font = f_title
w3["B2"] = ("Fórmulas sobre a aba Base (n = 1.470). Variância e desvio-padrão amostrais (VAR, DESVPAD). Quartis pelo método inclusivo (QUARTIL), "
            "o mesmo da Planilha1. Valores atípicos: abaixo de Q1 − 1,5·AIQ ou acima de Q3 + 1,5·AIQ.")
w3["B2"].font = f_note
heads = ["Variável", "Tipo", "Unidade", "n", "Média", "Mediana", "Moda", "Mínimo", "Máximo", "Amplitude", "Variância", "Desvio-padrão",
         "CV (%)", "Q1", "Q3", "AIQ", "Limite inferior", "Limite superior", "Nº atípicos", "% atípicos"]
hdr(w3, 4, 2, heads)
for i, (name, col, kind, unit) in enumerate(quants):
    rr = 5 + i; rg = R(col)
    vals = [name, kind, unit, f"=COUNT({rg})", f"=AVERAGE({rg})", f"=MEDIAN({rg})", f"=MODE({rg})", f"=MIN({rg})", f"=MAX({rg})",
            f"=J{rr}-I{rr}", f"=VAR({rg})", f"=STDEV({rg})", f"=M{rr}/F{rr}", f"=QUARTILE({rg},1)", f"=QUARTILE({rg},3)",
            f"=P{rr}-O{rr}", f"=O{rr}-1.5*Q{rr}", f"=P{rr}+1.5*Q{rr}",
            f'=COUNTIF({rg},"<"&R{rr})+COUNTIF({rg},">"&S{rr})', f"=T{rr}/E{rr}"]
    fmts = [None, None, None, "#,##0", "#,##0.00", "#,##0.0", "#,##0", "#,##0", "#,##0", "#,##0", "#,##0.00", "#,##0.00", PCT,
            "#,##0.0", "#,##0.0", "#,##0.0", "#,##0.0", "#,##0.0", "#,##0", PCT]
    for j, (v, fm) in enumerate(zip(vals, fmts)):
        cell(w3, rr, 2 + j, v, fm)
w3["H7"].comment = Comment("Salário tem 1.349 valores distintos em 1.470: a moda existe, mas é pouco informativa para variável contínua.", "Análise")
w3.cell(row=18, column=2, value="Nota: para variáveis contínuas com muitos valores distintos (ex.: Salário), a moda é pouco informativa. "
        "Limites negativos indicam que não há atípicos possíveis abaixo.").font = f_note
w3.column_dimensions["A"].width = 3; w3.column_dimensions["B"].width = 30
for c in "CDEFGHIJKLMNOPQRSTU": w3.column_dimensions[c].width = 12
w3.column_dimensions["U"].width = 11

# imagens: box-plots e histogramas
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 9, "axes.spines.top": False, "axes.spines.right": False})
fig, axes = plt.subplots(3, 4, figsize=(16, 10))
for ax, (name, col, kind, unit) in zip(axes.flat, quants):
    s = df[colname[col]]
    ax.boxplot(s, widths=0.5, patch_artist=True, showmeans=True,
               boxprops=dict(facecolor="#" + BLUE, alpha=.35, edgecolor="#" + BLUE), medianprops=dict(color="#" + ORANGE, lw=2),
               meanprops=dict(marker="D", markerfacecolor="white", markeredgecolor="black", markersize=5),
               flierprops=dict(marker="o", markersize=3, markerfacecolor="#" + GREY, alpha=.5, markeredgecolor="none"))
    ax.set_title(name, fontweight="bold"); ax.set_ylabel(unit); ax.set_xticks([])
    ax.text(1.32, s.median(), f"mediana {s.median():,.0f}".replace(",", "."), va="center", fontsize=8, color="#" + ORANGE)
fig.suptitle("Box-plots das variáveis quantitativas (n = 1.470)  —  losango = média; linha laranja = mediana; pontos = valores atípicos (1,5·AIQ)",
             fontsize=12, fontweight="bold")
fig.tight_layout(rect=[0, 0, 1, .95]); fig.savefig(f"{IMG}/boxplots.png", dpi=90); plt.close(fig)

fig, axes = plt.subplots(3, 4, figsize=(16, 10))
for ax, (name, col, kind, unit) in zip(axes.flat, quants):
    s = df[colname[col]]
    bins = np.arange(s.min(), s.max() + 2) - .5 if s.nunique() <= 20 else 15
    ax.hist(s, bins=bins, color="#" + BLUE, alpha=.8, edgecolor="white")
    ax.set_title(name, fontweight="bold"); ax.set_xlabel(unit); ax.set_ylabel("Nº de funcionários")
fig.suptitle("Histogramas das variáveis quantitativas (n = 1.470)", fontsize=12, fontweight="bold")
fig.tight_layout(rect=[0, 0, 1, .95]); fig.savefig(f"{IMG}/histogramas.png", dpi=90); plt.close(fig)
im = XLImage(f"{IMG}/boxplots.png"); im.width, im.height = 1100, 690; w3.add_image(im, "B21")
im = XLImage(f"{IMG}/histogramas.png"); im.width, im.height = 1100, 690; w3.add_image(im, "B58")

# =========================================================
# E4 – Turnover geral
# =========================================================
w4 = wb.create_sheet("E4_Turnover")
w4["B1"] = "Etapa 4 — Taxa geral de turnover"; w4["B1"].font = f_title
rows4 = [
    ("Desligados (Funcionário_deixou_a_empresa = \"Sim\")", f'=COUNTIF({TURN},"Sim")', "#,##0"),
    ("Ativos (= \"Não\")", f'=COUNTIF({TURN},"Não")', "#,##0"),
    ("Total de registros na base (IDs preenchidos)", "=COUNTA(Base!$A$8:$A$1477)", "#,##0"),
    ("IDs distintos", "=SUMPRODUCT(1/COUNTIF(Base!$A$8:$A$1477,Base!$A$8:$A$1477))", "#,##0"),
    ("Registros sem marcação de desligamento", f'=C6-C4-C5', "#,##0"),
    ("Conferência", '=IF(AND(C4+C5=C6,C7=C6,C8=0),"OK: Sim + Não = total, sem IDs repetidos","Verificar")', None),
    ("Turnover (%) = desligados / total × 100", "=C4/C6", "0.00%"),
]
hdr(w4, 3, 2, ["Indicador", "Valor"])
for i, (lab, f_, fm) in enumerate(rows4):
    cell(w4, 4 + i, 2, lab, font=f_bold if i == 6 else None, fill=fill_hi if i == 6 else None)
    cell(w4, 4 + i, 3, f_, fm, font=f_bold if i == 6 else None, fill=fill_hi if i == 6 else None)
notes4 = [
    "Definição do desligamento: segundo a aba Metadados, a variável marca se o funcionário 'deixou a empresa recentemente' (Sim/Não).",
    "Denominador: todos os 1.470 funcionários da base (desligados + ativos), que é a população analisada. Nenhum registro excluído.",
    "Limitação: a base não tem datas nem efetivo médio do período; a taxa é a proporção de desligados na base, não uma taxa mensal/anual clássica.",
    "Na Planilha1 a célula B7 calcula =B4/B5 (237 / 1.233 = 19,2%), usando como denominador apenas os ativos. O correto é 237 / 1.470 = 16,1%.",
]
for i, t in enumerate(notes4):
    w4.cell(row=12 + i, column=2, value=t).font = f_note
hdr(w4, 18, 2, ["Situação", "Funcionários", "%"])
for i, (lab, ref) in enumerate([("Ativos (Não)", "C5"), ("Desligados (Sim)", "C4")]):
    cell(w4, 19 + i, 2, lab); cell(w4, 19 + i, 3, f"={ref}", "#,##0"); cell(w4, 19 + i, 4, f"={ref}/$C$6", PCT)
bar_chart(w4, "F3", "Situação dos funcionários: 16,1% deixaram a empresa", "% dos funcionários", "Situação",
          Reference(w4, min_col=2, min_row=19, max_row=20), Reference(w4, min_col=4, min_row=19, max_row=20), "0.0%", w=13)
w4.column_dimensions["A"].width = 3; w4.column_dimensions["B"].width = 52; w4.column_dimensions["C"].width = 16; w4.column_dimensions["D"].width = 10
GERAL = "E4_Turnover!$C$10"

# =========================================================
# E5 – Turnover por categoria (+ contingência e χ²)
# =========================================================
def eq(col, v): return [(col, f'"{v}"' if isinstance(v, str) else str(v))]
def rng(col, a, b): return [(col, f'">={a}"'), (col, f'"<={b}"')]

groups = [
    ("Frequência de viagens", "Qualitativa", "D", [(c, eq("D", c)) for c in quals[1][3]]),
    ("Formação", "Qualitativa", "F", [(c, eq("F", c)) for c in quals[2][3]]),
    ("E-Sat (satisfação com o clima)", "Qualitativa", "G", [(c, eq("G", c)) for c in quals[3][3]]),
    ("Gênero", "Qualitativa binária", "H", [(c, eq("H", c)) for c in quals[4][3]]),
    ("Estado civil", "Qualitativa", "I", [(c, eq("I", c)) for c in quals[5][3]]),
    ("Faz hora extra?", "Qualitativa binária", "L", [(c, eq("L", c)) for c in quals[6][3]]),
    ("Equilíbrio de vida", "Qualitativa", "Q", [(c, eq("Q", c)) for c in quals[7][3]]),
    ("Faixa etária (anos)", "Quantitativa (em faixas)", "C", [("18 a 25", rng("C", 18, 25)), ("26 a 35", rng("C", 26, 35)), ("36 a 45", rng("C", 36, 45)), ("46 a 60", rng("C", 46, 60))]),
    ("Faixa de tempo de empresa (anos)", "Quantitativa (em faixas)", "R", [("0 a 2", rng("R", 0, 2)), ("3 a 5", rng("R", 3, 5)), ("6 a 10", rng("R", 6, 10)), ("11 ou mais", [("R", '">=11"')])]),
    ("Faixa salarial (salário mensal)", "Quantitativa (em faixas)", "J", [("Até 3.000", [("J", '"<=3000"')]), ("3.001 a 5.000", rng("J", 3001, 5000)), ("5.001 a 10.000", rng("J", 5001, 10000)), ("Acima de 10.000", [("J", '">10000"')])]),
    ("Faixa de distância do trabalho (km)", "Quantitativa (em faixas)", "E", [("1 a 5", rng("E", 1, 5)), ("6 a 10", rng("E", 6, 10)), ("11 a 20", rng("E", 11, 20)), ("21 a 29", rng("E", 21, 29))]),
    ("Qte de ações da empresa (lotes)", "Quantitativa (em faixas)", "N", [(str(k), eq("N", k)) for k in range(4)]),
]
w5 = wb.create_sheet("E5_Turnover_Categorias")
w5["B1"] = "Etapa 5 — Turnover por categoria  (tabelas de contingência, distribuições conjunta e condicionais e teste χ²)"; w5["B1"].font = f_title
w5["B2"] = ("Turnover da categoria = desligados da categoria / funcionários da categoria (denominador = total da categoria, não o total da empresa). "
            "Dif. vs geral compara com a taxa geral da aba E4. Esperados = (total da linha × total da coluna) / n; contribuição χ² = (obs − esp)² / esp.")
w5["B2"].font = f_note
w5["B3"] = ("Departamento e cargo: NÃO disponíveis na base (não há essas colunas), por isso não foram calculados. Idade, tempo de empresa, salário e distância "
            "foram agrupados em faixas para esta etapa (faixas definidas pela análise; ver rótulos).")
w5["B3"].font = Font(name=F, size=9, italic=True, color=ORANGE)
h5 = ["Categoria", "Funcionários", "Desligados", "Ativos", "Turnover (%)", "Dif. vs geral", "% dos desligados", "% dos ativos",
      "Conjunta: desligado (% do total)", "Conjunta: ativo (% do total)", "Esperado desligados", "Esperado ativos", "Contribuição χ²"]
r = 5
summary = []  # (nome, tipo, linhas de chi, gl, p, V, minE, ref rows)
for name, kind, col, cats in groups:
    w5.cell(row=r, column=2, value=f"{name}  ({kind.lower()})").font = f_sub
    hdr(w5, r + 1, 2, h5)
    first = r + 2; last = first + len(cats) - 1; tot = last + 1
    for i, (lab, crit) in enumerate(cats):
        rr = first + i
        cs = ",".join(f"{R(c)},{v}" for c, v in crit)
        cell(w5, rr, 2, lab)
        cell(w5, rr, 3, f"=COUNTIFS({cs})", "#,##0")
        cell(w5, rr, 4, f'=COUNTIFS({cs},{TURN},"Sim")', "#,##0")
        cell(w5, rr, 5, f"=C{rr}-D{rr}", "#,##0")
        cell(w5, rr, 6, f"=D{rr}/C{rr}", PCT, font=f_bold)
        cell(w5, rr, 7, f"=(F{rr}-{GERAL})*100", PP)
        cell(w5, rr, 8, f"=D{rr}/D${tot}", PCT)
        cell(w5, rr, 9, f"=E{rr}/E${tot}", PCT)
        cell(w5, rr, 10, f"=D{rr}/C${tot}", PCT)
        cell(w5, rr, 11, f"=E{rr}/C${tot}", PCT)
        cell(w5, rr, 12, f"=C{rr}*D${tot}/C${tot}", "0.0")
        cell(w5, rr, 13, f"=C{rr}*E${tot}/C${tot}", "0.0")
        cell(w5, rr, 14, f"=(D{rr}-L{rr})^2/L{rr}+(E{rr}-M{rr})^2/M{rr}", "0.00")
    cell(w5, tot, 2, "Total", font=f_bold, fill=fill_tot)
    for c_, fm in zip(range(3, 15), ["#,##0", "#,##0", "#,##0", PCT, None, PCT, PCT, PCT, PCT, "0.0", "0.0", "0.00"]):
        L = w5.cell(row=1, column=c_).column_letter
        if c_ in (3, 4, 5, 8, 9, 10, 11, 12, 13, 14):
            v = f"=SUM({L}{first}:{L}{last})"
        elif c_ == 6:
            v = f"=D{tot}/C{tot}"
        else:
            v = ""
        cell(w5, tot, c_, v, fm, f_bold, fill_tot)
    # rodapé χ²
    fr = tot + 1
    labels = [("χ² (qui-quadrado)", f"=N{tot}", "0.00"), ("Graus de liberdade", f"=({len(cats)}-1)*(2-1)", "0"),
              ("p-valor", f"=CHIDIST(C{fr},C{fr+1})", "0.0000"), ("V de Cramér", f"=SQRT(C{fr}/(C{tot}*MIN({len(cats)}-1,2-1)))", "0.000"),
              ("Menor frequência esperada", f"=MIN(L{first}:M{last})", "0.0")]
    for k, (lab, f_, fm) in enumerate(labels):
        cell(w5, fr + k, 2, lab, font=f_bold); cell(w5, fr + k, 3, f_, fm, font=f_bold)
    w5.cell(row=fr + 2, column=4, value=f'=IF(C{fr+2}<0.05,"Rejeita independência (5%)","Não rejeita independência (5%)")').font = f_note
    w5.cell(row=fr + 4, column=4, value=f'=IF(C{fr+4}>=5,"OK: todas ≥ 5 (pressuposto do χ² atendido)","Atenção: esperada < 5")').font = f_note
    summary.append((name, kind, fr, crit and col, first, last))
    bar_chart(w5, f"P{r}", f"Turnover (%) por categoria — {name}", "Turnover na categoria (%)", "Categoria",
              Reference(w5, min_col=2, min_row=first, max_row=last), Reference(w5, min_col=6, min_row=first, max_row=last), "0.0%",
              color=ORANGE, w=14, h=7)
    r = fr + 5 + 2
    r = max(r, (summary[-1][4] - 2) + 17)
w5.column_dimensions["A"].width = 3; w5.column_dimensions["B"].width = 26
for c in "CDEFGHIJKLMN": w5.column_dimensions[c].width = 13
w5.freeze_panes = "C5"

# =========================================================
# E6 – Bidimensional
# =========================================================
# ordenação por V (conferida em Python)
def cramer(series):
    ct = pd.crosstab(series, y); chi, p, dof, e = stats.chi2_contingency(ct, correction=False)
    return chi, p, dof, np.sqrt(chi / (N * min(ct.shape[0] - 1, 1))), e.min()

pyband = {
    "Frequência de Viagens": df["Frequência de Viagens"], "Formação": df["Formação"], "E-Sat": df["E-Sat"], "Gênero": df["Gênero"],
    "Estado_Civil": df["Estado_Civil"], "Faz_hora_extras?": df["Faz_hora_extras?"], "Equilibrio_de_Vida": df["Equilibrio_de_Vida"],
    "Faixa etária": pd.cut(df.Idade, [17, 25, 35, 45, 60]), "Faixa tempo": pd.cut(df.Tempo_de_empresa, [-1, 2, 5, 10, 40]),
    "Faixa salarial": pd.cut(df["Salário"], [0, 3000, 5000, 10000, 20000]), "Faixa distância": pd.cut(df["Distância_do_trabalho"], [0, 5, 10, 20, 29]),
    "Ações": df["Qte_ações_da_empresa"],
}
pyres = [cramer(s) for s in pyband.values()]
order = sorted(range(len(groups)), key=lambda i: -pyres[i][3])

w6 = wb.create_sheet("E6_Bidimensional")
w6["B1"] = "Etapa 6 — Associação entre turnover e as demais variáveis"; w6["B1"].font = f_title
w6["B2"] = ("A) Variáveis qualitativas (e quantitativas categorizadas): teste χ² de independência e V de Cramér, ligados às tabelas da aba E5. "
            "Ordenado do maior para o menor V. Escala de intensidade (Cohen, gl* = 1): < 0,10 desprezível; 0,10–0,29 fraca; 0,30–0,49 moderada; ≥ 0,50 forte.")
w6["B2"].font = f_note
hdr(w6, 4, 2, ["Variável", "Tipo", "χ²", "gl", "p-valor", "V de Cramér", "Intensidade", "Significativa a 5%?", "Menor esperada", "Maior turnover (categoria)", "Turnover nessa categoria"])
arow = {}
for k, i in enumerate(order):
    name, kind, fr, _, first, last = summary[i]
    rr = 5 + k; S = "E5_Turnover_Categorias"
    arow[name] = rr
    cell(w6, rr, 2, name, font=f_bold); cell(w6, rr, 3, kind)
    cell(w6, rr, 4, f"={S}!C{fr}", "0.00"); cell(w6, rr, 5, f"={S}!C{fr+1}", "0")
    cell(w6, rr, 6, f"={S}!C{fr+2}", "0.0000"); cell(w6, rr, 7, f"={S}!C{fr+3}", "0.000", f_bold)
    cell(w6, rr, 8, f'=IF(G{rr}<0.1,"Desprezível",IF(G{rr}<0.3,"Fraca",IF(G{rr}<0.5,"Moderada","Forte")))')
    cell(w6, rr, 9, f'=IF(F{rr}<0.05,"Sim","Não")', align=center)
    cell(w6, rr, 10, f"={S}!C{fr+4}", "0.0")
    cell(w6, rr, 11, f"=INDEX({S}!$B${first}:$B${last},MATCH(MAX({S}!$F${first}:$F${last}),{S}!$F${first}:$F${last},0))")
    cell(w6, rr, 12, f"=MAX({S}!$F${first}:$F${last})", PCT)
nA = len(order)
bar_chart(w6, "N4", "Intensidade da associação com o turnover (V de Cramér)", "V de Cramér", "Variável",
          Reference(w6, min_col=2, min_row=5, max_row=4 + nA), Reference(w6, min_col=7, min_row=5, max_row=4 + nA), "0.00", w=20, h=9)
w6.cell(row=5 + nA, column=2, value="Faixas: pontos de corte escolhidos pela análise; o resultado do χ² para variáveis categorizadas depende das faixas usadas.").font = f_note

# B) quantitativas
rB = 5 + nA + 4
w6.cell(row=rB - 2, column=2, value="B) Variáveis quantitativas: comparação entre desligados (Sim) e ativos (Não)").font = f_sub
w6.cell(row=rB - 1, column=2, value=("Médias, medianas, desvios e r ponto-bisserial por fórmula (r = (média Sim − média Não) / DP populacional × √(p·q)). "
                                     "Em azul: p-valor do teste de Mann-Whitney, calculado em Python (scipy 1.18) — valor fixo. Ordenado por |r|. Intensidade pela escala de Cohen sobre |r|.")).font = f_note
hdr(w6, rB, 2, ["Variável", "n desligados", "n ativos", "Média desligados", "Média ativos", "Dif. de médias", "Dif. relativa",
                "Mediana desligados", "Mediana ativos", "DP desligados", "DP ativos", "p-valor Mann-Whitney", "r ponto-bisserial", "Leitura", "Intensidade (|r|)"])
qres = []
for name, col, kind, unit in quants:
    s = df[colname[col]]; a, b = s[y], s[~y]
    u, p = stats.mannwhitneyu(a, b); rpb = stats.pointbiserialr(y.astype(int), s)[0]
    qres.append((name, col, p, rpb))
qres.sort(key=lambda t: -abs(t[3]))
qrow = {}
for k, (name, col, p, rpb) in enumerate(qres):
    rr = rB + 1 + k; rg = R(col)
    cell(w6, rr, 2, name, font=f_bold)
    cell(w6, rr, 3, f'=COUNTIFS({TURN},"Sim",{rg},"<>")', "#,##0")
    cell(w6, rr, 4, f'=COUNTIFS({TURN},"Não",{rg},"<>")', "#,##0")
    cell(w6, rr, 5, f'=AVERAGEIFS({rg},{TURN},"Sim")', "#,##0.00")
    cell(w6, rr, 6, f'=AVERAGEIFS({rg},{TURN},"Não")', "#,##0.00")
    cell(w6, rr, 7, f"=E{rr}-F{rr}", "+#,##0.00;-#,##0.00")
    cell(w6, rr, 8, f"=G{rr}/F{rr}", "+0.0%;-0.0%")
    for cc, grp in ((9, "Sim"), (10, "Não")):
        L = w6.cell(row=rr, column=cc).coordinate
        w6[L] = ArrayFormula(L, f'=MEDIAN(IF({TURN}="{grp}",{rg}))'); w6[L].number_format = "#,##0.0"; w6[L].font = f_norm; w6[L].border = bord
    cell(w6, rr, 11, f'=SQRT(SUMPRODUCT(({TURN}="Sim")*({rg}-E{rr})^2)/(C{rr}-1))', "#,##0.00")
    cell(w6, rr, 12, f'=SQRT(SUMPRODUCT(({TURN}="Não")*({rg}-F{rr})^2)/(D{rr}-1))', "#,##0.00")
    cell(w6, rr, 13, float(f"{p:.3g}"), "0.0000", f_input)
    cell(w6, rr, 14, f"=(E{rr}-F{rr})/STDEVP({rg})*SQRT(C{rr}*D{rr})/(C{rr}+D{rr})", "+0.000;-0.000")
    cell(w6, rr, 16, f'=IF(ABS(N{rr})<0.1,"Desprezível",IF(ABS(N{rr})<0.3,"Fraca",IF(ABS(N{rr})<0.5,"Moderada","Forte")))')
    qrow[name] = rr
    cell(w6, rr, 15, f'=IF(M{rr}>=0.05,"Sem diferença significativa",IF(G{rr}<0,"Menor entre desligados","Maior entre desligados"))')
w6.column_dimensions["A"].width = 3; w6.column_dimensions["B"].width = 34; w6.column_dimensions["C"].width = 22
for c in "DEFGHIJKLMN": w6.column_dimensions[c].width = 13
w6.column_dimensions["K"].width = 24; w6.column_dimensions["O"].width = 26; w6.column_dimensions["P"].width = 16

# box-plots Sim x Não
fig, axes = plt.subplots(3, 4, figsize=(16, 10))
for ax, (name, col, p, rpb) in zip(axes.flat, qres):
    s = df[colname[col]]
    bp = ax.boxplot([s[~y], s[y]], widths=0.55, patch_artist=True, showmeans=True,
                    medianprops=dict(color="black", lw=1.8),
                    meanprops=dict(marker="D", markerfacecolor="white", markeredgecolor="black", markersize=5),
                    flierprops=dict(marker="o", markersize=3, alpha=.4, markeredgecolor="none", markerfacecolor="#" + GREY))
    for patch, c in zip(bp["boxes"], ["#" + BLUE, "#" + ORANGE]): patch.set_facecolor(c); patch.set_alpha(.55)
    ax.set_xticks([1, 2]); ax.set_xticklabels(["Ativos (Não)", "Desligados (Sim)"])
    unit = [q[3] for q in quants if q[0] == name][0]; ax.set_ylabel(unit)
    sig = "p < 0,001" if p < 0.001 else f"p = {p:.3f}".replace(".", ",")
    ax.set_title(f"{name}\nMann-Whitney: {sig}", fontweight="bold", fontsize=9)
fig.suptitle("Box-plots: desligados × ativos (losango = média)  —  ordenado pela força da associação", fontsize=12, fontweight="bold")
fig.tight_layout(rect=[0, 0, 1, .95]); fig.savefig(f"{IMG}/boxplots_turnover.png", dpi=90); plt.close(fig)
im = XLImage(f"{IMG}/boxplots_turnover.png"); im.width, im.height = 1100, 690
w6.add_image(im, f"B{rB + len(qres) + 3}")


# =========================================================
# Classificação consolidada da relação com o turnover
# =========================================================
wc = wb.create_sheet("E6_Classificacao")
wc["B1"] = "Classificação da relação entre o turnover e cada variável"; wc["B1"].font = f_title
wc["B2"] = ("Qualitativas: V de Cramér (aba E6, parte A). Quantitativas: |r| ponto-bisserial com a variável original (aba E6, parte B). "
            "Ambas variam de 0 (sem relação) a 1. Escala de Cohen: < 0,10 desprezível; 0,10–0,29 fraca; 0,30–0,49 moderada; ≥ 0,50 forte.")
wc["B2"].font = f_note
wc["B3"] = "Relação estatística não implica causa. V e |r| são medidas diferentes; a comparação entre elas é aproximada."
wc["B3"].font = f_note
hdr(wc, 5, 2, ["Posição", "Variável", "Tipo", "Medida", "Intensidade (0 a 1)", "p-valor", "Significativa a 5%?", "Classificação da relação", "Onde o turnover é maior"])
items = []
for i in range(7):
    nm = groups[i][0]; items.append((pyres[i][3], nm, groups[i][1], "V de Cramér", arow[nm], "A"))
for nm, col, p, rpb in qres:
    items.append((abs(rpb), nm, "Quantitativa", "|r| ponto-bisserial", qrow[nm], "B"))
items.sort(key=lambda t: -t[0])
E6 = "E6_Bidimensional"
for k, (_, nm, tp, med, row, part) in enumerate(items):
    rr = 6 + k
    cell(wc, rr, 2, k + 1, align=center); cell(wc, rr, 3, nm, font=f_bold); cell(wc, rr, 4, tp); cell(wc, rr, 5, med)
    if part == "A":
        cell(wc, rr, 6, f"={E6}!G{row}", "0.000", f_bold); cell(wc, rr, 7, f"={E6}!F{row}", "0.0000")
        cell(wc, rr, 10, f'={E6}!K{row}&" ("&TEXT({E6}!L{row},"0.0%")&" de turnover)"')
    else:
        cell(wc, rr, 6, f"=ABS({E6}!N{row})", "0.000", f_bold); cell(wc, rr, 7, f"={E6}!M{row}", "0.0000", f_input)
        cell(wc, rr, 10, f'=IF({E6}!M{row}>=0.05,"Sem diferença relevante",IF({E6}!N{row}<0,"Valores menores entre desligados","Valores maiores entre desligados"))')
    cell(wc, rr, 8, f'=IF(G{rr}<0.05,"Sim","Não")', align=center)
    cell(wc, rr, 9, f'=IF(H{rr}="Não","Sem relação (não significativa)",IF(F{rr}<0.1,"Desprezível",IF(F{rr}<0.3,"Fraca",IF(F{rr}<0.5,"Moderada","Forte"))))', font=f_bold)
nC = len(items)
wc.cell(row=7 + nC, column=2, value="Em azul: p-valor do teste de Mann-Whitney (Python), valor fixo. Demais células são fórmulas ligadas à aba E6_Bidimensional.").font = f_note
bar_chart(wc, "L5", "Intensidade da relação com o turnover (V de Cramér ou |r|)", "Intensidade (0 a 1)", "Variável",
          Reference(wc, min_col=3, min_row=6, max_row=5 + nC), Reference(wc, min_col=6, min_row=6, max_row=5 + nC), "0.00", w=24, h=10)
for c, wdt in zip("ABCDEFGHIJ", [3, 8, 30, 20, 20, 14, 11, 13, 28, 46]): wc.column_dimensions[c].width = wdt

# =========================================================
# Medidas quantitativas (layout pedido pelo Ed)
# =========================================================
wq = wb.create_sheet("Medidas_Quantitativas")
wq["B1"] = "Medidas-resumo das variáveis quantitativas"; wq["B1"].font = f_title
wq["B2"] = "Fórmulas sobre a aba Base (n = 1.470). Desvio-padrão amostral (DESVPAD); quartis pelo método inclusivo (QUARTIL)."; wq["B2"].font = f_note
hdr(wq, 4, 2, ["Variável", "Média", "Mediana", "Mínimo", "Máximo", "Desvio Padrão", "Q1", "Q3"])
qlist = [("Idade", "C"), ("Distância do trabalho", "E"), ("Salário", "J"), ("Qte Empresas Trabalhadas", "K"), ("% de Aumento", "M"),
         ("Qte Ações da Empresa", "N"), ("Tempo de Carreira", "O"), ("Horas de Treinamento", "P"), ("Tempo de empresa", "R"),
         ("Anos no mesmo Cargo", "S"), ("Anos desde a última Promoção", "T"), ("Anos com o mesmo chefe", "U")]
for i, (nm, col) in enumerate(qlist):
    rr = 5 + i; rg = R(col)
    cell(wq, rr, 2, nm, font=f_bold)
    for j, (f_, fm) in enumerate([(f"=AVERAGE({rg})", "#,##0.00"), (f"=MEDIAN({rg})", "#,##0.0"), (f"=MIN({rg})", "#,##0"), (f"=MAX({rg})", "#,##0"),
                                  (f"=STDEV({rg})", "#,##0.00"), (f"=QUARTILE({rg},1)", "#,##0.0"), (f"=QUARTILE({rg},3)", "#,##0.0")]):
        cell(wq, rr, 3 + j, f_, fm)
wq.column_dimensions["A"].width = 3; wq.column_dimensions["B"].width = 30
for c in "CDEFGHI": wq.column_dimensions[c].width = 14

# =========================================================
# Qualitativas: frequência, saídas, turnover, odds, WOE e IV
# =========================================================
wv = wb.create_sheet("Qualitativas_IV")
wv["B1"] = "Variáveis qualitativas × turnover: %Freq, %Saída, %Ficaram, %turnover, ODDS e IV"; wv["B1"].font = f_title
leg = [
 "Layout e definições conforme a tabela de referência do Ed (Frequência de viagens). Não = ficou; Sim = deixou a empresa.",
 "%Freq = total da categoria / 1.470.   %Saída = Sim da categoria / total de Sim (237).   %Ficaram = Não da categoria / total de Não (1.233).",
 "%turnover = Sim da categoria / total da categoria.   ODDS = %Saída / %Ficaram.   IV = (%Saída − %Ficaram) × ln(ODDS); IV da variável = soma das categorias.",
 "Poder de separação pelo IV: < 0,02 sem poder; 0,02–0,10 fraco; 0,10–0,30 médio; 0,30–0,50 forte; > 0,50 muito forte (verificar).",
]
for i, t in enumerate(leg): wv.cell(row=2 + i, column=2, value=t).font = f_note
hv = ["Não", "Sim", "Total Geral", "%Freq", "%Saida", "%Ficaram", "%turnover", "ODDS", "IV"]
pct0 = "0%"
r = 7; ivrows = []
for name, col, kind, cats in quals[1:]:
    cats_sorted = sorted(cats, key=lambda c: c.lower())
    wv.cell(row=r, column=2, value=f"{name}  ({'qualitativa binária' if len(cats) == 2 else 'qualitativa'})").font = f_sub
    cell(wv, r + 1, 2, "Deixou a empresa?", font=f_head, fill=fill_head, align=center)
    hdr(wv, r + 1, 3, hv)
    first = r + 2; last = first + len(cats) - 1; tot = last + 1
    for i, cat in enumerate(cats_sorted):
        rr = first + i
        cell(wv, rr, 2, cat)
        cell(wv, rr, 3, f'=COUNTIFS({R(col)},"{cat}",{TURN},"Não")', "#,##0")
        cell(wv, rr, 4, f'=COUNTIFS({R(col)},"{cat}",{TURN},"Sim")', "#,##0")
        cell(wv, rr, 5, f"=C{rr}+D{rr}", "#,##0")
        cell(wv, rr, 6, f"=E{rr}/E${tot}", pct0)
        cell(wv, rr, 7, f"=D{rr}/D${tot}", pct0)
        cell(wv, rr, 8, f"=C{rr}/C${tot}", pct0)
        cell(wv, rr, 9, f"=D{rr}/E{rr}", pct0, font=f_bold)
        cell(wv, rr, 10, f"=G{rr}/H{rr}", "0.00")
        cell(wv, rr, 11, f"=(G{rr}-H{rr})*LN(J{rr})", "0.000")
    cell(wv, tot, 2, "Total Geral", font=f_bold, fill=fill_tot)
    for c_, f_, fm in [(3, f"=SUM(C{first}:C{last})", "#,##0"), (4, f"=SUM(D{first}:D{last})", "#,##0"), (5, f"=SUM(E{first}:E{last})", "#,##0"),
                       (6, "", None), (7, "", None), (8, "", None), (9, f"=D{tot}/E{tot}", pct0), (10, "", None),
                       (11, f"=SUM(K{first}:K{last})", "0.000")]:
        cell(wv, tot, c_, f_, fm, f_bold, fill_tot)
    x = wv.cell(row=tot, column=12, value=f'=IF(K{tot}<0.02,"sem poder de separação",IF(K{tot}<0.1,"poder fraco de separação",IF(K{tot}<0.3,"poder médio de separação",IF(K{tot}<=0.5,"poder forte de separação","poder muito forte de separação (verificar)"))))')
    x.font = Font(name=F, size=10, bold=True, color=ORANGE)
    ivrows.append((name, "qualitativa binária" if len(cats) == 2 else "qualitativa", first, last, tot))
    bar_chart(wv, f"N{r}", f"%turnover por categoria — {name}", "%turnover", "Categoria",
              Reference(wv, min_col=2, min_row=first, max_row=last), Reference(wv, min_col=9, min_row=first, max_row=last), "0%",
              color=ORANGE, w=12, h=5.5)
    r = max(tot + 3, r + 12)
r += 1
wv.cell(row=r, column=2, value="Resumo: poder de separação de cada variável (ordenado pelo IV)").font = f_sub
hdr(wv, r + 1, 2, ["Variável", "Tipo", "IV", "Poder de separação", "Forte ou fraca?", "Categoria com maior %turnover", "%turnover nessa categoria"])
def iv_py(col):
    c = {"D": "Frequência de Viagens", "F": "Formação", "G": "E-Sat", "H": "Gênero", "I": "Estado_Civil", "L": "Faz_hora_extras?", "Q": "Equilibrio_de_Vida"}[col]
    ct = pd.crosstab(df[c], y); ps = ct[True] / ct[True].sum(); pn = ct[False] / ct[False].sum()
    return float(((ps - pn) * np.log(ps / pn)).sum())
ivvals = {q[0]: iv_py(q[1]) for q in quals[1:]}
ivrows.sort(key=lambda t: -ivvals[t[0]])
for k, (name, tp, first, last, tot) in enumerate(ivrows):
    rr = r + 2 + k
    cell(wv, rr, 2, name, font=f_bold); cell(wv, rr, 3, tp)
    cell(wv, rr, 4, f"=K{tot}", "0.000", f_bold); cell(wv, rr, 5, f"=L{tot}")
    cell(wv, rr, 6, f'=IF(D{rr}>=0.3,"Forte",IF(D{rr}>=0.1,"Média","Fraca"))', font=f_bold, align=center)
    cell(wv, rr, 7, f"=INDEX($B${first}:$B${last},MATCH(MAX($I${first}:$I${last}),$I${first}:$I${last},0))")
    cell(wv, rr, 8, f"=MAX($I${first}:$I${last})", PCT)
ivsum = (r + 2, r + 1 + len(ivrows))
bar_chart(wv, f"J{r}", "Information Value (IV) por variável qualitativa", "IV", "Variável",
          Reference(wv, min_col=2, min_row=ivsum[0], max_row=ivsum[1]), Reference(wv, min_col=4, min_row=ivsum[0], max_row=ivsum[1]), "0.000", w=18, h=8)
wv.cell(row=ivsum[1] + 2, column=2, value="'Forte ou fraca?': Forte se IV ≥ 0,30; Média se 0,10 ≤ IV < 0,30; Fraca se IV < 0,10. Associação não implica causa.").font = f_note
wv.column_dimensions["A"].width = 3; wv.column_dimensions["B"].width = 24
for c in "CDEFGHIJK": wv.column_dimensions[c].width = 11
wv.column_dimensions["C"].width = 20; wv.column_dimensions["E"].width = 22; wv.column_dimensions["F"].width = 16
wv.column_dimensions["G"].width = 26; wv.column_dimensions["H"].width = 22; wv.column_dimensions["L"].width = 30

wr = wb.create_sheet("Resumo")
wr["B1"] = "Análise de turnover — resumo dos achados (Etapas 1 a 6)"; wr["B1"].font = f_title
linhas = [
 ("Base e definição", None),
 ("1.470 funcionários, 21 variáveis, sem valores ausentes nem IDs repetidos. Desligado = 'Funcionário_deixou_a_empresa' = Sim (saiu recentemente).", 0),
 ("Turnover geral: 237 / 1.470 = 16,1% (aba E4). Departamento e cargo não existem na base, logo não há turnover por essas dimensões.", 0),
 ("Classificação (Etapa 1)", None),
 ("3 qualitativas binárias (turnover, gênero, hora extra), 6 qualitativas (inclui ID) e 12 quantitativas.", 0),
 ("Perfil do quadro (Etapas 2 e 3)", None),
 ("Predominam homens (60%), casados (45,8%), com ensino superior (38,9%), que viajam raramente (71,0%) e não fazem hora extra (71,7%).", 0),
 ("Idade média 36,9 anos (mediana 36); tempo de empresa mediano 5 anos; salário mediano 4.919 com forte assimetria à direita (114 atípicos acima de 16.581).", 0),
 ("Variáveis de tempo (empresa, carreira, promoção) também são assimétricas à direita, com média acima da mediana e vários valores atípicos.", 0),
 ("Associação com o turnover (Etapas 5 e 6)", None),
 ("Hora extra é a associação mais forte: 30,5% de turnover entre quem faz hora extra × 10,4% entre quem não faz (V = 0,25).", 0),
 ("Grupo seguinte (V ≈ 0,20–0,21): pouco tempo de empresa (0–2 anos: 29,8%), salário até 3.000 (28,6%), nenhuma ação da empresa (24,4%) e idade 18–25 (35,8%).", 0),
 ("Também significativas, porém mais fracas: solteiros (25,5%), quem viaja frequentemente (24,9%), satisfação baixa (25,4%) e equilíbrio de vida ruim (31,3%).", 0),
 ("Sem associação significativa a 5%: gênero (H 17,0% × M 14,8%) e formação; % de aumento e nº de empresas anteriores também não diferem entre os grupos.", 0),
 ("Desligados têm, em média, menos tempo de carreira, de empresa, de cargo e com o mesmo chefe, salário cerca de 30% menor e são cerca de 4 anos mais jovens.", 0),
 ("Classificação da relação (aba E6_Classificacao): Fraca para hora extra, estado civil, tempo de carreira, anos no cargo, salário, idade, anos com o chefe, ações, tempo de empresa, viagens, E-Sat e equilíbrio de vida.", 0),
 ("Desprezível: distância, horas de treinamento e anos desde a última promoção. Sem relação significativa (p ≥ 0,05): gênero, formação, % de aumento e nº de empresas anteriores.", 0),
 ("Todas as associações são de intensidade fraca pela escala de Cohen (V < 0,30). São associações estatísticas, não relações de causa e efeito;", 0),
 ("várias variáveis se sobrepõem (idade, carreira, tempo de empresa e salário caminham juntos), então seus efeitos não são independentes.", 0),
 ("Suposições adotadas", None),
 ("H = homem e M = mulher. 'Horas de treinamento' (0–6) tratada como discreta; pode ser nº de treinamentos. Faixas de idade, tempo, salário e distância definidas pela análise.", 0),
 ("A taxa é a proporção de desligados na base; sem datas não é possível calcular turnover mensal/anual clássico.", 0),
 ("Planilha1: inconsistências já encontradas (para a Etapa 7, não corrigidas aqui)", None),
 ("B7 usa =B4/B5 (237/1.233 = 19,2%): denominador errado; o correto é B4/B6 = 16,1%.", 0),
 ("Frequência de viagens: as freq. relativas estão trocadas entre as linhas (ex.: 'Viaja frequentemente' mostra 10,2%, que é o % de 'Não viaja'; o correto é 18,8%).", 0),
 ("M13 (DP de Anos com o mesmo chefe) = 3,17; o valor correto é 3,57. M12 está gravado como texto ('3.22'). J19 contém o texto 'Base!K8:K1477' solto.", 0),
 ("Várias medidas (linhas 5 a 13 e J2, O2) estão digitadas, não calculadas por fórmula; os demais valores digitados conferem com os recalculados.", 0),
 ("Abas", None),
 ("Metadados (com Tipo de variável) · E2 Qualitativas · E3 Quantitativas · E4 Turnover · E5 Turnover por categoria · E6 Bidimensional · Base (cópia dos dados).", 0),
]
r = 3
for t, lvl in linhas:
    c = wr.cell(row=r, column=2, value=t if lvl is None else "• " + t)
    c.font = f_sub if lvl is None else f_norm
    if lvl is None and r > 3: r += 0
    r += 1
    if lvl is None: pass
wr.column_dimensions["A"].width = 3; wr.column_dimensions["B"].width = 160

wb._sheets = [wb[n] for n in ["Resumo", "Medidas_Quantitativas", "Qualitativas_IV", "Metadados", "E2_Qualitativas", "E3_Quantitativas", "E4_Turnover", "E5_Turnover_Categorias", "E6_Bidimensional", "E6_Classificacao", "Base"]]
wb.active = 0
wb.save(OUT)
print("ok", OUT, [summary[i][0] for i in order])

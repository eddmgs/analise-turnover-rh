"""Gera os gráficos do README a partir de dados/Base_RH.xlsx.

Uso (na raiz do repositório):
    pip install -r requirements.txt
    python scripts/gerar_graficos.py
As imagens são salvas em imagens/.
"""
from pathlib import Path
from decimal import Decimal, ROUND_HALF_UP
import numpy as np
import pandas as pd
from scipy import stats
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

RAIZ = Path(__file__).resolve().parents[1]
SRC = RAIZ / "dados" / "Base_RH.xlsx"
OUT = RAIZ / "imagens"; OUT.mkdir(exist_ok=True)

INK, BODY, BAR, ACC, MUTED, GRID = "#14213D", "#4A5568", "#5B6E92", "#D9692B", "#B8C2D1", "#E2DED3"
plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 11, "axes.edgecolor": GRID, "axes.labelcolor": BODY,
    "xtick.color": BODY, "ytick.color": BODY, "axes.titlecolor": INK, "axes.titlesize": 12,
    "axes.titleweight": "bold", "axes.spines.top": False, "axes.spines.right": False,
    "figure.facecolor": "white", "axes.facecolor": "white",
})

df = pd.read_excel(SRC, sheet_name="Base", header=6)
y = df["Funcionário_deixou_a_empresa"].eq("Sim")
N, MEDIA = len(df), y.mean()

def br(x, d=1):
    # arredondamento "meio para cima", como no Excel (31,25% -> 31,3%)
    x = float(Decimal(repr(float(x))).quantize(Decimal(1).scaleb(-d), rounding=ROUND_HALF_UP))
    return f"{x:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")

def pct(x):
    return br(100 * x) + "%"

faixas = {
    "Faixa etária": (pd.cut(df["Idade"], [17, 25, 35, 45, 60], labels=["18 a 25", "26 a 35", "36 a 45", "46 a 60"])),
    "Tempo de empresa": pd.cut(df["Tempo_de_empresa"], [-1, 2, 5, 10, 40], labels=["0 a 2", "3 a 5", "6 a 10", "11 ou +"]),
    "Faixa salarial": pd.cut(df["Salário"], [0, 3000, 5000, 10000, 20000],
                             labels=["Até 3.000", "3.001 a 5.000", "5.001 a 10.000", "Acima de 10.000"]),
    "Distância do trabalho": pd.cut(df["Distância_do_trabalho"], [0, 5, 10, 20, 29], labels=["1 a 5", "6 a 10", "11 a 20", "21 a 29"]),
}
ORDEM = {
    "Faz_hora_extras?": ["Sim", "Não"],
    "Equilibrio_de_Vida": ["Ruim", "Bom", "Muito bom", "Excelente"],
    "E-Sat": ["Baixo", "Médio", "Alto", "Muito Alto"],
    "Frequência de Viagens": ["Viaja frequentemente", "Viaja raramente", "Não viaja"],
    "Estado_Civil": ["Solteiro", "Casado", "Divorciado"],
    "Formação": ["Ensino Médio", "Ensino Técnico", "Ensino Superior", "Mestrado", "Doutorado"],
    "Gênero": ["H", "M"],
}

def taxa(serie, ordem=None):
    t = pd.crosstab(serie, y, dropna=False)
    t = t.reindex(ordem) if ordem is not None else t
    return pd.DataFrame({"n": t.sum(axis=1), "saidas": t[True], "taxa": t[True] / t.sum(axis=1)})

def cramer(serie):
    ct = pd.crosstab(serie, y)
    chi, p, _, _ = stats.chi2_contingency(ct, correction=False)
    return np.sqrt(chi / (N * min(ct.shape[0] - 1, ct.shape[1] - 1))), p

def barras_turnover(ax, tab, titulo, rotulos=None):
    cats = [f"{c}\nn = {br(n, 0)}" for c, n in zip(rotulos or [str(c) for c in tab.index], tab["n"])]
    cores = [ACC if t > MEDIA else BAR for t in tab["taxa"]]
    ax.bar(cats, tab["taxa"], color=cores, width=0.6, edgecolor="white", linewidth=2)
    for i, (t, n) in enumerate(zip(tab["taxa"], tab["n"])):
        ax.text(i, t + 0.01, pct(t), ha="center", va="bottom", color=INK, fontweight="bold", zorder=5, bbox=dict(facecolor="white", edgecolor="none", pad=1))
    ax.axhline(MEDIA, color=INK, ls="--", lw=1)
    ax.text(0.99, 0.99, f"- - -  média geral {pct(MEDIA)}", transform=ax.transAxes, ha="right", va="top", fontsize=9, color=INK)
    ax.set_ylim(0, max(0.42, tab["taxa"].max() + 0.08)); ax.set_title(titulo, loc="left")
    ax.set_ylabel("% de desligados no grupo"); ax.yaxis.set_major_formatter(lambda v, _: f"{v*100:.0f}%")
    ax.grid(axis="y", color=GRID, lw=0.6); ax.set_axisbelow(True)

def salvar(fig, nome, nota=None):
    if nota:
        fig.text(0.01, -0.01, nota, fontsize=8.5, color=BODY, ha="left", va="top")
    fig.savefig(OUT / nome, dpi=130, bbox_inches="tight"); plt.close(fig)

FONTE = "Fonte: Base_RH.xlsx (1.470 funcionários). Laranja = acima da média geral de turnover."

# 1. Turnover geral
fig, ax = plt.subplots(figsize=(8, 2.2))
ax.barh([0], [1 - MEDIA], color=MUTED, height=0.5, edgecolor="white", linewidth=2)
ax.barh([0], [MEDIA], left=[1 - MEDIA], color=ACC, height=0.5, edgecolor="white", linewidth=2)
ax.text((1 - MEDIA) / 2, 0, f"Permanecem: {br((~y).sum(),0)} ({pct(1-MEDIA)})", ha="center", va="center", color=INK, fontweight="bold")
ax.text(1 - MEDIA / 2, 0, f"Saíram: {y.sum()}\n({pct(MEDIA)})", ha="center", va="center", color="white", fontweight="bold", fontsize=10)
ax.set_xlim(0, 1); ax.axis("off")
ax.set_title(f"Turnover geral: {y.sum()} desligados ÷ {br(N,0)} funcionários = {pct(MEDIA)}", loc="left")
salvar(fig, "01_turnover_geral.png")

# 2. Perfil qualitativo (frequência relativa)
fig, axs = plt.subplots(2, 3, figsize=(13, 7))
perfil = [("Gênero", "Gênero", {"H": "Homens", "M": "Mulheres"}), ("Estado_Civil", "Estado civil", None),
          ("Formação", "Formação", None), ("Frequência de Viagens", "Frequência de viagens", None),
          ("Faz_hora_extras?", "Faz hora extra?", None), ("E-Sat", "Satisfação com o clima (E-Sat)", None)]
for ax, (col, tit, mapa) in zip(axs.flat, perfil):
    fr = df[col].value_counts(normalize=True).sort_values()
    labels = [mapa.get(c, c) if mapa else c for c in fr.index]
    cores = [ACC if c == fr.idxmax() else BAR for c in fr.index]
    ax.barh(labels, fr.values, color=cores, height=0.6, edgecolor="white", linewidth=2)
    for i, v in enumerate(fr.values):
        ax.text(v + 0.01, i, pct(v), va="center", color=INK, fontsize=10)
    ax.set_xlim(0, 1); ax.set_title(tit, loc="left"); ax.xaxis.set_major_formatter(lambda v, _: f"{v*100:.0f}%")
    ax.set_xlabel("% do quadro")
fig.suptitle("Perfil do quadro: maioria de homens, casados, com ensino superior e sem hora extra",
             x=0.01, ha="left", fontweight="bold", color=INK, fontsize=13)
fig.tight_layout(rect=[0, 0.03, 1, 0.96])
salvar(fig, "02_perfil_qualitativas.png", "Fonte: Base_RH.xlsx (n = 1.470). Laranja = categoria predominante.")

# 3. Box-plots das quantitativas
quant = [("Idade", "Idade (anos)"), ("Salário", "Salário mensal"), ("Tempo_de_empresa", "Tempo de empresa (anos)"),
         ("Tempo_de_carreira", "Tempo de carreira (anos)"), ("Anos_no_mesmo_cargo", "Anos no mesmo cargo"),
         ("Distância_do_trabalho", "Distância do trabalho")]
fig, axs = plt.subplots(2, 3, figsize=(13, 7))
for ax, (col, tit) in zip(axs.flat, quant):
    ax.boxplot(df[col], orientation="horizontal", widths=0.5, patch_artist=True,
               boxprops=dict(facecolor="#DCE2EC", color=BAR), medianprops=dict(color=ACC, lw=2),
               whiskerprops=dict(color=BAR), capprops=dict(color=BAR),
               flierprops=dict(marker="o", markersize=4, markerfacecolor="white", markeredgecolor=BAR))
    ax.set_yticks([]); ax.set_title(tit, loc="left")
    ax.text(0.99, 0.95, f"média {br(df[col].mean())} · mediana {br(df[col].median(),0)}",
            transform=ax.transAxes, ha="right", va="top", fontsize=9, color=BODY)
fig.suptitle("Distribuição das variáveis quantitativas: salário e tempos são assimétricos à direita",
             x=0.01, ha="left", fontweight="bold", color=INK, fontsize=13)
fig.tight_layout(rect=[0, 0.03, 1, 0.96])
salvar(fig, "03_boxplots_quantitativas.png", "Fonte: Base_RH.xlsx (n = 1.470). Linha laranja = mediana; círculos = valores atípicos (1,5 × AIQ).")

# 4. Ranking V de Cramér
rank = {"Faz hora extra": df["Faz_hora_extras?"], "Tempo de empresa": faixas["Tempo de empresa"],
        "Faixa salarial": faixas["Faixa salarial"], "Ações da empresa": df["Qte_ações_da_empresa"],
        "Faixa etária": faixas["Faixa etária"], "Estado civil": df["Estado_Civil"],
        "Frequência de viagens": df["Frequência de Viagens"], "Satisfação com o clima": df["E-Sat"],
        "Equilíbrio de vida": df["Equilibrio_de_Vida"], "Distância do trabalho": faixas["Distância do trabalho"],
        "Formação": df["Formação"], "Gênero": df["Gênero"]}
res = sorted(((k, *cramer(s)) for k, s in rank.items()), key=lambda r: r[1])
fig, ax = plt.subplots(figsize=(9, 6))
cores = [ACC if (v >= 0.10 and p < 0.05) else MUTED for _, v, p in res]
ax.barh([r[0] for r in res], [r[1] for r in res], color=cores, height=0.6, edgecolor="white", linewidth=2)
for i, (_, v, p) in enumerate(res):
    ax.text(v + 0.004, i, br(v, 2) + ("" if p < 0.05 else "  (n.s.)"), va="center", color=INK, fontsize=10)
ax.set_xlim(0, 0.30); ax.xaxis.set_major_formatter(lambda v, _: br(v, 2)); ax.set_xlabel("V de Cramér (0 = sem associação; 1 = associação total)")
ax.set_title("Hora extra é a variável mais associada à saída", loc="left")
salvar(fig, "04_ranking_v_cramer.png", "Laranja: associação fraca e significativa (V ≥ 0,10; p < 0,05). Cinza: desprezível ou não significativa (n.s.).\n"
       "Variáveis numéricas agrupadas em faixas para o teste qui-quadrado.")

# 5. Hora extra
fig, ax = plt.subplots(figsize=(6.5, 4.5))
barras_turnover(ax, taxa(df["Faz_hora_extras?"], ORDEM["Faz_hora_extras?"]), "Quem faz hora extra sai três vezes mais",
                ["Faz hora extra", "Não faz"])
salvar(fig, "05_turnover_hora_extra.png", FONTE)

# 6-8. Pares de gráficos
def painel(nome, itens, titulo):
    fig, axs = plt.subplots(1, len(itens), figsize=(5.2 * len(itens), 4.6))
    for ax, (serie, ordem, tit, rot) in zip(np.atleast_1d(axs), itens):
        barras_turnover(ax, taxa(serie, ordem), tit, rot)
        ax.tick_params(axis="x", labelsize=9.5)
    fig.suptitle(titulo, x=0.01, ha="left", fontweight="bold", color=INK, fontsize=13)
    fig.tight_layout(rect=[0, 0.04, 1, 0.95]); salvar(fig, nome, FONTE)

painel("06_turnover_inicio_carreira.png",
       [(faixas["Tempo de empresa"], None, "Por tempo de empresa (anos)", None),
        (faixas["Faixa etária"], None, "Por faixa etária (anos)", None)],
       "O risco se concentra nos primeiros anos de casa e nos mais jovens")
painel("07_turnover_remuneracao.png",
       [(faixas["Faixa salarial"], None, "Por faixa salarial mensal", ["Até 3 mil", "3 a 5 mil", "5 a 10 mil", "Acima de 10 mil"]),
        (df["Qte_ações_da_empresa"], [0, 1, 2, 3], "Por lotes de ações da empresa", ["Nenhum", "1 lote", "2 lotes", "3 lotes"])],
       "Salário mais baixo e ausência de ações acompanham mais saídas")
painel("08_turnover_bem_estar.png",
       [(df["Equilibrio_de_Vida"], ORDEM["Equilibrio_de_Vida"], "Equilíbrio de vida", None),
        (df["E-Sat"], ORDEM["E-Sat"], "Satisfação com o clima", None),
        (df["Frequência de Viagens"], ORDEM["Frequência de Viagens"], "Frequência de viagens", ["Frequente", "Rara", "Não viaja"])],
       "Equilíbrio de vida ruim, clima baixo e viagens frequentes também pesam")

# 9. Fatores combinados
fatores = (df["Faz_hora_extras?"].eq("Sim").astype(int) + df["Tempo_de_empresa"].le(2).astype(int)
           + df["Salário"].le(3000).astype(int) + df["Qte_ações_da_empresa"].eq(0).astype(int))
fig, ax = plt.subplots(figsize=(8, 4.8))
barras_turnover(ax, taxa(fatores, [0, 1, 2, 3, 4]), "Sozinhos os fatores são fracos; somados, o risco dispara",
                ["0 fatores", "1 fator", "2 fatores", "3 fatores", "4 fatores"])
ax.set_ylim(0, 0.92)
salvar(fig, "09_fatores_combinados.png", "Fatores: faz hora extra · até 2 anos de empresa · salário até 3.000 · nenhum lote de ações.\n" + FONTE)

# 10. Box-plots desligados x ativos
fig, axs = plt.subplots(2, 3, figsize=(13, 7))
for ax, (col, tit) in zip(axs.flat, quant):
    dados = [df.loc[~y, col], df.loc[y, col]]
    bp = ax.boxplot(dados, orientation="horizontal", widths=0.55, patch_artist=True, tick_labels=["Ficaram", "Saíram"],
                    medianprops=dict(color=INK, lw=2), whiskerprops=dict(color=BAR), capprops=dict(color=BAR),
                    flierprops=dict(marker="o", markersize=3, markerfacecolor="white", markeredgecolor=BAR))
    for patch, c in zip(bp["boxes"], ["#DCE2EC", "#F4C7A8"]):
        patch.set_facecolor(c); patch.set_edgecolor(BAR)
    p = stats.mannwhitneyu(*dados).pvalue
    ax.set_title(tit, loc="left")
    ax.text(0.99, 0.97, f"medianas {br(dados[1].median(),0)} × {br(dados[0].median(),0)} · p {'< 0,001' if p < 0.001 else '= ' + br(p, 3)}",
            transform=ax.transAxes, ha="right", va="top", fontsize=9, color=BODY)
fig.suptitle("Quem saiu é mais jovem, ganha menos e tem menos tempo de casa",
             x=0.01, ha="left", fontweight="bold", color=INK, fontsize=13)
fig.tight_layout(rect=[0, 0.03, 1, 0.96])
salvar(fig, "10_boxplots_saiu_vs_ficou.png", "Medianas: saíram × ficaram. p-valor do teste de Mann-Whitney. Fonte: Base_RH.xlsx.")

print("Imagens salvas em", OUT)

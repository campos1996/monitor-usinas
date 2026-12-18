"""
Dispersão de indicadores – Usinas de Açúcar e Etanol
Gráfico único no estilo ggplot2 (theme_bw), com tendência linear e leitura estatística dos dados.

Fonte de dados: data/Base_Dados_Usinas.xlsx (abas "Dados" e "Cadastro").
Funciona como app próprio (streamlit run dispersao.py) ou como página dentro da pasta pages/.
"""
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from scipy import stats

st.set_page_config(page_title="Dispersão · Usinas", page_icon="🌾", layout="wide")

# Procura a planilha ao lado do arquivo ou uma pasta acima (quando estiver em pages/)
_AQUI = Path(__file__).resolve().parent
ARQUIVO = next((p for p in (_AQUI / "data" / "Base_Dados_Usinas.xlsx",
                            _AQUI.parent / "data" / "Base_Dados_Usinas.xlsx") if p.exists()),
               _AQUI / "data" / "Base_Dados_Usinas.xlsx")

# --------------------------------------------------------------------------------------
# Estilo (inspirado no theme_bw do ggplot2)
# --------------------------------------------------------------------------------------
FONTE = "Helvetica, Arial, sans-serif"
TINTA = "#1A1A1A"          # texto principal
TINTA_2 = "#595959"        # subtítulo, eixos
GRADE = "#EBEBEB"          # linhas de grade
BORDA = "#333333"          # moldura do painel
PONTO = "#3D3D3D"          # pontos sem classificação
ACIMA = "#2C7FB8"          # acima do esperado pela tendência
ABAIXO = "#D95F0E"         # abaixo do esperado pela tendência
FAIXA = "rgba(120,120,120,0.18)"  # intervalo de confiança (geom_smooth)

COLUNAS_DADOS = {
    "Usina": "usina", "Data Base": "data_base",
    "Ativo Total (R$ MM)": "ativo", "Patrimônio Líquido (R$ MM)": "pl",
    "Receita Líquida (R$ MM)": "receita", "Margem de Contribuição (R$ MM)": "mc",
    "Lucro Líquido (R$ MM)": "ll", "EBITDA (R$ MM)": "ebitda", "Endividamento (R$ MM)": "divida",
    "Net Debt / EBITDA (x)": "nd_ebitda", "EBITDA / Lucro Líquido (x)": "ebitda_ll",
    "Índice de Liquidez (x)": "liquidez", "Volume de Moagem (mil t)": "moagem",
    "% Cana Própria": "cana_propria", "ATR (kg/t)": "atr", "TCH (t/ha)": "tch",
    "Mix Açúcar (%)": "mix_acucar", "Mix Etanol (%)": "mix_etanol",
    "Açúcar (mil t)": "acucar", "Etanol (mil m³)": "etanol", "Energia (mil MWh)": "energia",
}
COLUNAS_CADASTRO = {
    "Usina": "usina", "Unidades": "unidades", "Região": "regiao",
    "Idade do Canavial (anos)": "idade_canavial", "Mecanizada (%)": "mecanizada",
    "Capacidade de Moagem (mil t)": "capacidade",
}
# chave -> (rótulo, formato)
IND = {
    "ativo": ("Ativo Total (R$ MM)", "mm"), "pl": ("Patrimônio Líquido (R$ MM)", "mm"),
    "pl_ativo": ("PL / Ativo (%)", "pct"), "receita": ("Receita Líquida (R$ MM)", "mm"),
    "mc": ("Margem de Contribuição (R$ MM)", "mm"), "mc_pct": ("Margem de Contribuição (%)", "pct"),
    "ll": ("Lucro Líquido (R$ MM)", "mm"), "ml_pct": ("Margem Líquida (%)", "pct"),
    "ebitda": ("EBITDA (R$ MM)", "mm"), "ebitda_pct": ("Margem EBITDA (%)", "pct"),
    "divida": ("Endividamento (R$ MM)", "mm"), "nd_ebitda": ("Net Debt / EBITDA (x)", "x"),
    "ebitda_ll": ("EBITDA / Lucro Líquido (x)", "x"), "liquidez": ("Índice de Liquidez (x)", "x"),
    "capacidade": ("Capacidade de Moagem (mil t)", "num"), "moagem": ("Volume de Moagem (mil t)", "num"),
    "cana_propria": ("% Cana Própria", "pct"), "atr": ("ATR (kg/t)", "num2"), "tch": ("TCH (t/ha)", "num2"),
    "mix_acucar": ("Mix Açúcar (%)", "pct"), "mix_etanol": ("Mix Etanol (%)", "pct"),
    "idade_canavial": ("Idade do Canavial (anos)", "num1"), "mecanizada": ("Mecanizada (%)", "pct"),
    "acucar": ("Açúcar (mil t)", "num"), "etanol": ("Etanol (mil m³)", "num"),
    "energia": ("Energia (mil MWh)", "num"), "acucar_tc": ("Açúcar / t cana (kg)", "num2"),
    "etanol_tc": ("Etanol / t cana (L)", "num2"), "receita_tc": ("Receita / t cana (R$)", "num2"),
}
CHAVES = list(IND)


# --------------------------------------------------------------------------------------
# Formatação
# --------------------------------------------------------------------------------------
def br(v, casas):
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt(v, tipo):
    if v is None or pd.isna(v):
        return "–"
    if tipo == "pct":
        return br(v * 100, 1) + "%"
    if tipo == "x":
        return br(v, 2) + "x"
    return br(v, {"mm": 1, "num1": 1, "num2": 2}.get(tipo, 0))


def rotulo(k):
    return IND[k][0]


def fmt_p(p):
    return "< 0,001" if p < 0.001 else br(p, 3)


def safra_de(data):
    if pd.isna(data):
        return None
    fim = data.year if data.month <= 6 else data.year + 1
    return f"{(fim - 1) % 100:02d}/{fim % 100:02d}"


# --------------------------------------------------------------------------------------
# Dados
# --------------------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def carregar(caminho):
    dados = pd.read_excel(caminho, sheet_name="Dados").rename(columns=COLUNAS_DADOS)
    cad = pd.read_excel(caminho, sheet_name="Cadastro").rename(columns=COLUNAS_CADASTRO)
    dados = dados.dropna(subset=["usina", "data_base"]).copy()
    cad = cad.dropna(subset=["usina"]).copy()
    dados["usina"] = dados["usina"].astype(str).str.strip()
    cad["usina"] = cad["usina"].astype(str).str.strip()
    dados["data_base"] = pd.to_datetime(dados["data_base"], errors="coerce")
    for c in COLUNAS_DADOS.values():
        if c not in ("usina", "data_base"):
            dados[c] = pd.to_numeric(dados[c], errors="coerce")
    df = dados.merge(cad, on="usina", how="left")

    def div(a, b, mult=1.0):
        return (df[a] * mult / df[b]).where(df[b].fillna(0) != 0)

    df["pl_ativo"] = div("pl", "ativo")
    df["mc_pct"] = div("mc", "receita")
    df["ml_pct"] = div("ll", "receita")
    df["ebitda_pct"] = div("ebitda", "receita")
    df["acucar_tc"] = div("acucar", "moagem", 1000)
    df["etanol_tc"] = div("etanol", "moagem", 1000)
    df["receita_tc"] = div("receita", "moagem", 1000)
    df["safra"] = df["data_base"].apply(safra_de)
    df = df.sort_values("data_base").drop_duplicates(["usina", "safra"], keep="last").reset_index(drop=True)
    ordem = list(cad["usina"]) + sorted(set(df["usina"]) - set(cad["usina"]))
    return df, ordem


try:
    df, ORDEM = carregar(ARQUIVO)
except Exception as e:
    st.error(f"Não consegui ler a planilha em `{ARQUIVO}`.\n\nDetalhe: `{e}`")
    st.stop()

SAFRAS = sorted(df["safra"].dropna().unique())

# --------------------------------------------------------------------------------------
# Controles
# --------------------------------------------------------------------------------------
st.sidebar.header("Dispersão")
kx = st.sidebar.selectbox("Eixo X", CHAVES, index=CHAVES.index("nd_ebitda"), format_func=rotulo)
ky = st.sidebar.selectbox("Eixo Y", CHAVES, index=CHAVES.index("ebitda_pct"), format_func=rotulo)
safra = st.sidebar.selectbox("Safra", SAFRAS, index=len(SAFRAS) - 1)
usinas = st.sidebar.multiselect("Usinas", ORDEM, default=ORDEM)

st.sidebar.markdown("---")
mostrar_tend = st.sidebar.checkbox("Tendência linear com IC 95%", value=True)
mostrar_med = st.sidebar.checkbox("Medianas do grupo", value=True)
anteriores = [s for s in SAFRAS if s < safra]
mostrar_traj = st.sidebar.checkbox(f"Trajetória desde {anteriores[-1]}" if anteriores else "Trajetória",
                                   value=False, disabled=not anteriores)
colorir = st.sidebar.radio("Cor dos pontos", ["Posição em relação à tendência", "Única"], index=0)
limiar = st.sidebar.slider("Faixa “em linha com a tendência” (± desvios-padrão do resíduo)",
                           0.5, 2.0, 1.0, 0.25,
                           help="Usinas cujo resíduo fica dentro dessa faixa são classificadas como em linha.")

if kx == ky:
    st.warning("Escolha indicadores diferentes para os eixos X e Y.")
    st.stop()

tx, ty = IND[kx][1], IND[ky][1]
d = (df[(df["safra"] == safra) & df["usina"].isin(usinas)]
     .set_index("usina")[[kx, ky]].dropna())
excluidas = sorted(set(usinas) - set(d.index))
n = len(d)

if n < 2:
    st.info("São necessárias ao menos duas usinas com dados nos dois indicadores.")
    st.stop()

# --------------------------------------------------------------------------------------
# Estatística (somente a partir dos dados)
# --------------------------------------------------------------------------------------
x, y = d[kx].to_numpy(float), d[ky].to_numpy(float)
tem_reg = n >= 3 and np.ptp(x) > 0
if tem_reg:
    reg = stats.linregress(x, y)
    esperado = reg.intercept + reg.slope * x
    residuo = y - esperado
    sd_res = residuo.std(ddof=2) if n > 2 else np.nan
    z = residuo / sd_res if sd_res and sd_res > 0 else np.zeros(n)
    rho, p_rho = stats.spearmanr(x, y)
else:
    reg = None
    esperado = residuo = z = np.full(n, np.nan)
    rho = p_rho = np.nan

d = d.assign(esperado=esperado, residuo=residuo, z=z)


def classe(zv):
    if pd.isna(zv):
        return "Sem tendência"
    if zv > limiar:
        return "Acima do esperado"
    if zv < -limiar:
        return "Abaixo do esperado"
    return "Em linha"


d["classe"] = d["z"].apply(classe)
med_x, med_y = d[kx].median(), d[ky].median()


def forca(r):
    a = abs(r)
    return "muito fraca" if a < 0.2 else "fraca" if a < 0.4 else "moderada" if a < 0.6 else "forte" if a < 0.8 else "muito forte"


# --------------------------------------------------------------------------------------
# Rótulos sem sobreposição (lógica simples no espírito do ggrepel)
# --------------------------------------------------------------------------------------
LARG, ALT = 1000, 560  # tamanho aproximado do painel, em pixels
CANTO = (0, 1)        # canto da caixa de estatística (x, y em fração do painel); definido depois


def posicionar_rotulos(px_, py_, textos):
    candidatos = [(0, -16), (0, 16), (22, -12), (-22, -12), (22, 12), (-22, 12),
                  (34, 0), (-34, 0), (0, -30), (0, 30), (34, -24), (-34, -24), (34, 24), (-34, 24)]
    cx0 = 0 if CANTO[0] == 0 else LARG - 175
    cy0 = 0 if CANTO[1] == 1 else ALT - 48
    caixas = [(cx0, cy0, cx0 + 175, cy0 + 48)] if tem_reg else []   # caixa da estatística
    saida = []
    for i, (cx, cy, t) in enumerate(zip(px_, py_, textos)):
        w, h = 6.6 * len(t) + 6, 15
        melhor, custo_min = candidatos[0], 1e18
        for ox, oy in candidatos:
            bx, by = cx + ox, cy + oy
            caixa = (bx - w / 2, by - h / 2, bx + w / 2, by + h / 2)
            custo = abs(ox) * 0.05 + abs(oy) * 0.05
            for j, (qx, qy) in enumerate(zip(px_, py_)):          # sobre pontos
                if caixa[0] - 8 < qx < caixa[2] + 8 and caixa[1] - 8 < qy < caixa[3] + 8:
                    custo += 1000
            for c in caixas:                                       # sobre outros rótulos
                sx = max(0, min(caixa[2], c[2]) - max(caixa[0], c[0]))
                sy = max(0, min(caixa[3], c[3]) - max(caixa[1], c[1]))
                custo += sx * sy * 4
            if caixa[0] < 0 or caixa[2] > LARG or caixa[1] < 0 or caixa[3] > ALT:   # fora do painel
                custo += 500
            if custo < custo_min:
                melhor, custo_min = (ox, oy), custo
        bx, by = cx + melhor[0], cy + melhor[1]
        caixas.append((bx - w / 2, by - h / 2, bx + w / 2, by + h / 2))
        saida.append(melhor)
        del i
    return saida


# --------------------------------------------------------------------------------------
# Gráfico
# --------------------------------------------------------------------------------------
fig = go.Figure()

# limites dos eixos
xs, ys = list(x), list(y)
traj = None
if mostrar_traj and anteriores:
    traj = (df[(df["safra"] == anteriores[-1]) & df["usina"].isin(d.index)]
            .set_index("usina")[[kx, ky]].dropna())
    xs += list(traj[kx])
    ys += list(traj[ky])
banda = None
if mostrar_tend and tem_reg:
    gx = np.linspace(x.min(), x.max(), 120)
    gy = reg.intercept + reg.slope * gx
    sxx = ((x - x.mean()) ** 2).sum()
    se = np.sqrt(((residuo ** 2).sum() / (n - 2)) * (1 / n + (gx - x.mean()) ** 2 / sxx))
    tcrit = stats.t.ppf(0.975, n - 2)
    banda = (gx, gy, gy - tcrit * se, gy + tcrit * se)
    ys += [banda[2].min(), banda[3].max()]
pad_x = (max(xs) - min(xs)) * 0.12 or abs(max(xs)) * 0.1 or 1
pad_y = (max(ys) - min(ys)) * 0.06 or abs(max(ys)) * 0.1 or 1
rx = [min(xs) - pad_x, max(xs) + pad_x]
ry = [min(ys) - pad_y, max(ys) + pad_y]

# medianas
if mostrar_med:
    fig.add_vline(x=med_x, line=dict(color="#8C8C8C", width=0.8, dash="dash"), layer="below")
    fig.add_hline(y=med_y, line=dict(color="#8C8C8C", width=0.8, dash="dash"), layer="below")

# tendência + IC 95% (equivalente a geom_smooth(method = "lm"))
if banda is not None:
    gx, gy, lo, hi = banda
    fig.add_scatter(x=np.r_[gx, gx[::-1]], y=np.r_[hi, lo[::-1]], fill="toself", fillcolor=FAIXA,
                    line=dict(width=0), hoverinfo="skip", showlegend=False)
    fig.add_scatter(x=gx, y=gy, mode="lines", line=dict(color="#1A1A1A", width=1.4),
                    name="Tendência linear", hoverinfo="skip", showlegend=False)

# trajetória (geom_segment da safra anterior até a atual)
if traj is not None:
    for u, r in traj.iterrows():
        if u in d.index:
            fig.add_annotation(x=d.at[u, kx], y=d.at[u, ky], ax=r[kx], ay=r[ky],
                               xref="x", yref="y", axref="x", ayref="y", text="", showarrow=True,
                               arrowhead=2, arrowsize=0.9, arrowwidth=0.9, arrowcolor="#9A9A9A", standoff=6)
    fig.add_scatter(x=traj[kx], y=traj[ky], mode="markers", showlegend=True, name=f"Safra {anteriores[-1]}",
                    marker=dict(size=7, color="white", line=dict(color="#9A9A9A", width=1.2)),
                    text=traj.index, hovertemplate="%{text} (" + anteriores[-1] + ")<extra></extra>")

# pontos
cores = {"Acima do esperado": ACIMA, "Abaixo do esperado": ABAIXO, "Em linha": PONTO, "Sem tendência": PONTO}
usar_classe = colorir.startswith("Posição") and tem_reg
grupos = (["Acima do esperado", "Em linha", "Abaixo do esperado"] if usar_classe else [None])
for g in grupos:
    sub = d if g is None else d[d["classe"] == g]
    if sub.empty:
        continue
    hover = [
        f"<b>{u}</b><br>{rotulo(kx)}: {fmt(r[kx], tx)}<br>{rotulo(ky)}: {fmt(r[ky], ty)}"
        + (f"<br>Esperado pela tendência: {fmt(r['esperado'], ty)}<br>Resíduo: {br(r['z'], 2)} desvios-padrão"
           if tem_reg else "")
        for u, r in sub.iterrows()
    ]
    fig.add_scatter(
        x=sub[kx], y=sub[ky], mode="markers", name=g or "Usinas", showlegend=g is not None,
        marker=dict(size=11, color=cores.get(g, PONTO), opacity=0.92, line=dict(color="white", width=1)),
        hovertext=hover, hovertemplate="%{hovertext}<extra></extra>",
    )

# rótulos com linha guia (ggrepel)
px_ = [(v - rx[0]) / (rx[1] - rx[0]) * LARG for v in d[kx]]
py_ = [ALT - (v - ry[0]) / (ry[1] - ry[0]) * ALT for v in d[ky]]
# caixa da estatística no canto com menos pontos e menos faixa de confiança
def ocupacao(canto):
    x0 = 0 if canto[0] == 0 else LARG - 230
    y0 = 0 if canto[1] == 1 else ALT - 90
    c = sum(x0 <= a <= x0 + 230 and y0 <= b <= y0 + 90 for a, b in zip(px_, py_)) * 10
    if banda is not None:
        for gxv, lov, hiv in zip(banda[0], banda[2], banda[3]):
            a = (gxv - rx[0]) / (rx[1] - rx[0]) * LARG
            b1 = ALT - (hiv - ry[0]) / (ry[1] - ry[0]) * ALT
            b2 = ALT - (lov - ry[0]) / (ry[1] - ry[0]) * ALT
            if x0 <= a <= x0 + 230 and not (b2 < y0 or b1 > y0 + 90):
                c += 0.1
    return c
CANTO = min([(0, 1), (1, 1), (0, 0), (1, 0)], key=ocupacao)
for (u, r), (ox, oy) in zip(d.iterrows(), posicionar_rotulos(px_, py_, list(d.index))):
    longe = abs(ox) > 25 or abs(oy) > 20   # linha guia só quando o rótulo fica afastado
    fig.add_annotation(x=r[kx], y=r[ky], text=u, ax=ox, ay=oy, showarrow=True, arrowhead=0, arrowwidth=0.6,
                       arrowcolor="#7F7F7F" if longe else "rgba(0,0,0,0)", standoff=7,
                       font=dict(size=11.5, color=TINTA, family=FONTE))

# estatística no canto (no estilo ggpubr::stat_cor)
if tem_reg:
    fig.add_annotation(
        xref="x domain", yref="y domain", x=0.015 if CANTO[0] == 0 else 0.985, y=0.985 if CANTO[1] == 1 else 0.015,
        xanchor="left" if CANTO[0] == 0 else "right", yanchor="top" if CANTO[1] == 1 else "bottom", showarrow=False,
        align="left", bgcolor="rgba(255,255,255,0.85)",
        text=(f"<i>R</i> = {br(reg.rvalue, 2)}, <i>p</i> = {fmt_p(reg.pvalue)}<br>"
              f"<i>R</i>² = {br(reg.rvalue ** 2, 2)}, <i>n</i> = {n}"),
        font=dict(size=11.5, color=TINTA, family=FONTE),
    )

titulo = f"<b>{rotulo(ky)} × {rotulo(kx)}</b>"
subtitulo = f"Safra {safra} · {n} usinas"
if mostrar_tend and tem_reg:
    subtitulo += " · linha: ajuste linear (MQO) com intervalo de confiança de 95%"
if mostrar_med:
    subtitulo += " · tracejado: medianas"


def eixo(tipo):
    return dict(tickformat=".0%") if tipo == "pct" else dict(ticksuffix="x") if tipo == "x" else \
        dict(tickformat=",.0f" if tipo in ("mm", "num") else ",.1f")


fig.update_layout(
    template="none", height=640, separators=",.",
    font=dict(family=FONTE, size=12.5, color=TINTA),
    paper_bgcolor="white", plot_bgcolor="white",
    title=dict(text=f"{titulo}<br><span style='font-size:13px;color:{TINTA_2};font-weight:normal'>{subtitulo}</span>",
               x=0, xref="paper", xanchor="left", y=0.97, font=dict(size=17, weight=400)),
    margin=dict(l=70, r=30, t=95, b=115),
    legend=dict(orientation="h", x=0, xanchor="left", y=-0.13, yanchor="top", title=None,
                font=dict(size=12), itemsizing="constant"),
    hoverlabel=dict(bgcolor="white", bordercolor="#BFBFBF", font=dict(family=FONTE, size=12, color=TINTA)),
)
eixo_base = dict(showgrid=True, gridcolor=GRADE, gridwidth=0.8, zeroline=False, showline=True,
                 linecolor=BORDA, linewidth=1, mirror=True, ticks="outside", ticklen=4, tickcolor=BORDA,
                 tickfont=dict(size=11.5, color=TINTA_2), title_font=dict(size=13, color=TINTA))
fig.update_xaxes(title_text=rotulo(kx), range=rx, **eixo_base, **eixo(tx))
fig.update_yaxes(title_text=rotulo(ky), range=ry, **eixo_base, **eixo(ty))
fig.add_annotation(xref="paper", yref="paper", x=1, y=-0.15, xanchor="right", yanchor="top", showarrow=False,
                   text="Fonte: Base_Dados_Usinas.xlsx", font=dict(size=10.5, color="#8C8C8C"))

st.plotly_chart(fig, width="stretch", config={"displaylogo": False,
                                               "toImageButtonOptions": {"format": "png", "scale": 2,
                                                                        "filename": f"dispersao_{ky}_{kx}"}})
if excluidas:
    st.caption("Sem dado em um dos indicadores nesta safra: " + ", ".join(excluidas))

# --------------------------------------------------------------------------------------
# Leitura dos dados
# --------------------------------------------------------------------------------------
st.markdown("#### Leitura dos dados")
if tem_reg:
    sentido = "positiva" if reg.rvalue > 0 else "negativa"
    signif = "estatisticamente significativa a 5%" if reg.pvalue < 0.05 else "não significativa a 5%"
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Correlação de Pearson (R)", br(reg.rvalue, 2))
    c2.metric("R² do ajuste linear", br(reg.rvalue ** 2, 2))
    c3.metric("p-valor", fmt_p(reg.pvalue))
    c4.metric("Correlação de Spearman (ρ)", br(rho, 2), help=f"p-valor = {fmt_p(p_rho)}. Baseada em postos, "
                                                         "menos sensível a valores extremos.")
    passo = {"pct": 0.01, "x": 0.1}.get(tx, 1.0)
    txt_passo = {"pct": "1 p.p.", "x": "0,1x"}.get(tx, "1 unidade")
    efeito = reg.slope * passo
    txt_efeito = f"{br(efeito * 100, 2)} p.p." if ty == "pct" else f"{br(efeito, 2)}x" if ty == "x" else br(efeito, 2)
    st.markdown(
        f"- A relação entre **{rotulo(kx)}** e **{rotulo(ky)}** é **{sentido} e {forca(reg.rvalue)}** "
        f"(R = {br(reg.rvalue, 2)}) e **{signif}** (p = {fmt_p(reg.pvalue)}).\n"
        f"- Pelo ajuste linear, cada {txt_passo} a mais em {rotulo(kx)} está associado a "
        f"**{'+' if efeito >= 0 else ''}{txt_efeito}** em {rotulo(ky)}. "
        f"O ajuste explica **{br(reg.rvalue ** 2 * 100, 0)}%** da variação de {rotulo(ky)} entre as usinas.\n"
        f"- Com **n = {n}**, poucas usinas podem mudar bastante esse resultado; trate-o como descrição do grupo, "
        f"não como regra."
    )
    st.caption("Força da correlação pela convenção usual de |R|: < 0,2 muito fraca · 0,2–0,4 fraca · 0,4–0,6 moderada · "
               "0,6–0,8 forte · ≥ 0,8 muito forte.")
else:
    st.info("A tendência exige ao menos 3 usinas com valores diferentes no eixo X.")

# Tabela por usina
quad = {(True, True): "X e Y acima da mediana", (True, False): "X acima, Y abaixo da mediana",
        (False, True): "X abaixo, Y acima da mediana", (False, False): "X e Y abaixo da mediana"}
linhas = []
for u, r in d.sort_values("z" if tem_reg else ky, ascending=False).iterrows():
    linha = {"Usina": u, rotulo(kx): fmt(r[kx], tx), rotulo(ky): fmt(r[ky], ty),
             "Posição vs medianas": quad[(r[kx] >= med_x, r[ky] >= med_y)]}
    if tem_reg:
        dif = r[ky] - r["esperado"]
        linha["Y esperado pela tendência"] = fmt(r["esperado"], ty)
        linha["Diferença"] = (("+" if dif >= 0 else "") +
                              (f"{br(dif * 100, 1)} p.p." if ty == "pct" else fmt(dif, ty)))
        linha["Resíduo (desvios-padrão)"] = br(r["z"], 2)
        linha["Leitura"] = r["classe"]
    linhas.append(linha)
st.dataframe(pd.DataFrame(linhas), hide_index=True, width="stretch")
if tem_reg:
    st.caption(f"“Acima/abaixo do esperado”: o valor de {rotulo(ky)} fica mais de {br(limiar, 2)} desvio(s)-padrão "
               "do resíduo acima/abaixo da linha de tendência. A classificação é descritiva: compara cada usina com "
               "o padrão do próprio grupo, sem dizer se o desvio é bom ou ruim.")

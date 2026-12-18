"""
Monitor de Usinas de Açúcar e Etanol
Comparação de indicadores entre usinas, em estilo sóbrio inspirado no ggplot2 (theme_bw).

As marcações do app saem apenas dos dados do grupo selecionado:
  • quartis e mediana;
  • valores atípicos pela regra de Tukey (fora de Q1 − 1,5·IQR ou Q3 + 1,5·IQR);
  • tendência linear (MQO) com intervalo de confiança de 95% e resíduos.

Fonte de dados: data/Base_Dados_Usinas.xlsx (abas "Dados" e "Cadastro").
Para atualizar o app, basta substituir esse arquivo no GitHub.
"""
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

st.set_page_config(page_title="Monitor de Usinas", page_icon="🌾", layout="wide")

ARQUIVO = Path(__file__).parent / "data" / "Base_Dados_Usinas.xlsx"

# --------------------------------------------------------------------------------------
# Estilo (theme_bw)
# --------------------------------------------------------------------------------------
FONTE = "Helvetica, Arial, sans-serif"
TINTA, TINTA_2, TINTA_3 = "#1A1A1A", "#595959", "#8C8C8C"
GRADE, BORDA, FAIXA_FACETA = "#EBEBEB", "#333333", "#D9D9D9"
PONTO = "#3D3D3D"                 # ponto padrão
PONTO_ANT = "#9E9E9E"             # safra anterior
ACIMA, ABAIXO = "#2C7FB8", "#D95F0E"   # acima / abaixo do esperado pela tendência
ATIPICO = "#7B3294"               # valor atípico (regra de Tukey)
IC = "rgba(120,120,120,0.18)"     # faixa de confiança / interquartil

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

# Indicadores na ordem da planilha original: chave -> (rótulo, formato, grupo)
IND = {
    "ativo": ("Ativo Total (R$ MM)", "mm", "Financeiro"),
    "pl": ("Patrimônio Líquido (R$ MM)", "mm", "Financeiro"),
    "pl_ativo": ("PL / Ativo (%)", "pct", "Financeiro"),
    "receita": ("Receita Líquida (R$ MM)", "mm", "Financeiro"),
    "mc": ("Margem de Contribuição (R$ MM)", "mm", "Financeiro"),
    "mc_pct": ("Margem de Contribuição (%)", "pct", "Financeiro"),
    "ll": ("Lucro Líquido (R$ MM)", "mm", "Financeiro"),
    "ml_pct": ("Margem Líquida (%)", "pct", "Financeiro"),
    "ebitda": ("EBITDA (R$ MM)", "mm", "Financeiro"),
    "ebitda_pct": ("Margem EBITDA (%)", "pct", "Financeiro"),
    "divida": ("Endividamento (R$ MM)", "mm", "Financeiro"),
    "nd_ebitda": ("Net Debt / EBITDA (x)", "x", "Financeiro"),
    "ebitda_ll": ("EBITDA / Lucro Líquido (x)", "x", "Financeiro"),
    "liquidez": ("Índice de Liquidez (x)", "x", "Financeiro"),
    "capacidade": ("Capacidade de Moagem (mil t)", "num", "Operacional"),
    "moagem": ("Volume de Moagem (mil t)", "num", "Operacional"),
    "cana_propria": ("% Cana Própria", "pct", "Operacional"),
    "atr": ("ATR (kg/t)", "num2", "Operacional"),
    "tch": ("TCH (t/ha)", "num2", "Operacional"),
    "mix_acucar": ("Mix Açúcar (%)", "pct", "Operacional"),
    "mix_etanol": ("Mix Etanol (%)", "pct", "Operacional"),
    "unidades": ("Unidades", "int", "Perfil"),
    "regiao": ("Região", "txt", "Perfil"),
    "idade_canavial": ("Idade do Canavial (anos)", "num1", "Perfil"),
    "mecanizada": ("Mecanizada (%)", "pct", "Perfil"),
    "acucar": ("Açúcar (mil t)", "num", "Produção"),
    "etanol": ("Etanol (mil m³)", "num", "Produção"),
    "energia": ("Energia (mil MWh)", "num", "Produção"),
    "acucar_tc": ("Açúcar / t cana (kg)", "num2", "Produção"),
    "etanol_tc": ("Etanol / t cana (L)", "num2", "Produção"),
    "receita_tc": ("Receita / t cana (R$)", "num2", "Produção"),
}
NUMERICOS = [k for k, v in IND.items() if v[1] != "txt"]
POR_SAFRA = [k for k in NUMERICOS if IND[k][2] != "Perfil" and k != "capacidade"]


# --------------------------------------------------------------------------------------
# Formatação
# --------------------------------------------------------------------------------------
def br(v, casas):
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt(v, tipo):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "–"
    if tipo == "txt":
        return str(v)
    if tipo == "pct":
        return br(v * 100, 1) + "%"
    if tipo == "x":
        return br(v, 2) + "x"
    return br(v, {"mm": 1, "num1": 1, "num2": 2}.get(tipo, 0))


def fmt_dif(d, tipo):
    """Diferença absoluta com sinal (p.p. para percentuais)."""
    if pd.isna(d):
        return "–"
    s = "+" if d >= 0 else ""
    if tipo == "pct":
        return f"{s}{br(d * 100, 1)} p.p."
    return s + fmt(d, tipo)


def variacao(v, v0, tipo):
    """p.p. para percentuais, diferença para múltiplos, % para os demais."""
    if pd.isna(v) or pd.isna(v0):
        return "–"
    if tipo in ("pct", "x"):
        return fmt_dif(v - v0, tipo)
    if v0 == 0:
        return "–"
    d = (v - v0) / abs(v0)
    return f"{'+' if d >= 0 else ''}{br(d * 100, 1)}%"


def fmt_p(p):
    return "< 0,001" if p < 0.001 else br(p, 3)


def rotulo(k):
    return IND[k][0]


def safra_de(data):
    """Ano-safra abr–mar: data-base até junho pertence à safra que terminou."""
    if pd.isna(data):
        return None
    fim = data.year if data.month <= 6 else data.year + 1
    return f"{(fim - 1) % 100:02d}/{fim % 100:02d}"


# --------------------------------------------------------------------------------------
# Estatística descritiva (somente com os dados do grupo)
# --------------------------------------------------------------------------------------
def cercas_tukey(s):
    """Limites de Tukey. Exige ao menos 4 valores; caso contrário não marca nada."""
    s = s.dropna()
    if len(s) < 4:
        return -np.inf, np.inf
    q1, q3 = s.quantile(0.25), s.quantile(0.75)
    iqr = q3 - q1
    return q1 - 1.5 * iqr, q3 + 1.5 * iqr


def atipico(v, s):
    lo, hi = cercas_tukey(s)
    if pd.isna(v):
        return ""
    return "acima" if v > hi else "abaixo" if v < lo else ""


def faixa_quartil(v, s):
    s = s.dropna()
    if pd.isna(v) or len(s) < 2:
        return "–"
    q1, med, q3 = s.quantile(0.25), s.median(), s.quantile(0.75)
    if v < q1:
        return "abaixo do 1º quartil"
    if v > q3:
        return "acima do 3º quartil"
    return "entre 1º quartil e mediana" if v < med else "entre mediana e 3º quartil"


def ordem_desc(v, s):
    s = s.dropna()
    if pd.isna(v) or s.empty:
        return "–"
    return f"{int((s > v).sum()) + 1}º maior de {len(s)}"


# --------------------------------------------------------------------------------------
# Estatística inferencial só com numpy (sem depender do scipy)
# --------------------------------------------------------------------------------------
def _t_cdf(t, gl):
    """Função de distribuição da t de Student por integração numérica (Simpson)."""
    a = abs(float(t))
    if a == 0:
        return 0.5
    xs = np.linspace(0, a, 4001)
    from math import lgamma, pi, sqrt, exp
    c = exp(lgamma((gl + 1) / 2) - lgamma(gl / 2)) / sqrt(gl * pi)
    f = c * (1 + xs ** 2 / gl) ** (-(gl + 1) / 2)
    h = xs[1] - xs[0]
    area = h / 3 * (f[0] + f[-1] + 4 * f[1:-1:2].sum() + 2 * f[2:-1:2].sum())
    return 0.5 + area if t > 0 else 0.5 - area


def _t_ppf(q, gl):
    """Quantil da t de Student por bisseção."""
    lo, hi = 0.0, 200.0
    for _ in range(80):
        m = (lo + hi) / 2
        if _t_cdf(m, gl) < q:
            lo = m
        else:
            hi = m
    return (lo + hi) / 2


class _Reg:
    pass


def regressao_linear(x, y):
    """Mínimos quadrados ordinários: inclinação, intercepto, R e p-valor (teste t da inclinação)."""
    n = len(x)
    xm, ym = x.mean(), y.mean()
    sxx, sxy, syy = ((x - xm) ** 2).sum(), ((x - xm) * (y - ym)).sum(), ((y - ym) ** 2).sum()
    r = _Reg()
    r.slope = sxy / sxx
    r.intercept = ym - r.slope * xm
    r.rvalue = sxy / np.sqrt(sxx * syy) if syy > 0 else 0.0
    if n > 2 and abs(r.rvalue) < 1:
        t = r.rvalue * np.sqrt((n - 2) / (1 - r.rvalue ** 2))
        r.pvalue = 2 * (1 - _t_cdf(abs(t), n - 2))
    else:
        r.pvalue = 0.0
    return r


def spearman(x, y):
    rx, ry = pd.Series(x).rank().to_numpy(), pd.Series(y).rank().to_numpy()
    return regressao_linear(rx, ry).rvalue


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

    # Mesmas fórmulas da planilha original
    df["pl_ativo"] = div("pl", "ativo")
    df["mc_pct"] = div("mc", "receita")
    df["ml_pct"] = div("ll", "receita")
    df["ebitda_pct"] = div("ebitda", "receita")
    df["acucar_tc"] = div("acucar", "moagem", 1000)
    df["etanol_tc"] = div("etanol", "moagem", 1000)
    df["receita_tc"] = div("receita", "moagem", 1000)
    df["safra"] = df["data_base"].apply(safra_de)
    # Uma linha por usina e safra (vale a data-base mais recente)
    df = df.sort_values("data_base").drop_duplicates(["usina", "safra"], keep="last").reset_index(drop=True)
    ordem = list(cad["usina"]) + sorted(set(df["usina"]) - set(cad["usina"]))
    return df, cad, ordem


try:
    df, cad, ORDEM = carregar(ARQUIVO)
except Exception as e:
    st.error("Não consegui ler a planilha. Confira se as abas **Dados** e **Cadastro** existem e se os "
             f"cabeçalhos não foram alterados.\n\nDetalhe: `{e}`")
    st.stop()
if df.empty:
    st.warning("A planilha está vazia.")
    st.stop()

SAFRAS = sorted(df["safra"].dropna().unique())

# --------------------------------------------------------------------------------------
# Filtros
# --------------------------------------------------------------------------------------
st.sidebar.title("Monitor de Usinas")
usinas = st.sidebar.multiselect("Usinas", ORDEM, default=ORDEM)
safra = st.sidebar.selectbox("Safra", SAFRAS, index=len(SAFRAS) - 1)
anteriores = [s for s in SAFRAS if s < safra][::-1]
safra_ant = st.sidebar.selectbox("Comparar com a safra", ["Nenhuma"] + anteriores, index=1 if anteriores else 0)
safra_ant = None if safra_ant == "Nenhuma" else safra_ant
foco = st.sidebar.selectbox("Destacar usina", ["Nenhuma"] + [u for u in ORDEM if u in usinas])
foco = None if foco == "Nenhuma" else foco
st.sidebar.caption("Safra = abril a março. Data-base até junho conta na safra encerrada.")
with st.sidebar.expander("Como as marcações são feitas"):
    st.markdown(
        "Todas saem dos dados das usinas selecionadas:\n\n"
        "- **Quartis e mediana** do grupo na safra.\n"
        "- **Atípico (◆)**: valor abaixo de Q1 − 1,5·IQR ou acima de Q3 + 1,5·IQR (regra de Tukey; "
        "exige ao menos 4 usinas).\n"
        "- **Acima/abaixo do esperado**: distância até a linha de tendência maior que o limite escolhido, "
        "em desvios-padrão do resíduo.\n\n"
        "Nenhuma marcação diz se o valor é bom ou ruim."
    )

if not usinas:
    st.info("Selecione ao menos uma usina.")
    st.stop()

ordem = [u for u in ORDEM if u in usinas]
grupo = df[df["usina"].isin(usinas)]


def recorte(s):
    if s is None:
        return pd.DataFrame(columns=grupo.columns)
    return grupo[grupo["safra"] == s].set_index("usina").reindex(ordem).dropna(how="all")


atual, anterior = recorte(safra), recorte(safra_ant)


# --------------------------------------------------------------------------------------
# Tema e utilitários gráficos
# --------------------------------------------------------------------------------------
def formato_eixo(tipo):
    if tipo == "pct":
        return dict(tickformat=".0%")
    if tipo == "x":
        return dict(ticksuffix="x")
    return dict(tickformat=",.0f" if tipo in ("mm", "num", "int") else ",.1f")


EIXO_BW = dict(showgrid=True, gridcolor=GRADE, gridwidth=0.8, zeroline=False, showline=True, linecolor=BORDA,
               linewidth=1, mirror=True, ticks="outside", ticklen=4, tickcolor=BORDA,
               tickfont=dict(size=11, color=TINTA_2), title_font=dict(size=12.5, color=TINTA))


def tema_bw(fig, altura, titulo=None, subtitulo=None, legenda=False, fonte=True, margem=None):
    m = dict(l=70, r=30, t=85 if titulo else 25, b=110 if legenda else 80 if fonte else 45)
    m.update(margem or {})
    area = max(altura - m["t"] - m["b"], 100)   # altura útil do painel, para posicionar a legenda em pixels
    fig.update_layout(
        template="none", height=altura, separators=",.", paper_bgcolor="white", plot_bgcolor="white",
        font=dict(family=FONTE, size=12, color=TINTA), margin=m, showlegend=legenda,
        legend=dict(orientation="h", x=0, xanchor="left", y=-62 / area, yanchor="top", title=None,
                    font=dict(size=11.5), itemsizing="constant"),
        hoverlabel=dict(bgcolor="white", bordercolor="#BFBFBF", font=dict(family=FONTE, size=12, color=TINTA)),
    )
    if titulo:
        sub = f"<br><span style='font-size:12.5px;color:{TINTA_2};font-weight:normal'>{subtitulo}</span>" if subtitulo else ""
        fig.update_layout(title=dict(text=f"<b>{titulo}</b>{sub}", x=0, xref="paper", xanchor="left",
                                     y=1 - 18 / altura, yanchor="top", font=dict(size=16, weight=400)))
    fig.update_xaxes(**EIXO_BW)
    fig.update_yaxes(**EIXO_BW)
    if fonte:
        fig.add_annotation(xref="paper", yref="paper", x=1, y=0, yshift=-m["b"] + 14, xanchor="right",
                           yanchor="bottom", showarrow=False, text="Fonte: Base_Dados_Usinas.xlsx",
                           font=dict(size=10, color=TINTA_3))
    return fig


def faixas_faceta(fig, titulos, altura_px, alt_faixa=20):
    """Cabeçalhos cinza das facetas (strip do facet_wrap)."""
    h = alt_faixa / altura_px
    for i, t in enumerate(titulos, start=1):
        sx = "" if i == 1 else str(i)
        xd, yd = fig.layout[f"xaxis{sx}"].domain, fig.layout[f"yaxis{sx}"].domain
        fig.add_shape(type="rect", xref="paper", yref="paper", x0=xd[0], x1=xd[1], y0=yd[1], y1=yd[1] + h,
                      fillcolor=FAIXA_FACETA, line=dict(color=BORDA, width=1), layer="above")
        fig.add_annotation(xref="paper", yref="paper", x=(xd[0] + xd[1]) / 2, y=yd[1] + h / 2, text=t,
                           showarrow=False, font=dict(size=11.5, color=TINTA), xanchor="center", yanchor="middle")


_n = iter(range(10_000))


def mostrar(fig):
    st.plotly_chart(fig, width="stretch", key=f"g{next(_n)}",
                    config={"displaylogo": False, "toImageButtonOptions": {"format": "png", "scale": 2}})


def nome(u):
    return f"<b>{u}</b>" if u == foco else u


# --------------------------------------------------------------------------------------
# Cabeçalho
# --------------------------------------------------------------------------------------
st.title("Monitor de Usinas de Açúcar e Etanol")
st.caption(f"Safra **{safra}**" + (f" · comparação com **{safra_ant}**" if safra_ant else "")
           + f" · {len(atual)} usina(s)" + (f" · destaque: **{foco}**" if foco else "")
           + " · valores em R$ milhões, salvo indicação")

aba_quadro, aba_graficos, aba_usina = st.tabs(["Quadro comparativo", "Gráficos", "Usina"])

# ======================================================================================
# 1. QUADRO COMPARATIVO
# ======================================================================================
with aba_quadro:
    c1, c2, c3 = st.columns([3, 1.2, 1.2])
    grupos = ["Financeiro", "Operacional", "Produção", "Perfil"]
    grupos_sel = c1.multiselect("Indicadores", grupos, default=grupos)
    mostrar_var = c2.toggle(f"Variação vs {safra_ant}" if safra_ant else "Variação", value=False,
                            disabled=safra_ant is None)
    marcar = c3.toggle("Marcar atípicos ◆", value=True)

    linhas, estilos = [], []
    for k, (lab, tipo, g) in IND.items():
        if g not in grupos_sel:
            continue
        s = atual[k] if k in atual else pd.Series(dtype=float)
        linha, est = {"Indicador": lab}, {"Indicador": ""}
        for u in atual.index:
            v = atual.at[u, k]
            txt = fmt(v, tipo)
            css = "font-weight: bold;" if u == foco else ""
            if tipo != "txt" and marcar and atipico(v, s):
                txt = f"◆ {txt}"
                css += f"color: {ATIPICO};"
            if mostrar_var and g != "Perfil" and k != "capacidade" and u in anterior.index:
                var = variacao(v, anterior.at[u, k], tipo)
                if var != "–":
                    txt += f"  ({var})"
            linha[u], est[u] = txt, css
        if tipo != "txt":
            linha["Mediana"] = fmt(s.median(), tipo)
            linha["Q1 – Q3"] = f"{fmt(s.quantile(.25), tipo)} – {fmt(s.quantile(.75), tipo)}" if s.notna().sum() > 1 else "–"
        else:
            linha["Mediana"] = linha["Q1 – Q3"] = "–"
        est["Mediana"] = est["Q1 – Q3"] = f"color: {TINTA_2}"
        linhas.append(linha)
        estilos.append(est)

    quadro = pd.DataFrame(linhas)
    if quadro.empty:
        st.info("Selecione ao menos um grupo de indicadores.")
    else:
        css = pd.DataFrame(estilos)
        if foco in css.columns:
            css[foco] = css[foco] + "background-color: #F2F2F2;"
        st.dataframe(quadro.style.apply(lambda _: css, axis=None), hide_index=True, width="stretch",
                     height=38 + 35 * len(quadro),
                     column_config={"Indicador": st.column_config.TextColumn(width="medium")})
        legenda = ["Mediana e Q1–Q3 (1º e 3º quartis) das usinas selecionadas."]
        if marcar:
            legenda.append("◆ = valor atípico no grupo pela regra de Tukey (fora de Q1 − 1,5·IQR a Q3 + 1,5·IQR).")
        if mostrar_var:
            legenda.append(f"Entre parênteses: variação vs {safra_ant} (p.p. para %, diferença para múltiplos, % para valores).")
        st.caption(" ".join(legenda))
        st.download_button("Baixar quadro (CSV)", quadro.to_csv(index=False, sep=";").encode("utf-8-sig"),
                           f"quadro_{safra.replace('/', '-')}.csv", "text/csv")

    with st.expander("Base de dados completa"):
        inv = {v: k for k, v in COLUNAS_DADOS.items()}
        bruto = grupo[list(COLUNAS_DADOS.values()) + ["safra"]].rename(columns=inv).rename(columns={"safra": "Safra"})
        st.dataframe(bruto.sort_values(["Usina", "Data Base"]), hide_index=True, width="stretch",
                     column_config={"Data Base": st.column_config.DateColumn(format="DD/MM/YYYY")})
        st.download_button("Baixar base (CSV)", bruto.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                           "base_usinas.csv", "text/csv")

# ======================================================================================
# 2. GRÁFICOS
# ======================================================================================
with aba_graficos:
    tipo_graf = st.segmented_control(
        "Gráfico", ["Dispersão", "Um indicador", "Distribuição"], default="Dispersão", key="tipo_graf",
    ) or "Dispersão"

    # ----------------------------------------------------------------------------------
    # 2a. DISPERSÃO (geom_point + geom_smooth(method = "lm") + ggrepel + stat_cor)
    # ----------------------------------------------------------------------------------
    if tipo_graf == "Dispersão":
        c1, c2, c3 = st.columns(3)
        kx = c1.selectbox("Eixo X", POR_SAFRA, format_func=rotulo, index=POR_SAFRA.index("nd_ebitda"), key="kx")
        ky = c2.selectbox("Eixo Y", POR_SAFRA, format_func=rotulo, index=POR_SAFRA.index("ebitda_pct"), key="ky")
        ks = c3.selectbox("Tamanho do ponto", ["Igual para todas"] + POR_SAFRA, key="ks",
                          format_func=lambda k: k if k == "Igual para todas" else rotulo(k))
        ks = None if ks == "Igual para todas" else ks
        c1, c2, c3, c4 = st.columns(4)
        ver_tend = c1.checkbox("Tendência linear (IC 95%)", value=True)
        ver_med = c2.checkbox("Medianas", value=True)
        ver_traj = c3.checkbox(f"Trajetória desde {safra_ant}" if safra_ant else "Trajetória", value=False,
                               disabled=safra_ant is None)
        limiar = c4.select_slider("Faixa “em linha” (± desvio-padrão do resíduo)",
                                  options=[0.5, 0.75, 1.0, 1.25, 1.5, 2.0], value=1.0)

        if kx == ky:
            st.warning("Escolha indicadores diferentes para X e Y.")
            ky = next(c for c in POR_SAFRA if c != kx)
        tx, ty = IND[kx][1], IND[ky][1]
        cols = list(dict.fromkeys([kx, ky] + ([ks] if ks else [])))
        d = atual[cols].dropna(subset=[kx, ky]) if not atual.empty else pd.DataFrame(columns=cols)
        n = len(d)
        sem = sorted(set(atual.index) - set(d.index))

        if n < 2:
            st.info("São necessárias ao menos duas usinas com dados nos dois indicadores.")
        else:
            x, y = d[kx].to_numpy(float), d[ky].to_numpy(float)
            tem_reg = bool(n >= 3 and np.ptp(x) > 0)
            if tem_reg:
                reg = regressao_linear(x, y)
                esp = reg.intercept + reg.slope * x
                res = y - esp
                sd = res.std(ddof=2)
                z = res / sd if sd > 0 else np.zeros(n)
                rho = spearman(x, y)
            else:
                esp = res = z = np.full(n, np.nan)
            d = d.assign(esp=esp, res=res, z=z)
            d["classe"] = [("Sem tendência" if pd.isna(v) else "Acima do esperado" if v > limiar
                            else "Abaixo do esperado" if v < -limiar else "Em linha") for v in d["z"]]
            mx, my = d[kx].median(), d[ky].median()

            # limites dos eixos (incluem trajetória e faixa de confiança, como as escalas do ggplot)
            xs, ys = list(x), list(y)
            traj = None
            if ver_traj and safra_ant and not anterior.empty:
                traj = anterior.reindex(d.index)[[kx, ky]].dropna()
                xs += list(traj[kx]); ys += list(traj[ky])
            banda = None
            if ver_tend and tem_reg:
                gx = np.linspace(x.min(), x.max(), 120)
                gy = reg.intercept + reg.slope * gx
                sxx = ((x - x.mean()) ** 2).sum()
                se = np.sqrt((res ** 2).sum() / (n - 2) * (1 / n + (gx - x.mean()) ** 2 / sxx))
                tc = _t_ppf(0.975, n - 2)
                banda = (gx, gy, gy - tc * se, gy + tc * se)
                ys += [banda[2].min(), banda[3].max()]
            px_pad = (max(xs) - min(xs)) * 0.1 or abs(max(xs)) * 0.1 or 1
            py_pad = (max(ys) - min(ys)) * 0.07 or abs(max(ys)) * 0.1 or 1
            rx, ry = [min(xs) - px_pad, max(xs) + px_pad], [min(ys) - py_pad, max(ys) + py_pad]

            fig = go.Figure()
            if ver_med:
                fig.add_vline(x=mx, line=dict(color=TINTA_3, width=0.8, dash="dash"), layer="below")
                fig.add_hline(y=my, line=dict(color=TINTA_3, width=0.8, dash="dash"), layer="below")
            if banda is not None:
                gx, gy, lo, hi = banda
                fig.add_scatter(x=np.r_[gx, gx[::-1]], y=np.r_[hi, lo[::-1]], fill="toself", fillcolor=IC, mode="lines",
                                line=dict(width=0), hoverinfo="skip", showlegend=False)
                fig.add_scatter(x=gx, y=gy, mode="lines", line=dict(color=TINTA, width=1.3),
                                hoverinfo="skip", showlegend=False)
            if traj is not None and not traj.empty:
                for u, r in traj.iterrows():
                    fig.add_annotation(x=d.at[u, kx], y=d.at[u, ky], ax=r[kx], ay=r[ky], xref="x", yref="y",
                                       axref="x", ayref="y", text="", showarrow=True, arrowhead=2, arrowsize=0.9,
                                       arrowwidth=0.9, arrowcolor=PONTO_ANT, standoff=6)
                fig.add_scatter(x=traj[kx], y=traj[ky], mode="markers", name=f"Safra {safra_ant}",
                                marker=dict(size=7, color="white", line=dict(color=PONTO_ANT, width=1.2)),
                                text=list(traj.index), hovertemplate="%{text} (" + safra_ant + ")<extra></extra>")

            smax = d[ks].abs().max() if ks and d[ks].notna().any() else None
            cores = {"Acima do esperado": ACIMA, "Abaixo do esperado": ABAIXO, "Em linha": PONTO, "Sem tendência": PONTO}
            for cl in ["Acima do esperado", "Em linha", "Abaixo do esperado", "Sem tendência"]:
                sub = d[d["classe"] == cl]
                if sub.empty:
                    continue
                tam = [(9 + 26 * (abs(v) / smax) ** 0.5) if smax and pd.notna(v) else 11
                       for v in (sub[ks] if ks else [np.nan] * len(sub))]
                hover = [f"<b>{u}</b><br>{rotulo(kx)}: {fmt(r[kx], tx)}<br>{rotulo(ky)}: {fmt(r[ky], ty)}"
                         + (f"<br>{rotulo(ks)}: {fmt(r[ks], IND[ks][1])}" if ks else "")
                         + (f"<br>Esperado pela tendência: {fmt(r['esp'], ty)}<br>Resíduo: {br(r['z'], 2)} desvio-padrão"
                            if tem_reg else "") for u, r in sub.iterrows()]
                fig.add_scatter(
                    x=sub[kx], y=sub[ky], mode="markers", name=cl, showlegend=tem_reg,
                    marker=dict(size=tam, color=cores[cl], opacity=0.9, line=dict(color="white", width=1)),
                    hovertext=hover, hovertemplate="%{hovertext}<extra></extra>",
                )
            if foco in d.index:
                fig.add_scatter(x=[d.at[foco, kx]], y=[d.at[foco, ky]], mode="markers", showlegend=False,
                                hoverinfo="skip", marker=dict(size=20, color="rgba(0,0,0,0)",
                                                              line=dict(color=TINTA, width=1.6)))

            # rótulos sem sobreposição (no espírito do ggrepel)
            LARG, ALT = 1000, 520
            pxs = [(v - rx[0]) / (rx[1] - rx[0]) * LARG for v in d[kx]]
            pys = [ALT - (v - ry[0]) / (ry[1] - ry[0]) * ALT for v in d[ky]]

            def ocupacao(cx, cy):
                x0, y0 = (0 if cx == 0 else LARG - 220), (0 if cy == 1 else ALT - 80)
                c = sum(x0 <= a <= x0 + 220 and y0 <= b <= y0 + 80 for a, b in zip(pxs, pys)) * 10
                if banda is not None:
                    for gxv, lov, hiv in zip(banda[0], banda[2], banda[3]):
                        a = (gxv - rx[0]) / (rx[1] - rx[0]) * LARG
                        b1 = ALT - (hiv - ry[0]) / (ry[1] - ry[0]) * ALT
                        b2 = ALT - (lov - ry[0]) / (ry[1] - ry[0]) * ALT
                        c += 0.1 if (x0 <= a <= x0 + 220 and not (b2 < y0 or b1 > y0 + 80)) else 0
                return c

            canto = min([(0, 1), (1, 1), (0, 0), (1, 0)], key=lambda c: ocupacao(*c))
            caixas = [((0 if canto[0] == 0 else LARG - 175), (0 if canto[1] == 1 else ALT - 48),
                       (175 if canto[0] == 0 else LARG), (48 if canto[1] == 1 else ALT))] if tem_reg else []
            cand = [(0, -16), (0, 16), (22, -12), (-22, -12), (22, 12), (-22, 12), (36, 0), (-36, 0),
                    (0, -30), (0, 30), (36, -24), (-36, -24), (36, 24), (-36, 24)]
            for u, cxp, cyp in zip(d.index, pxs, pys):
                w, h = 6.6 * len(u) + 6, 15
                melhor, custo_min = cand[0], 1e18
                for ox, oy in cand:
                    bx, by = cxp + ox, cyp + oy
                    cx_ = (bx - w / 2, by - h / 2, bx + w / 2, by + h / 2)
                    custo = (abs(ox) + abs(oy)) * 0.05
                    custo += sum(1000 for qx, qy in zip(pxs, pys)
                                 if cx_[0] - 8 < qx < cx_[2] + 8 and cx_[1] - 8 < qy < cx_[3] + 8)
                    for c in caixas:
                        custo += max(0, min(cx_[2], c[2]) - max(cx_[0], c[0])) * max(0, min(cx_[3], c[3]) - max(cx_[1], c[1])) * 4
                    if cx_[0] < 0 or cx_[2] > LARG or cx_[1] < 0 or cx_[3] > ALT:
                        custo += 500
                    if custo < custo_min:
                        melhor, custo_min = (ox, oy), custo
                ox, oy = melhor
                caixas.append((cxp + ox - w / 2, cyp + oy - h / 2, cxp + ox + w / 2, cyp + oy + h / 2))
                longe = abs(ox) > 25 or abs(oy) > 20
                fig.add_annotation(x=d.at[u, kx], y=d.at[u, ky], text=nome(u), ax=ox, ay=oy, showarrow=True,
                                   arrowhead=0, arrowwidth=0.6, standoff=7,
                                   arrowcolor="#7F7F7F" if longe else "rgba(0,0,0,0)",
                                   font=dict(size=11.5, color=TINTA, family=FONTE))

            if tem_reg:
                fig.add_annotation(
                    xref="x domain", yref="y domain", x=0.015 if canto[0] == 0 else 0.985,
                    y=0.985 if canto[1] == 1 else 0.015, xanchor="left" if canto[0] == 0 else "right",
                    yanchor="top" if canto[1] == 1 else "bottom", showarrow=False, align="left",
                    bgcolor="rgba(255,255,255,0.85)", font=dict(size=11.5, color=TINTA, family=FONTE),
                    text=f"<i>R</i> = {br(reg.rvalue, 2)}, <i>p</i> = {fmt_p(reg.pvalue)}<br>"
                         f"<i>R</i>² = {br(reg.rvalue ** 2, 2)}, <i>n</i> = {n}")

            sub = f"Safra {safra} · {n} usinas"
            if banda is not None:
                sub += " · linha: ajuste linear (MQO) com IC de 95%"
            if ver_med:
                sub += " · tracejado: medianas"
            tema_bw(fig, 640, f"{rotulo(ky)} × {rotulo(kx)}", sub, legenda=True)
            fig.update_xaxes(title_text=rotulo(kx), range=rx, **formato_eixo(tx))
            fig.update_yaxes(title_text=rotulo(ky), range=ry, **formato_eixo(ty))
            mostrar(fig)
            if sem:
                st.caption("Sem dado em um dos indicadores: " + ", ".join(sem))

            # Leitura dos dados
            if tem_reg:
                a = abs(reg.rvalue)
                forca = ("muito fraca" if a < 0.2 else "fraca" if a < 0.4 else "moderada" if a < 0.6
                         else "forte" if a < 0.8 else "muito forte")
                passo, txt_passo = {"pct": (0.01, "1 p.p."), "x": (0.1, "0,1x")}.get(tx, (1.0, "1 unidade"))
                efeito = reg.slope * passo
                st.markdown(
                    f"**Leitura.** Relação **{'positiva' if reg.rvalue > 0 else 'negativa'} e {forca}** "
                    f"(R = {br(reg.rvalue, 2)}; Spearman ρ = {br(rho, 2)}), "
                    f"**{'significativa' if reg.pvalue < 0.05 else 'não significativa'} a 5%** "
                    f"(p = {fmt_p(reg.pvalue)}). Cada {txt_passo} a mais em {rotulo(kx)} está associado a "
                    f"**{fmt_dif(efeito, ty)}** em {rotulo(ky)}; o ajuste explica "
                    f"**{br(reg.rvalue ** 2 * 100, 0)}%** da variação entre as usinas. "
                    f"Com n = {n}, o resultado descreve o grupo e é sensível a cada usina."
                )
                quad = {(True, True): "X e Y acima", (True, False): "X acima, Y abaixo",
                        (False, True): "X abaixo, Y acima", (False, False): "X e Y abaixo"}
                tab = pd.DataFrame([{
                    "Usina": u, rotulo(kx): fmt(r[kx], tx), rotulo(ky): fmt(r[ky], ty),
                    "Vs medianas": quad[(r[kx] >= mx, r[ky] >= my)],
                    "Y esperado": fmt(r["esp"], ty), "Diferença": fmt_dif(r[ky] - r["esp"], ty),
                    "Resíduo (dp)": br(r["z"], 2), "Leitura": r["classe"],
                } for u, r in d.sort_values("z", ascending=False).iterrows()])
                st.dataframe(tab, hide_index=True, width="stretch")
                st.caption(f"Força pela convenção usual de |R| (< 0,2 muito fraca; 0,2–0,4 fraca; 0,4–0,6 moderada; "
                           f"0,6–0,8 forte; ≥ 0,8 muito forte). “Acima/abaixo do esperado” = resíduo além de "
                           f"±{br(limiar, 2)} desvio-padrão. A leitura é descritiva e não diz se o desvio é bom ou ruim.")

    # ----------------------------------------------------------------------------------
    # 2b. UM INDICADOR (dot plot de Cleveland: geom_segment + geom_point)
    # ----------------------------------------------------------------------------------
    elif tipo_graf == "Um indicador":
        k = st.selectbox("Indicador", POR_SAFRA, format_func=rotulo, index=POR_SAFRA.index("nd_ebitda"), key="k1")
        tipo = IND[k][1]
        d = pd.DataFrame({"atual": atual[k] if k in atual else pd.Series(dtype=float)})
        d["ant"] = anterior[k].reindex(d.index) if not anterior.empty else np.nan
        d = d.dropna(subset=["atual"]).sort_values("atual")
        if d.empty:
            st.info("Sem dados para esse indicador nesta safra.")
        else:
            s = d["atual"]
            q1, med, q3 = s.quantile(.25), s.median(), s.quantile(.75)
            lo_t, hi_t = cercas_tukey(s)
            fig = go.Figure()
            fig.add_vrect(x0=q1, x1=q3, fillcolor=IC, line_width=0, layer="below")
            fig.add_vline(x=med, line=dict(color=TINTA_2, width=1, dash="dash"), layer="below")
            for u, r in d.iterrows():
                if pd.notna(r["ant"]):
                    fig.add_scatter(x=[r["ant"], r["atual"]], y=[u, u], mode="lines", showlegend=False,
                                    line=dict(color="#BDBDBD", width=1.6), hoverinfo="skip")
            if safra_ant and d["ant"].notna().any():
                da = d.dropna(subset=["ant"])
                fig.add_scatter(x=da["ant"], y=da.index, mode="markers", name=f"Safra {safra_ant}",
                                marker=dict(size=9, color="white", line=dict(color=PONTO_ANT, width=1.5)),
                                customdata=[fmt(v, tipo) for v in da["ant"]],
                                hovertemplate="%{y} · " + safra_ant + ": %{customdata}<extra></extra>")
            normais = [u for u in d.index if lo_t <= d.at[u, "atual"] <= hi_t]
            fora = [u for u in d.index if u not in normais]
            for lista, nome_t, corp, simb in ((normais, f"Safra {safra}", PONTO, "circle"),
                                              (fora, f"Safra {safra} · atípico", ATIPICO, "diamond")):
                if not lista:
                    continue
                sub = d.loc[lista]
                fig.add_scatter(
                    x=sub["atual"], y=sub.index, mode="markers", name=nome_t,
                    marker=dict(size=[13 if u == foco else 10 for u in sub.index], color=corp, symbol=simb,
                                line=dict(color=[TINTA if u == foco else "white" for u in sub.index],
                                          width=[2 if u == foco else 1 for u in sub.index])),
                    customdata=[fmt(v, tipo) for v in sub["atual"]],
                    hovertemplate="%{y} · " + safra + ": %{customdata}<extra></extra>",
                )
            for u, r in d.iterrows():
                fig.add_annotation(x=1.01, xref="paper", y=u, yref="y", xanchor="left", showarrow=False,
                                   text=f"<b>{fmt(r['atual'], tipo)}</b>" + (
                                       f"  <span style='color:{TINTA_3}'>({variacao(r['atual'], r['ant'], tipo)})</span>"
                                       if pd.notna(r["ant"]) else ""),
                                   font=dict(size=11, color=TINTA))
            sub_t = f"Safra {safra}" + (f" (●) vs {safra_ant} (○)" if safra_ant else "") + \
                    " · faixa cinza: 1º a 3º quartil · tracejado: mediana"
            tema_bw(fig, 150 + 44 * len(d), rotulo(k), sub_t, legenda=True, margem=dict(r=170, l=90))
            fig.update_xaxes(**formato_eixo(tipo), title_text=rotulo(k))
            fig.update_yaxes(showgrid=True, ticktext=[nome(u) for u in d.index], tickvals=list(d.index),
                             tickfont=dict(size=12, color=TINTA))
            mostrar(fig)
            st.caption(f"Mediana {fmt(med, tipo)} · Q1 {fmt(q1, tipo)} · Q3 {fmt(q3, tipo)} · "
                       f"amplitude {fmt(s.max() - s.min(), tipo)}"
                       + (f" · ◆ atípico: fora de {fmt(lo_t, tipo)} a {fmt(hi_t, tipo)} (regra de Tukey)"
                          if np.isfinite(lo_t) else " · regra de Tukey exige ao menos 4 usinas"))

    # ----------------------------------------------------------------------------------
    # 2c. DISTRIBUIÇÃO (facet_wrap de pontos por indicador)
    # ----------------------------------------------------------------------------------
    else:
        inds = st.multiselect("Indicadores", POR_SAFRA, format_func=rotulo, key="inds_dist",
                              default=["nd_ebitda", "liquidez", "ebitda_pct", "pl_ativo", "atr", "tch"])
        inds = [i for i in inds if not atual.empty and atual[i].notna().any()]
        if not inds:
            st.info("Escolha ao menos um indicador com dados.")
        else:
            ncol = 2 if len(inds) > 1 else 1
            nrow = int(np.ceil(len(inds) / ncol))
            altura = 150 * nrow + 150
            fig = make_subplots(rows=nrow, cols=ncol, horizontal_spacing=0.06,
                                vertical_spacing=min(0.18, 0.55 / nrow))
            for idx, i in enumerate(inds):
                rr, cc = idx // ncol + 1, idx % ncol + 1
                t = IND[i][1]
                s = atual[i].dropna().sort_values()
                q1, med, q3 = s.quantile(.25), s.median(), s.quantile(.75)
                lo_t, hi_t = cercas_tukey(s)
                pad = (s.max() - s.min()) * 0.1 or abs(s.max()) * 0.1 or 1
                fig.add_vrect(x0=q1, x1=q3, fillcolor=IC, line_width=0, layer="below", row=rr, col=cc)
                fig.add_vline(x=med, line=dict(color=TINTA_2, width=1, dash="dash"), layer="below", row=rr, col=cc)
                fora = [(u < lo_t) or (u > hi_t) for u in s.values]
                fig.add_scatter(
                    x=s.values, y=[0] * len(s), mode="markers+text", showlegend=False, row=rr, col=cc,
                    text=[nome(u) for u in s.index], cliponaxis=False,
                    textposition=["top center" if j % 2 == 0 else "bottom center" for j in range(len(s))],
                    textfont=dict(size=10.5, color=TINTA),
                    marker=dict(size=[12 if u == foco else 9 for u in s.index],
                                color=[ATIPICO if f else PONTO for f in fora],
                                symbol=["diamond" if f else "circle" for f in fora],
                                line=dict(color=[TINTA if u == foco else "white" for u in s.index],
                                          width=[2 if u == foco else 1 for u in s.index])),
                    customdata=[[u, fmt(v, t), faixa_quartil(v, s)] for u, v in s.items()],
                    hovertemplate="<b>%{customdata[0]}</b><br>%{customdata[1]}<br>%{customdata[2]}<extra></extra>",
                )
                fig.update_xaxes(range=[s.min() - pad, s.max() + pad], row=rr, col=cc, **formato_eixo(t))
                fig.update_yaxes(range=[-1.4, 1.4], showticklabels=False, ticks="", showgrid=False, row=rr, col=cc)
            tema_bw(fig, altura, "Distribuição das usinas por indicador",
                    f"Safra {safra} · faixa cinza: 1º a 3º quartil · tracejado: mediana · ◆ atípico (regra de Tukey)")
            fig.update_yaxes(showticklabels=False, ticks="", showgrid=False)
            fig.update_layout(margin=dict(t=110))
            faixas_faceta(fig, [rotulo(i) for i in inds], altura)
            mostrar(fig)

# ======================================================================================
# 3. USINA
# ======================================================================================
with aba_usina:
    u = st.selectbox("Usina", ordem, index=ordem.index(foco) if foco in ordem else 0, key=f"usina_{foco}")
    perfil = cad[cad["usina"] == u]
    if not perfil.empty:
        p = perfil.iloc[0]
        st.caption(f"{fmt(p.get('regiao'), 'txt')} · {fmt(p.get('unidades'), 'int')} unidade(s) · "
                   f"capacidade {fmt(p.get('capacidade'), 'num')} mil t · canavial {fmt(p.get('idade_canavial'), 'num1')} anos · "
                   f"mecanizada {fmt(p.get('mecanizada'), 'pct')}")

    if u not in atual.index:
        st.info(f"{u} não tem dados na safra {safra}.")
    else:
        r1 = atual.loc[u]
        r0 = anterior.loc[u] if u in anterior.index else None
        for linha in (["receita", "ebitda", "ebitda_pct", "ll"], ["divida", "nd_ebitda", "liquidez", "pl_ativo"]):
            for col, k in zip(st.columns(4), linha):
                t = IND[k][1]
                dlt = variacao(r1[k], r0[k], t) if r0 is not None else "–"
                col.metric(rotulo(k), fmt(r1[k], t), None if dlt == "–" else f"{dlt} vs {safra_ant}", delta_color="off")

        # Evolução em facetas: usina vs faixa interquartil e mediana do grupo
        st.markdown("&nbsp;")
        ks_ev = ["receita", "ebitda_pct", "nd_ebitda", "liquidez", "pl_ativo", "moagem", "atr", "tch"]
        ks_ev = [k for k in ks_ev if grupo[k].notna().any()]
        ncol, nrow = 4, int(np.ceil(len(ks_ev) / 4))
        altura = 230 * nrow + 140
        fig = make_subplots(rows=nrow, cols=ncol, horizontal_spacing=0.06, vertical_spacing=0.22 / nrow * 1.6)
        hist_g = grupo.groupby("safra")
        for idx, k in enumerate(ks_ev):
            rr, cc = idx // ncol + 1, idx % ncol + 1
            t = IND[k][1]
            q = hist_g[k].quantile([.25, .5, .75]).unstack().reindex(SAFRAS)
            fig.add_scatter(x=SAFRAS + SAFRAS[::-1], y=list(q[0.75]) + list(q[0.25])[::-1], fill="toself",
                            mode="lines", fillcolor=IC, line=dict(width=0), hoverinfo="skip", showlegend=idx == 0,
                            name="Grupo: 1º a 3º quartil", row=rr, col=cc)
            fig.add_scatter(x=SAFRAS, y=q[0.5], mode="lines", line=dict(color=TINTA_2, width=1, dash="dash"),
                            name="Grupo: mediana", showlegend=idx == 0, row=rr, col=cc,
                            customdata=[fmt(v, t) for v in q[0.5]],
                            hovertemplate="Mediana %{x}: %{customdata}<extra></extra>")
            su = grupo[grupo["usina"] == u].set_index("safra")[k].reindex(SAFRAS)
            fig.add_scatter(x=SAFRAS, y=su, mode="lines+markers", line=dict(color=TINTA, width=1.8),
                            marker=dict(size=7, color=TINTA), name=u, showlegend=idx == 0, row=rr, col=cc,
                            connectgaps=True, customdata=[fmt(v, t) for v in su],
                            hovertemplate=f"{u} %{{x}}: %{{customdata}}<extra></extra>")
            fig.update_xaxes(type="category", row=rr, col=cc)
            fig.update_yaxes(row=rr, col=cc, **formato_eixo(t))
        tema_bw(fig, altura, f"{u} em relação ao grupo",
                "Linha preta: usina · faixa cinza: 1º a 3º quartil do grupo · tracejado: mediana do grupo",
                legenda=True)
        fig.update_layout(margin=dict(t=120, l=60))
        faixas_faceta(fig, [rotulo(k) for k in ks_ev], altura)
        mostrar(fig)

        # Tabela: valor, variação e posição no grupo
        st.markdown(f"##### Indicadores de {u} · safra {safra}")
        linhas, estilos = [], []
        for k in POR_SAFRA:
            lab, t, _ = IND[k]
            v, s = r1[k], atual[k]
            at_ = atipico(v, s)
            linhas.append({
                "Indicador": lab, safra: fmt(v, t),
                **({safra_ant: fmt(r0[k], t) if r0 is not None else "–",
                    "Variação": variacao(v, r0[k], t) if r0 is not None else "–"} if safra_ant else {}),
                "Mediana do grupo": fmt(s.median(), t),
                "Posição": faixa_quartil(v, s), "Ordem": ordem_desc(v, s),
                "Atípico": "◆ " + at_ if at_ else "",
            })
            estilos.append({c: (f"color: {ATIPICO}" if at_ and c in ("Atípico", safra) else "") for c in linhas[-1]})
        tab = pd.DataFrame(linhas)
        st.dataframe(tab.style.apply(lambda _: pd.DataFrame(estilos), axis=None), hide_index=True,
                     width="stretch", height=38 + 35 * len(tab))
        st.caption("Posição pelos quartis do grupo na safra. Ordem do maior para o menor valor, sem indicar se é "
                   "melhor ou pior. ◆ = atípico pela regra de Tukey.")

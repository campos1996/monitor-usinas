"""
Monitor de Usinas de Açúcar e Etanol
Aplicativo Streamlit para monitorar e comparar indicadores de crédito e operação.

Fonte de dados: data/Base_Dados_Usinas.xlsx (abas "Dados" e "Cadastro").
Para atualizar o app, basta substituir esse arquivo no GitHub.
"""
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

# --------------------------------------------------------------------------------------
# Configuração
# --------------------------------------------------------------------------------------
st.set_page_config(page_title="Monitor de Usinas", page_icon="🌾", layout="wide")

ARQUIVO_PADRAO = Path(__file__).parent / "data" / "Base_Dados_Usinas.xlsx"

# Paleta categórica fixa (ordem validada para daltonismo). A cor segue a usina, não o ranking.
PALETA = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
COR_OUTRAS = "#9c9c9c"
CINZA_FUNDO = "#C9CED6"        # usinas fora de foco
AZUL, AZUL_CLARO = "#1F4E78", "#84b9f3"
COR_MELHOR, COR_PIOR = "#257de0", "#ec4647"   # par divergente azul ↔ vermelho
# Tons claros para o mapa de calor (texto preto continua legível)
HEAT_PIOR, HEAT_NEUTRO, HEAT_MELHOR = (243, 181, 181), (242, 242, 242), (181, 211, 243)

COLUNAS_DADOS = {
    "Usina": "usina",
    "Data Base": "data_base",
    "Ativo Total (R$ MM)": "ativo",
    "Patrimônio Líquido (R$ MM)": "pl",
    "Receita Líquida (R$ MM)": "receita",
    "Margem de Contribuição (R$ MM)": "mc",
    "Lucro Líquido (R$ MM)": "ll",
    "EBITDA (R$ MM)": "ebitda",
    "Endividamento (R$ MM)": "divida",
    "Net Debt / EBITDA (x)": "nd_ebitda",
    "EBITDA / Lucro Líquido (x)": "ebitda_ll",
    "Índice de Liquidez (x)": "liquidez",
    "Volume de Moagem (mil t)": "moagem",
    "% Cana Própria": "cana_propria",
    "ATR (kg/t)": "atr",
    "TCH (t/ha)": "tch",
    "Mix Açúcar (%)": "mix_acucar",
    "Mix Etanol (%)": "mix_etanol",
    "Açúcar (mil t)": "acucar",
    "Etanol (mil m³)": "etanol",
    "Energia (mil MWh)": "energia",
}
COLUNAS_CADASTRO = {
    "Usina": "usina",
    "Unidades": "unidades",
    "Região": "regiao",
    "Idade do Canavial (anos)": "idade_canavial",
    "Mecanizada (%)": "mecanizada",
    "Capacidade de Moagem (mil t)": "capacidade",
}

# Catálogo de indicadores: chave -> (rótulo, formato, grupo, melhor_quando)
# formato: "mm" R$ MM | "pct" % | "x" múltiplo | "num" inteiro | "num1"/"num2" casas | "int" | "txt"
# melhor_quando: "alto", "baixo" ou None (neutro: só posiciona, não julga)
IND = {
    "ativo": ("Ativo Total (R$ MM)", "mm", "Balanço e Resultado", None),
    "pl": ("Patrimônio Líquido (R$ MM)", "mm", "Balanço e Resultado", "alto"),
    "pl_ativo": ("PL / Ativo (%)", "pct", "Balanço e Resultado", "alto"),
    "receita": ("Receita Líquida (R$ MM)", "mm", "Balanço e Resultado", "alto"),
    "mc": ("Margem de Contribuição (R$ MM)", "mm", "Balanço e Resultado", "alto"),
    "mc_pct": ("Margem de Contribuição (%)", "pct", "Balanço e Resultado", "alto"),
    "ll": ("Lucro Líquido (R$ MM)", "mm", "Balanço e Resultado", "alto"),
    "ml_pct": ("Margem Líquida (%)", "pct", "Balanço e Resultado", "alto"),
    "ebitda": ("EBITDA (R$ MM)", "mm", "Balanço e Resultado", "alto"),
    "ebitda_pct": ("Margem EBITDA (%)", "pct", "Balanço e Resultado", "alto"),
    "divida": ("Endividamento (R$ MM)", "mm", "Endividamento e Liquidez", "baixo"),
    "nd_ebitda": ("Net Debt / EBITDA (x)", "x", "Endividamento e Liquidez", "baixo"),
    "ebitda_ll": ("EBITDA / Lucro Líquido (x)", "x", "Endividamento e Liquidez", None),
    "liquidez": ("Índice de Liquidez (x)", "x", "Endividamento e Liquidez", "alto"),
    "capacidade": ("Capacidade de Moagem (mil t)", "num", "Operacional", None),
    "moagem": ("Volume de Moagem (mil t)", "num", "Operacional", "alto"),
    "cana_propria": ("% Cana Própria", "pct", "Operacional", None),
    "atr": ("ATR (kg/t)", "num2", "Operacional", "alto"),
    "tch": ("TCH (t/ha)", "num2", "Operacional", "alto"),
    "mix_acucar": ("Mix Açúcar (%)", "pct", "Mix", None),
    "mix_etanol": ("Mix Etanol (%)", "pct", "Mix", None),
    "unidades": ("Unidades", "int", "Perfil", None),
    "regiao": ("Região", "txt", "Perfil", None),
    "idade_canavial": ("Idade do Canavial (anos)", "num1", "Perfil", None),
    "mecanizada": ("Mecanizada (%)", "pct", "Perfil", None),
    "acucar": ("Açúcar (mil t)", "num", "Produção", None),
    "etanol": ("Etanol (mil m³)", "num", "Produção", None),
    "energia": ("Energia (mil MWh)", "num", "Produção", None),
    "acucar_tc": ("Açúcar / t cana (kg)", "num2", "Produtividade por t de cana", "alto"),
    "etanol_tc": ("Etanol / t cana (L)", "num2", "Produtividade por t de cana", "alto"),
    "receita_tc": ("Receita / t cana (R$)", "num2", "Produtividade por t de cana", "alto"),
}
NUMERICOS = [k for k, v in IND.items() if v[1] != "txt"]

# Conjuntos de indicadores usados nas visões de distribuição
CONJUNTOS = {
    "Crédito": ["nd_ebitda", "liquidez", "pl_ativo", "ebitda_ll", "divida"],
    "Rentabilidade": ["ebitda_pct", "mc_pct", "ml_pct", "receita", "ebitda"],
    "Operação": ["moagem", "atr", "tch", "cana_propria", "mix_acucar"],
    "Produtividade": ["acucar_tc", "etanol_tc", "receita_tc"],
}


# --------------------------------------------------------------------------------------
# Funções auxiliares
# --------------------------------------------------------------------------------------
def br(v, casas):
    s = f"{v:,.{casas}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def fmt(valor, tipo):
    """Formata número no padrão brasileiro."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return "–"
    if tipo == "txt":
        return str(valor)
    casas = {"pct": 1, "x": 2, "mm": 1, "num2": 2, "num1": 1}.get(tipo, 0)
    if tipo == "pct":
        return br(valor * 100, casas) + "%"
    if tipo == "x":
        return br(valor, casas) + "x"
    return br(valor, casas)


def fmt_delta(v, v0, tipo):
    """Variação entre dois valores: p.p. para %, diferença para múltiplos, % para valores."""
    if pd.isna(v) or pd.isna(v0):
        return None, None
    if tipo == "pct":
        d = v - v0
        return d, f"{'+' if d >= 0 else ''}{br(d * 100, 1)} p.p."
    if tipo == "x":
        d = v - v0
        return d, f"{'+' if d >= 0 else ''}{br(d, 2)}x"
    if v0 == 0:
        return None, None
    d = v / abs(v0) - 1 if v0 < 0 else v / v0 - 1
    return v - v0, f"{'+' if d >= 0 else ''}{br(d * 100, 1)}%"


def rotulo(k):
    return IND[k][0]


def safra_de(data):
    """Safra (ano-safra abr–mar). Data-base até junho pertence à safra que terminou."""
    if pd.isna(data):
        return None
    ano_fim = data.year if data.month <= 6 else data.year + 1
    return f"{(ano_fim - 1) % 100:02d}/{ano_fim % 100:02d}"


def score_relativo(serie, melhor):
    """0 = pior do grupo, 1 = melhor do grupo. Para indicador neutro: 0 = menor, 1 = maior."""
    s = serie.dropna()
    if s.empty:
        return pd.Series(index=serie.index, dtype=float)
    if len(s) == 1:
        return pd.Series(0.5, index=s.index).reindex(serie.index)
    r = s.rank(method="average", ascending=(melhor != "baixo"))
    return ((r - 1) / (len(s) - 1)).reindex(serie.index)


def posicao_txt(serie, u, melhor):
    """'2º de 7' — 1º é o melhor (ou o maior, se o indicador for neutro)."""
    s = serie.dropna()
    if u not in s.index:
        return "–"
    r = s.rank(method="min", ascending=(melhor == "baixo"))
    return f"{int(r[u])}º de {len(s)}"


def mistura(c1, c2, t):
    return tuple(int(a + (b - a) * t) for a, b in zip(c1, c2))


def cor_heat(score, melhor):
    if pd.isna(score) or melhor is None:
        return ""
    rgb = mistura(HEAT_PIOR, HEAT_NEUTRO, score * 2) if score < 0.5 else mistura(HEAT_NEUTRO, HEAT_MELHOR, (score - 0.5) * 2)
    return f"background-color: rgb{rgb}"


def css_delta(delta, escala, melhor):
    if delta is None or pd.isna(delta) or melhor is None or not escala:
        return ""
    t = min(abs(delta) / escala, 1.0)
    bom = (delta > 0) == (melhor == "alto")
    alvo = HEAT_MELHOR if bom else HEAT_PIOR
    return f"background-color: rgb{mistura(HEAT_NEUTRO, alvo, 0.25 + 0.75 * t)}"


# --------------------------------------------------------------------------------------
# Dados
# --------------------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def carregar(fonte):
    dados = pd.read_excel(fonte, sheet_name="Dados").rename(columns=COLUNAS_DADOS)
    cad = pd.read_excel(fonte, sheet_name="Cadastro").rename(columns=COLUNAS_CADASTRO)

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

    # Indicadores calculados (mesmas fórmulas da planilha original)
    df["pl_ativo"] = div("pl", "ativo")
    df["mc_pct"] = div("mc", "receita")
    df["ml_pct"] = div("ll", "receita")
    df["ebitda_pct"] = div("ebitda", "receita")
    df["acucar_tc"] = div("acucar", "moagem", 1000)
    df["etanol_tc"] = div("etanol", "moagem", 1000)
    df["receita_tc"] = div("receita", "moagem", 1000)

    df["safra"] = df["data_base"].apply(safra_de)
    df = df.sort_values(["data_base", "usina"]).reset_index(drop=True)

    ordem = list(cad["usina"]) + sorted(set(df["usina"]) - set(cad["usina"]))
    return df, cad, ordem


# --------------------------------------------------------------------------------------
# Barra lateral
# --------------------------------------------------------------------------------------
st.sidebar.title("🌾 Monitor de Usinas")

with st.sidebar.expander("Fonte de dados", expanded=False):
    arquivo = st.file_uploader(
        "Testar outra versão da base (.xlsx)", type=["xlsx"],
        help="Opcional. Por padrão o app lê data/Base_Dados_Usinas.xlsx do repositório.",
    )

try:
    df, cad, ORDEM = carregar(arquivo if arquivo is not None else ARQUIVO_PADRAO)
except Exception as e:  # mensagem amigável se a planilha estiver fora do padrão
    st.error(
        "Não consegui ler a base de dados. Confira se as abas **Dados** e **Cadastro** "
        f"existem e se os cabeçalhos não foram alterados.\n\nDetalhe: `{e}`"
    )
    st.stop()

if df.empty:
    st.warning("A base está vazia. Preencha a aba Dados da planilha.")
    st.stop()

CORES = {u: PALETA[i] if i < len(PALETA) else COR_OUTRAS for i, u in enumerate(ORDEM)}
SAFRAS = sorted(df["safra"].dropna().unique())

usinas_sel = st.sidebar.multiselect("Usinas no grupo de comparação", ORDEM, default=ORDEM)
safra_atual = st.sidebar.selectbox("Safra de referência", SAFRAS, index=len(SAFRAS) - 1)
anteriores = [s for s in SAFRAS if s < safra_atual]
safra_comp = st.sidebar.selectbox(
    "Comparar com", anteriores[::-1] if anteriores else ["—"], index=0,
    help="Safra usada para calcular variações e trajetórias.",
)
if safra_comp == "—":
    safra_comp = None

opcoes_foco = ["Nenhuma"] + [u for u in ORDEM if u in usinas_sel]
foco = st.sidebar.selectbox(
    "🎯 Usina em destaque", opcoes_foco, index=0,
    help="A usina escolhida fica colorida nos gráficos e as demais em cinza, "
         "para enxergar onde ela está em relação ao grupo.",
)
foco = None if foco == "Nenhuma" else foco

st.sidebar.markdown("**Limites de crédito**")
lim_alav = st.sidebar.number_input("Net Debt / EBITDA máximo (x)", 0.0, 20.0, 3.0, 0.5)
lim_liq = st.sidebar.number_input("Índice de Liquidez mínimo (x)", 0.0, 10.0, 1.0, 0.1)
st.sidebar.caption("Safra = ano-safra abr–mar. Data-base até junho conta na safra encerrada.")

if not usinas_sel:
    st.info("Selecione ao menos uma usina na barra lateral.")
    st.stop()

base = df[df["usina"].isin(usinas_sel)].copy()
ordem_sel = [u for u in ORDEM if u in usinas_sel]
# Se houver mais de uma linha por usina na mesma safra, vale a de data-base mais recente
unico = base.sort_values("data_base").drop_duplicates(["usina", "safra"], keep="last")
atual = unico[unico["safra"] == safra_atual].set_index("usina").reindex(ordem_sel).dropna(how="all")
anterior = (
    unico[unico["safra"] == safra_comp].set_index("usina").reindex(ordem_sel).dropna(how="all")
    if safra_comp else pd.DataFrame()
)
LIMITES = {"nd_ebitda": lim_alav, "liquidez": lim_liq}


def cor_usina(u):
    """Cor da usina respeitando o destaque."""
    if foco is None or u == foco:
        return CORES.get(u, COR_OUTRAS)
    return CINZA_FUNDO


def layout(fig, altura=420, legenda=True):
    fig.update_layout(
        template="plotly_white", height=altura, margin=dict(l=10, r=10, t=95 if legenda else 45, b=10),
        title_y=0.985, title_yanchor="top", title_x=0, title_xref="paper",
        font=dict(family="Arial, sans-serif", size=12, color="#191919"),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0, title=None) if legenda else None,
        showlegend=legenda, hoverlabel=dict(font_size=12), separators=",.",
    )
    fig.update_xaxes(showgrid=False, linecolor="#BFBFBF")
    fig.update_yaxes(gridcolor="#EDEDED", zerolinecolor="#BFBFBF")
    return fig


def eixo_fmt(fig, tipo, eixo="y", **kw):
    upd = fig.update_yaxes if eixo == "y" else fig.update_xaxes
    if tipo == "pct":
        upd(tickformat=".0%", **kw)
    elif tipo == "x":
        upd(ticksuffix="x", **kw)
    else:
        upd(tickformat=",.0f" if tipo in ("num", "mm", "int") else ",.1f", **kw)
    return fig


def hover_fmt(tipo):
    return {"pct": ":.1%", "x": ":.2f", "mm": ":,.1f", "num2": ":,.2f", "num1": ":,.1f"}.get(tipo, ":,.0f")


_CONTADOR_GRAFICOS = iter(range(10_000))


def mostrar_grafico(fig, onde=st):
    """Exibe o gráfico com chave única (evita IDs duplicados quando dois gráficos são iguais)."""
    onde.plotly_chart(fig, width="stretch", key=f"grafico_{next(_CONTADOR_GRAFICOS)}",
                      config={"displaylogo": False, "locale": "pt-BR"})


def legenda_cores():
    st.caption(
        "🟦 azul = melhor posição no grupo · ⬜ cinza = meio · 🟥 vermelho = pior posição. "
        "Indicadores sem cor são neutros (tamanho, mix) e não indicam melhor ou pior."
    )


# --------------------------------------------------------------------------------------
# Componentes de gráfico reutilizáveis
# --------------------------------------------------------------------------------------
def grafico_distribuicao(dados, indicadores, altura_linha=112):
    """Uma faixa por indicador: cada ponto é uma usina, faixa cinza = 50% centrais, linha = mediana."""
    inds = [k for k in indicadores if k in dados.columns and dados[k].notna().any()]
    if not inds:
        return None
    titulos = []
    for k in inds:
        melhor = IND[k][3]
        seta = "  → maior é melhor" if melhor == "alto" else "  ← menor é melhor" if melhor == "baixo" else ""
        titulos.append(f"<b>{rotulo(k)}</b><span style='color:#666666'>{seta}</span>")
    fig = make_subplots(rows=len(inds), cols=1, subplot_titles=titulos, vertical_spacing=0.55 / len(inds))
    for i, k in enumerate(inds, start=1):
        tipo, melhor = IND[k][1], IND[k][3]
        s = dados[k].dropna().sort_values()
        q1, med, q3 = s.quantile(0.25), s.median(), s.quantile(0.75)
        vmin, vmax = s.min(), s.max()
        pad = (vmax - vmin) * 0.08 or abs(vmax) * 0.1 or 1
        fig.add_vrect(x0=q1, x1=q3, fillcolor="#EEF1F5", line_width=0, layer="below", row=i, col=1)
        fig.add_vline(x=med, line_color="#7f7f7f", line_width=1.5, layer="below", row=i, col=1)
        if k in LIMITES:
            fig.add_vline(x=LIMITES[k], line_color=COR_PIOR, line_dash="dash", line_width=1, layer="below", row=i, col=1)
        # rótulos alternados acima/abaixo para reduzir sobreposição
        posicoes = ["top center" if j % 2 == 0 else "bottom center" for j in range(len(s))]
        cores = [cor_usina(u) for u in s.index]
        tamanhos = [20 if u == foco else 14 for u in s.index]
        texto = [f"<b>{u}</b>" if u == foco else u for u in s.index]
        fig.add_scatter(
            x=s.values, y=[0] * len(s), mode="markers+text", text=texto, textposition=posicoes,
            textfont=dict(size=11, color="#191919"),
            marker=dict(size=tamanhos, color=cores, line=dict(color="white", width=2)),
            customdata=[[u, fmt(v, tipo), fmt(med, tipo)] for u, v in s.items()],
            hovertemplate="<b>%{customdata[0]}</b><br>%{customdata[1]}<br>Mediana do grupo: %{customdata[2]}<extra></extra>",
            row=i, col=1, showlegend=False, cliponaxis=False,
        )
        xr = [vmin - pad, vmax + pad]
        if k in LIMITES:
            xr = [min(xr[0], LIMITES[k] - pad), max(xr[1], LIMITES[k] + pad)]
        eixo_fmt(fig, tipo, "x", row=i, col=1, range=xr, showgrid=True, gridcolor="#F2F2F2")
        fig.update_yaxes(visible=False, range=[-1.3, 1.3], row=i, col=1)
    for a in fig.layout.annotations[: len(inds)]:
        a.update(x=0, xanchor="left", font_size=13)
    layout(fig, altura_linha * len(inds) + 40, legenda=False)
    fig.update_layout(margin=dict(t=30, b=10, l=10, r=10))
    return fig


def grafico_matriz(cur, prev, kx, ky, tamanho=None, referencia="Mediana do grupo", trajetoria=False, altura=520):
    """Dispersão X × Y com linhas de referência, quadrante 'melhor em ambos' e trajetória opcional."""
    cols = list({kx, ky, "receita"} | ({tamanho} if tamanho else set()))
    d = cur.reset_index()[["usina"] + [c for c in cols if c in cur.columns]].dropna(subset=[kx, ky])
    if d.empty:
        return None, []
    tx, ty = IND[kx][1], IND[ky][1]
    mx_, my_ = IND[kx][3], IND[ky][3]
    fig = go.Figure()

    if referencia == "Limites de crédito" and (kx in LIMITES or ky in LIMITES):
        rx, ry = LIMITES.get(kx, d[kx].median()), LIMITES.get(ky, d[ky].median())
        nome_ref = "limite"
    else:
        rx, ry = d[kx].median(), d[ky].median()
        nome_ref = "mediana"
    fig.add_vline(x=rx, line_dash="dash", line_color="#9c9c9c", line_width=1,
                  annotation_text=f"{nome_ref} {fmt(rx, tx)}", annotation_position="bottom right",
                  annotation_font=dict(size=10, color="#666666"))
    fig.add_hline(y=ry, line_dash="dash", line_color="#9c9c9c", line_width=1,
                  annotation_text=f"{nome_ref} {fmt(ry, ty)}", annotation_position="right",
                  annotation_font=dict(size=10, color="#666666"))

    # Quadrantes: canto "melhor em ambos" e "pior em ambos" (só quando os dois eixos têm direção)
    if mx_ and my_:
        bx_dir = 1 if mx_ == "alto" else 0
        by_dir = 1 if my_ == "alto" else 0
        for bom, txt, cor in ((True, "✓ melhor nos dois", COR_MELHOR), (False, "✗ pior nos dois", COR_PIOR)):
            xa = bx_dir if bom else 1 - bx_dir
            ya = by_dir if bom else 1 - by_dir
            fig.add_annotation(x=0.99 if xa else 0.01, y=0.99 if ya else 0.01, xref="x domain", yref="y domain",
                               text=f"<b>{txt}</b>", showarrow=False, font=dict(color=cor, size=12),
                               xanchor="right" if xa else "left", yanchor="top" if ya else "bottom",
                               bgcolor="rgba(255,255,255,0.8)")

    # Trajetória a partir da safra de comparação
    if trajetoria and prev is not None and not prev.empty:
        for _, r in d.iterrows():
            u = r["usina"]
            if u in prev.index and pd.notna(prev.at[u, kx]) and pd.notna(prev.at[u, ky]):
                x0, y0 = prev.at[u, kx], prev.at[u, ky]
                fig.add_scatter(x=[x0], y=[y0], mode="markers", showlegend=False, hoverinfo="skip",
                                marker=dict(size=8, color="white", line=dict(color=cor_usina(u), width=1.5)))
                fig.add_annotation(x=r[kx], y=r[ky], ax=x0, ay=y0, axref="x", ayref="y", xref="x", yref="y",
                                   showarrow=True, arrowhead=2, arrowsize=1.1, arrowwidth=1.5,
                                   arrowcolor=cor_usina(u), opacity=0.8, standoff=9, text="")

    smax = d[tamanho].abs().max() if tamanho and tamanho in d and d[tamanho].notna().any() else None
    ordem_plot = sorted(d.index, key=lambda i: d.at[i, "usina"] == foco)  # destaque por cima
    # rótulo embaixo quando há outra usina logo acima (reduz sobreposição de nomes)
    ax_ = (d[kx] - d[kx].min()) / ((d[kx].max() - d[kx].min()) or 1)
    ay_ = (d[ky] - d[ky].min()) / ((d[ky].max() - d[ky].min()) or 1)
    pos_txt = {}
    for i in d.index:
        vizinho_acima = any(abs(ax_[j] - ax_[i]) < 0.12 and 0 < ay_[j] - ay_[i] < 0.18 for j in d.index if j != i)
        pos_txt[i] = "bottom center" if vizinho_acima else "top center"
    for i in ordem_plot:
        r = d.loc[i]
        u = r["usina"]
        if smax:
            tam = 16 + 38 * (abs(r[tamanho]) / smax) ** 0.5 if pd.notna(r[tamanho]) else 14
        else:
            tam = 16
        if u == foco:
            tam += 6
        extra = f"<br>{rotulo(tamanho)}: {fmt(r[tamanho], IND[tamanho][1])}" if tamanho else ""
        fig.add_scatter(
            x=[r[kx]], y=[r[ky]], mode="markers+text", name=u, text=[f"<b>{u}</b>" if u == foco else u],
            textposition=pos_txt[i], textfont=dict(color="#191919", size=11),
            marker=dict(size=tam, color=cor_usina(u), opacity=0.9, line=dict(color="white", width=2)),
            hovertemplate=(f"<b>{u}</b><br>{rotulo(kx)}: {fmt(r[kx], tx)}<br>{rotulo(ky)}: {fmt(r[ky], ty)}"
                           f"{extra}<extra></extra>"),
            showlegend=False, cliponaxis=False,
        )
    layout(fig, altura, legenda=False)
    eixo_fmt(fig, tx, "x", title=rotulo(kx), zeroline=False)
    eixo_fmt(fig, ty, "y", title=rotulo(ky), zeroline=False)
    # margem nos eixos para caber rótulos e limites
    for eixo, k, ref in (("x", kx, rx), ("y", ky, ry)):
        vals = list(d[k]) + [ref]
        if trajetoria and not anterior.empty and k in anterior:
            vals += list(anterior[k].dropna())
        lo, hi = min(vals), max(vals)
        pad = (hi - lo) * 0.12 or 1
        (fig.update_xaxes if eixo == "x" else fig.update_yaxes)(range=[lo - pad, hi + pad])
    sem = sorted(set(cur.index) - set(d["usina"]))
    return fig, sem


def grafico_halteres(cur, prev, k, altura=None):
    """Variação entre safras: ponto vazio = safra anterior, ponto cheio = safra atual; azul melhorou, vermelho piorou."""
    tipo, melhor = IND[k][1], IND[k][3]
    d = pd.DataFrame({"atual": cur[k], "ant": prev[k] if k in prev else np.nan}).dropna(subset=["atual"])
    if d.empty:
        return None
    d = d.sort_values("atual", ascending=(melhor != "baixo"))
    fig = go.Figure()
    for u, r in d.iterrows():
        if pd.notna(r["ant"]):
            delta = r["atual"] - r["ant"]
            if melhor is None or delta == 0:
                cor = "#7f7f7f"
            else:
                cor = COR_MELHOR if (delta > 0) == (melhor == "alto") else COR_PIOR
            fig.add_scatter(x=[r["ant"], r["atual"]], y=[u, u], mode="lines", showlegend=False, hoverinfo="skip",
                            line=dict(color=cor, width=3), opacity=0.55 if foco and u != foco else 1)
            fig.add_scatter(x=[r["ant"]], y=[u], mode="markers", showlegend=False,
                            marker=dict(size=10, color="white", line=dict(color=cor, width=2)),
                            hovertemplate=f"{u}<br>Safra {safra_comp}: {fmt(r['ant'], tipo)}<extra></extra>")
        else:
            cor = "#7f7f7f"
        _, txt = fmt_delta(r["atual"], r["ant"], tipo)
        fig.add_scatter(
            x=[r["atual"]], y=[u], mode="markers+text", showlegend=False,
            marker=dict(size=14 if u != foco else 18, color=cor, line=dict(color="white", width=2)),
            hovertemplate=f"<b>{u}</b><br>Safra {safra_atual}: {fmt(r['atual'], tipo)}"
                          + (f"<br>Variação: {txt}" if txt else "") + "<extra></extra>",
        )
        fig.add_annotation(x=1.01, xref="paper", y=u, yref="y", xanchor="left", showarrow=False,
                           text=f"<b>{fmt(r['atual'], tipo)}</b>" + (f"  <span style='color:{cor}'>{txt}</span>" if txt else ""),
                           font=dict(size=11, color="#191919"))
    if k in LIMITES:
        fig.add_vline(x=LIMITES[k], line_dash="dash", line_color=COR_PIOR, line_width=1)
    seta = " (← menor é melhor)" if melhor == "baixo" else " (maior é melhor →)" if melhor == "alto" else ""
    layout(fig, altura or 70 + 40 * len(d), legenda=False)
    eixo_fmt(fig, tipo, "x", showgrid=True, gridcolor="#F2F2F2")
    fig.update_layout(title=dict(text=rotulo(k) + seta, font_size=14), margin=dict(r=150))
    fig.update_yaxes(tickfont=dict(size=12), showgrid=False,
                     ticktext=[f"<b>{u}</b>" if u == foco else u for u in d.index], tickvals=list(d.index))
    return fig


def tabela_heat(cur, indicadores, com_mediana=True, com_grupo=True):
    """Quadro no formato da planilha antiga (indicador × usina), colorido pela posição relativa."""
    usinas = list(cur.index)
    linhas, estilos = [], []
    for k in indicadores:
        if k not in cur.columns:
            continue
        lab, tipo, grupo, melhor = IND[k]
        serie = cur[k]
        sc = score_relativo(serie, melhor) if tipo != "txt" else pd.Series(dtype=float)
        linha = ({"Grupo": grupo} if com_grupo else {}) | {"Indicador": lab}
        est = ({"Grupo": ""} if com_grupo else {}) | {"Indicador": ""}
        for u in usinas:
            linha[u] = fmt(serie.get(u), tipo)
            est[u] = cor_heat(sc.get(u), melhor) if tipo != "txt" else ""
        if com_mediana:
            linha["Mediana"] = fmt(serie.median(), tipo) if tipo != "txt" else "–"
            est["Mediana"] = "font-style: italic; color: #555555"
        linhas.append(linha)
        estilos.append(est)
    tab, css = pd.DataFrame(linhas), pd.DataFrame(estilos)
    return tab, css


def mostrar_tabela_estilizada(tab, css, altura=None):
    sty = tab.style.apply(lambda _: css, axis=None)
    st.dataframe(sty, hide_index=True, width="stretch", height=altura or min(38 + 35 * len(tab), 1200),
                 column_config={"Grupo": st.column_config.TextColumn(width="medium"),
                                "Indicador": st.column_config.TextColumn(width="medium")})


# --------------------------------------------------------------------------------------
# Cabeçalho
# --------------------------------------------------------------------------------------
st.title("Monitor de Usinas de Açúcar e Etanol")
st.caption(
    f"Safra de referência **{safra_atual}**"
    + (f" · comparação com **{safra_comp}**" if safra_comp else "")
    + f" · {len(atual)} usina(s) com dados na safra"
    + (f" · destaque: **{foco}**" if foco else "")
    + " · valores em R$ milhões, salvo indicação"
)

tabs = st.tabs([
    "🧭 Painel", "📍 Distribuição", "🔀 Matriz", "🏦 Crédito",
    "🌱 Operacional", "📈 Evolução", "🔎 Ficha da Usina", "🗂️ Base de Dados",
])

# ======================================================================================
# 1. PAINEL — visão da planilha antiga, colorida pela posição no grupo
# ======================================================================================
with tabs[0]:
    # KPIs: mediana do grupo e variação da mediana
    st.markdown(f"##### Mediana do grupo · Safra {safra_atual}")
    kpis = ["nd_ebitda", "liquidez", "ebitda_pct", "pl_ativo", "atr", "receita_tc"]
    cols = st.columns(len(kpis))
    for c, k in zip(cols, kpis):
        tipo, melhor = IND[k][1], IND[k][3]
        m1 = atual[k].median() if k in atual else np.nan
        m0 = anterior[k].median() if not anterior.empty else np.nan
        _, txt = fmt_delta(m1, m0, tipo)
        c.metric(rotulo(k), fmt(m1, tipo), txt,
                 delta_color="normal" if melhor == "alto" else "inverse" if melhor == "baixo" else "off",
                 help=f"Mediana das {atual[k].notna().sum()} usinas com dado. Variação vs mediana de {safra_comp}."
                 if safra_comp else None)

    # Alertas de crédito
    alertas = []
    for u, r in atual.iterrows():
        motivos = []
        if pd.notna(r["nd_ebitda"]) and r["nd_ebitda"] > lim_alav:
            motivos.append(f"ND/EBITDA {fmt(r['nd_ebitda'], 'x')} acima do limite")
        if pd.notna(r["liquidez"]) and r["liquidez"] < lim_liq:
            motivos.append(f"Liquidez {fmt(r['liquidez'], 'x')} abaixo do mínimo")
        if pd.notna(r["ll"]) and r["ll"] < 0:
            motivos.append(f"prejuízo de R$ {fmt(abs(r['ll']), 'mm')} MM")
        if not anterior.empty and u in anterior.index:
            d_al = r["nd_ebitda"] - anterior.at[u, "nd_ebitda"]
            d_mg = r["ebitda_pct"] - anterior.at[u, "ebitda_pct"]
            if pd.notna(d_al) and d_al >= 0.5:
                motivos.append(f"alavancagem subiu {br(d_al, 2)}x")
            if pd.notna(d_mg) and d_mg <= -0.05:
                motivos.append(f"margem EBITDA caiu {br(abs(d_mg) * 100, 1)} p.p.")
        if motivos:
            alertas.append((u, motivos))
    with st.expander(f"🚦 Pontos de atenção ({len(alertas)} usina(s))", expanded=bool(alertas)):
        if alertas:
            for u, motivos in alertas:
                st.markdown(f"- **{u}**: " + "; ".join(motivos))
            st.caption(f"Critérios: ND/EBITDA > {fmt(lim_alav, 'x')}, Liquidez < {fmt(lim_liq, 'x')}, "
                       "lucro líquido negativo, alta de 0,5x ou mais na alavancagem, queda de 5 p.p. ou mais na margem EBITDA.")
        else:
            st.success("Nenhum ponto de atenção pelos critérios atuais.")

    st.divider()
    st.markdown(f"##### Quadro comparativo · Safra {safra_atual}")
    c1, c2 = st.columns([3, 1])
    grupos = list(dict.fromkeys(v[2] for v in IND.values()))
    grupos_sel = c1.multiselect("Grupos de indicadores", grupos, default=grupos, key="grp")
    modo = c2.segmented_control("Mostrar", ["Valores", "Variação"], default="Valores", key="modo_quadro",
                                disabled=safra_comp is None)
    inds_quadro = [k for k in IND if IND[k][2] in grupos_sel]
    if not inds_quadro:
        st.info("Selecione ao menos um grupo.")
    elif modo == "Variação" and safra_comp:
        linhas, estilos = [], []
        for k in inds_quadro:
            lab, tipo, grupo, melhor = IND[k]
            if tipo == "txt" or grupo == "Perfil" or k == "capacidade":
                continue
            deltas = {}
            linha, est = {"Grupo": grupo, "Indicador": lab}, {"Grupo": "", "Indicador": ""}
            for u in atual.index:
                v0 = anterior.at[u, k] if u in anterior.index else np.nan
                dv, txt = fmt_delta(atual.at[u, k], v0, tipo)
                if tipo not in ("pct", "x") and dv is not None and v0:
                    dv = dv / abs(v0)
                deltas[u] = dv
                linha[u] = txt or "–"
            escala = max([abs(x) for x in deltas.values() if x is not None and pd.notna(x)] or [0])
            for u in atual.index:
                est[u] = css_delta(deltas[u], escala, melhor)
            linhas.append(linha)
            estilos.append(est)
        mostrar_tabela_estilizada(pd.DataFrame(linhas), pd.DataFrame(estilos))
        st.caption(f"Variação {safra_comp} → {safra_atual}: p.p. para percentuais, diferença em x para múltiplos e % "
                   "para valores. 🟦 azul = melhorou · 🟥 vermelho = piorou (intensidade = tamanho da variação).")
    else:
        tab, css = tabela_heat(atual, inds_quadro)
        mostrar_tabela_estilizada(tab, css)
        legenda_cores()
        st.download_button("⬇️ Baixar quadro (CSV)", tab.to_csv(index=False, sep=";").encode("utf-8-sig"),
                           f"quadro_comparativo_{safra_atual.replace('/', '-')}.csv", "text/csv")

    st.divider()
    st.markdown("##### Melhor e pior do grupo por indicador")
    linhas = []
    for k in ["nd_ebitda", "liquidez", "pl_ativo", "ebitda_pct", "ml_pct", "mc_pct", "atr", "tch",
              "acucar_tc", "receita_tc"]:
        lab, tipo, _, melhor = IND[k]
        s = atual[k].dropna()
        if s.empty:
            continue
        ub = s.idxmin() if melhor == "baixo" else s.idxmax()
        up = s.idxmax() if melhor == "baixo" else s.idxmin()
        linhas.append({"Indicador": lab, "🟦 Melhor": f"{ub} · {fmt(s[ub], tipo)}",
                       "Mediana": fmt(s.median(), tipo), "🟥 Pior": f"{up} · {fmt(s[up], tipo)}",
                       "Amplitude": fmt(s.max() - s.min(), tipo)})
    st.dataframe(pd.DataFrame(linhas), hide_index=True, width="stretch")

# ======================================================================================
# 2. DISTRIBUIÇÃO — onde cada usina está em cada indicador
# ======================================================================================
with tabs[1]:
    st.subheader(f"Onde cada usina está · Safra {safra_atual}")
    st.caption(
        "Cada ponto é uma usina. A **faixa cinza** contém as 50% centrais do grupo (do 1º ao 3º quartil) e a "
        "**linha cinza** é a mediana. Linha vermelha tracejada = limite de crédito. "
        "Use **🎯 Usina em destaque** na barra lateral para focar em uma usina."
    )
    conj = st.segmented_control("Conjunto de indicadores", list(CONJUNTOS) + ["Escolher…"],
                                default="Crédito", key="conj_dist")
    if conj == "Escolher…":
        inds_dist = st.multiselect("Indicadores", NUMERICOS, format_func=rotulo,
                                   default=["nd_ebitda", "ebitda_pct", "atr"], key="ind_dist")
    else:
        inds_dist = CONJUNTOS.get(conj or "Crédito", [])
    fig = grafico_distribuicao(atual, inds_dist)
    if fig is None:
        st.info("Sem dados para os indicadores escolhidos.")
    else:
        mostrar_grafico(fig, st)

    st.markdown("##### Estatísticas do grupo")
    linhas = []
    for k in inds_dist:
        if k not in atual:
            continue
        lab, tipo, _, melhor = IND[k]
        s = atual[k].dropna()
        if s.empty:
            continue
        linha = {"Indicador": lab, "Mín": fmt(s.min(), tipo), "1º quartil": fmt(s.quantile(.25), tipo),
                 "Mediana": fmt(s.median(), tipo), "Média": fmt(s.mean(), tipo),
                 "3º quartil": fmt(s.quantile(.75), tipo), "Máx": fmt(s.max(), tipo)}
        if foco:
            v = atual.at[foco, k] if foco in atual.index else np.nan
            linha[foco] = fmt(v, tipo)
            linha["Posição"] = posicao_txt(atual[k], foco, melhor)
            if pd.notna(v):
                if v < s.quantile(.25):
                    faixa = "abaixo do 1º quartil"
                elif v > s.quantile(.75):
                    faixa = "acima do 3º quartil"
                else:
                    faixa = "nos 50% centrais"
                linha["Faixa"] = faixa
        linhas.append(linha)
    if linhas:
        st.dataframe(pd.DataFrame(linhas), hide_index=True, width="stretch")
        if foco:
            st.caption("Posição: 1º = melhor do grupo (ou maior valor, nos indicadores neutros).")

    st.divider()
    st.markdown("##### Mapa de posição (ranking de cada usina em cada indicador)")
    st.caption("Número = posição no grupo (1 = melhor). Cor = posição relativa: azul melhor, vermelho pior.")
    inds_rank = [k for k in NUMERICOS if IND[k][3] is not None and k in atual and atual[k].notna().any()]
    if inds_rank:
        z, txt = [], []
        for k in inds_rank:
            sc = score_relativo(atual[k], IND[k][3])
            z.append([sc.get(u) for u in atual.index])
            s = atual[k].dropna()
            rk = s.rank(method="min", ascending=(IND[k][3] == "baixo"))
            txt.append([f"{int(rk[u])}º" if u in rk.index else "–" for u in atual.index])
        hover = [[f"{u}<br>{rotulo(k)}: {fmt(atual.at[u, k], IND[k][1])}<br>Posição: {t}"
                  for u, t in zip(atual.index, linha_t)] for k, linha_t in zip(inds_rank, txt)]
        escala = [[0, "rgb%s" % (HEAT_PIOR,)], [0.5, "rgb%s" % (HEAT_NEUTRO,)], [1, "rgb%s" % (HEAT_MELHOR,)]]
        fig = go.Figure(go.Heatmap(
            z=z, x=[f"<b>{u}</b>" if u == foco else u for u in atual.index], y=[rotulo(k) for k in inds_rank],
            text=txt, texttemplate="%{text}", textfont=dict(size=12, color="#191919"),
            colorscale=escala, zmin=0, zmax=1, showscale=False, xgap=2, ygap=2,
            hovertext=hover, hovertemplate="%{hovertext}<extra></extra>",
        ))
        layout(fig, 60 + 30 * len(inds_rank), legenda=False)
        fig.update_layout(margin=dict(t=10))
        fig.update_xaxes(side="top", showline=False)
        fig.update_yaxes(autorange="reversed", showgrid=False)
        mostrar_grafico(fig, st)

# ======================================================================================
# 3. MATRIZ — cruze dois indicadores quaisquer
# ======================================================================================
with tabs[2]:
    st.subheader(f"Matriz de posicionamento · Safra {safra_atual}")
    PRESETS = {
        "Alavancagem × Liquidez": ("nd_ebitda", "liquidez", "receita"),
        "Alavancagem × Margem EBITDA": ("nd_ebitda", "ebitda_pct", "receita"),
        "Margem EBITDA × PL/Ativo": ("ebitda_pct", "pl_ativo", "receita"),
        "ATR × TCH": ("tch", "atr", "moagem"),
        "Receita/t cana × Margem EBITDA": ("receita_tc", "ebitda_pct", "moagem"),
        "Personalizado": None,
    }
    c1, c2, c3, c4 = st.columns([2, 2, 2, 2])
    preset = c1.selectbox("Visão", list(PRESETS), key="preset")
    if PRESETS[preset]:
        kx, ky, ks = PRESETS[preset]
    else:
        kx = c2.selectbox("Eixo X", NUMERICOS, format_func=rotulo, index=NUMERICOS.index("nd_ebitda"), key="mx")
        ky = c3.selectbox("Eixo Y", NUMERICOS, format_func=rotulo, index=NUMERICOS.index("ebitda_pct"), key="my")
        ks = c4.selectbox("Tamanho da bolha", [None] + NUMERICOS,
                          format_func=lambda k: "Nenhum" if k is None else rotulo(k), index=0, key="ms")
    c1, c2 = st.columns(2)
    refs = ["Mediana do grupo"] + (["Limites de crédito"] if (kx in LIMITES or ky in LIMITES) else [])
    ref = c1.radio("Linhas de referência", refs, horizontal=True, key="mref")
    traj = c2.toggle(f"Mostrar trajetória desde {safra_comp}" if safra_comp else "Mostrar trajetória",
                     value=False, disabled=safra_comp is None, key="mtraj")
    fig, sem = grafico_matriz(atual, anterior, kx, ky, ks, ref, traj)
    if fig is None:
        st.info("Sem dados suficientes para esses dois indicadores.")
    else:
        mostrar_grafico(fig, st)
        notas = []
        if ks:
            notas.append(f"Tamanho da bolha = {rotulo(ks)}")
        if traj:
            notas.append(f"seta: posição em {safra_comp} (círculo vazio) → {safra_atual}")
        if sem:
            notas.append("sem dado: " + ", ".join(sem))
        if notas:
            st.caption(" · ".join(notas))

# ======================================================================================
# 4. CRÉDITO
# ======================================================================================
with tabs[3]:
    st.subheader(f"Alavancagem × Liquidez · Safra {safra_atual}")
    traj_c = st.toggle(f"Mostrar trajetória desde {safra_comp}" if safra_comp else "Mostrar trajetória",
                       value=bool(safra_comp), disabled=safra_comp is None, key="ctraj")
    fig, sem = grafico_matriz(atual, anterior, "nd_ebitda", "liquidez", "receita", "Limites de crédito", traj_c)
    if fig is not None:
        mostrar_grafico(fig, st)
        st.caption(f"Linhas = limites (ND/EBITDA {fmt(lim_alav, 'x')} e Liquidez {fmt(lim_liq, 'x')}), ajustáveis na "
                   "barra lateral. Tamanho da bolha = Receita Líquida."
                   + (" Sem dado: " + ", ".join(sem) if sem else ""))

    st.divider()
    st.subheader("O que mudou entre as safras" if safra_comp else "Indicadores de crédito")
    if safra_comp:
        st.caption(f"⚪ círculo vazio = {safra_comp} · ⬤ ponto cheio = {safra_atual} · "
                   "🟦 linha azul = melhorou · 🟥 linha vermelha = piorou. Ordenado do melhor (em cima) para o pior.")
    c1, c2 = st.columns(2)
    for i, k in enumerate(["nd_ebitda", "liquidez", "ebitda_pct", "pl_ativo", "ml_pct", "divida"]):
        fig = grafico_halteres(atual, anterior if not anterior.empty else pd.DataFrame(index=atual.index), k)
        if fig is not None:
            mostrar_grafico(fig, (c1 if i % 2 == 0 else c2))

    st.divider()
    st.subheader("Estrutura de capital (% do Ativo Total)")
    ec = atual[["ativo", "pl", "divida"]].dropna()
    if not ec.empty:
        ec = ec.assign(outros=lambda d: (d["ativo"] - d["pl"] - d["divida"]).clip(lower=0))
        for c in ("pl", "divida", "outros"):
            ec[c + "_p"] = ec[c] / ec["ativo"]
        ec = ec.sort_values("pl_p")
        fig = go.Figure()
        for c, nome, cor, tcor in (("pl", "Patrimônio Líquido", COR_MELHOR, "white"),
                                   ("divida", "Endividamento", "#f47230", "#191919"),
                                   ("outros", "Outros passivos", "#D9D9D9", "#191919")):
            fig.add_bar(y=ec.index, x=ec[c + "_p"], name=nome, orientation="h", marker_color=cor,
                        text=[fmt(v, "pct") for v in ec[c + "_p"]], textposition="inside",
                        insidetextanchor="middle", textfont_color=tcor,
                        customdata=ec[c], hovertemplate="%{y}<br>" + nome + ": %{x:.1%} (R$ %{customdata:,.1f} MM)<extra></extra>")
        fig.update_traces(marker_line_color="white", marker_line_width=2)
        fig.update_layout(barmode="stack", legend_traceorder="normal")
        layout(fig, 90 + 42 * len(ec))
        fig.update_xaxes(tickformat=".0%", range=[0, 1])
        mostrar_grafico(fig, st)
        st.caption("Outros passivos = Ativo Total − Patrimônio Líquido − Endividamento.")

# ======================================================================================
# 5. OPERACIONAL
# ======================================================================================
with tabs[4]:
    st.subheader(f"Indicadores agrícolas e industriais · Safra {safra_atual}")
    c1, c2 = st.columns(2)
    with c1:
        fig, sem = grafico_matriz(atual, anterior, "tch", "atr", "moagem", "Mediana do grupo", False, altura=460)
        if fig is None:
            st.info("Sem dados de ATR e TCH.")
        else:
            fig.update_layout(title=dict(text="ATR × TCH · bolha = moagem", font_size=14), margin=dict(t=45))
            mostrar_grafico(fig, st)
            if sem:
                st.caption("Sem TCH ou ATR informado: " + ", ".join(sem))
    with c2:
        mx = atual[["mix_acucar", "mix_etanol"]].dropna(how="all")
        if mx.empty:
            st.info("Sem dados de mix.")
        else:
            mx = mx.sort_values("mix_acucar")
            fig = go.Figure()
            fig.add_bar(y=mx.index, x=mx["mix_acucar"], name="Açúcar", orientation="h", marker_color=AZUL,
                        text=[fmt(v, "pct") for v in mx["mix_acucar"]], textposition="inside",
                        insidetextanchor="middle", textfont_color="white",
                        hovertemplate="%{y}<br>Açúcar: %{x:.1%}<extra></extra>")
            fig.add_bar(y=mx.index, x=mx["mix_etanol"], name="Etanol", orientation="h", marker_color="#00b894",
                        text=[fmt(v, "pct") for v in mx["mix_etanol"]], textposition="inside",
                        insidetextanchor="middle", textfont_color="#191919",
                        hovertemplate="%{y}<br>Etanol: %{x:.1%}<extra></extra>")
            fig.add_vline(x=mx["mix_acucar"].median(), line_dash="dot", line_color="#191919", line_width=1,
                          annotation_text="mediana açúcar", annotation_position="top",
                          annotation_font=dict(size=10, color="#666666"))
            fig.update_traces(marker_line_color="white", marker_line_width=2)
            fig.update_layout(barmode="stack", title=dict(text="Mix de produção", font_size=14),
                              legend_traceorder="normal")
            layout(fig, 460)
            fig.update_xaxes(tickformat=".0%", range=[0, 1])
            mostrar_grafico(fig, st)

    st.divider()
    st.subheader("Moagem × capacidade")
    mg = atual[["capacidade", "moagem"]].copy()
    if not anterior.empty:
        mg["moagem_ant"] = anterior["moagem"].reindex(mg.index)
    mg = mg.dropna(subset=["moagem"]).sort_values("capacidade")
    if not mg.empty:
        mg["uso"] = (mg["moagem"] / mg["capacidade"]).where(mg["capacidade"] > 0)
        fig = go.Figure()
        fig.add_bar(y=mg.index, x=mg["capacidade"], orientation="h", name="Capacidade",
                    marker_color="#E4E7EC", width=0.75,
                    hovertemplate="%{y}<br>Capacidade: %{x:,.0f} mil t<extra></extra>")
        fig.add_bar(y=mg.index, x=mg["moagem"], orientation="h", name=f"Moagem {safra_atual}",
                    marker_color=[cor_usina(u) if foco else AZUL for u in mg.index], width=0.4,
                    hovertemplate="%{y}<br>Moagem: %{x:,.0f} mil t<extra></extra>")
        if "moagem_ant" in mg:
            fig.add_scatter(y=mg.index, x=mg["moagem_ant"], mode="markers", name=f"Moagem {safra_comp}",
                            marker=dict(symbol="line-ns", size=22, line=dict(color="#191919", width=2.5)),
                            hovertemplate="%{y}<br>" + f"Moagem {safra_comp}: " + "%{x:,.0f} mil t<extra></extra>")
        for u_, r_ in mg.iterrows():
            fig.add_annotation(x=1.01, xref="paper", y=u_, yref="y", xanchor="left", showarrow=False,
                               text=f"<b>{fmt(r_['moagem'], 'num')}</b> mil t · uso {fmt(r_['uso'], 'pct')}",
                               font=dict(size=11, color="#191919"))
        fig.update_layout(barmode="overlay")
        layout(fig, 110 + 46 * len(mg))
        fig.update_xaxes(title="mil t", tickformat=",.0f", showgrid=True, gridcolor="#F2F2F2")
        fig.update_layout(margin=dict(r=170))
        mostrar_grafico(fig, st)
        st.caption("Barra clara = capacidade de moagem · barra escura = moagem realizada"
                   + (f" · traço preto = moagem em {safra_comp}" if "moagem_ant" in mg else "")
                   + " · uso = moagem ÷ capacidade.")

    st.divider()
    st.subheader("Produção e produtividade")
    tab, css = tabela_heat(atual, ["moagem", "cana_propria", "atr", "tch", "mix_acucar", "mix_etanol",
                                   "acucar", "etanol", "energia", "acucar_tc", "etanol_tc", "receita_tc"],
                           com_grupo=False)
    mostrar_tabela_estilizada(tab, css)
    legenda_cores()

# ======================================================================================
# 6. EVOLUÇÃO
# ======================================================================================
with tabs[5]:
    st.subheader("Evolução histórica por safra")
    if len(SAFRAS) < 2:
        st.info("A evolução aparece quando houver pelo menos duas safras na base.")
    c1, c2 = st.columns([3, 1])
    inds_ev = c1.multiselect(
        "Indicadores (um gráfico por indicador)", NUMERICOS, format_func=rotulo,
        default=["nd_ebitda", "ebitda_pct", "liquidez", "atr"], key="ind_ev", max_selections=8,
    )
    mostrar_med = c2.toggle("Mostrar mediana do grupo", value=True, key="ev_med")
    if foco:
        st.caption(f"Em destaque: **{foco}**. As demais usinas aparecem em cinza.")
    cols = st.columns(2)
    for i, k in enumerate(inds_ev):
        tipo = IND[k][1]
        dd = unico[["usina", "safra", k]].dropna()
        if dd.empty:
            cols[i % 2].info(f"Sem dados de {rotulo(k)}.")
            continue
        fig = go.Figure()
        for u in sorted(dd["usina"].unique(), key=lambda x: x == foco):
            s = dd[dd["usina"] == u].set_index("safra")[k].reindex(SAFRAS)
            destaque = foco is None or u == foco
            fig.add_scatter(
                x=SAFRAS, y=s.values, mode="lines+markers", name=u, connectgaps=True,
                line=dict(color=cor_usina(u), width=3 if u == foco else 2),
                marker=dict(size=9 if u == foco else 7), opacity=1 if destaque else 0.7,
                hovertemplate=f"{u}: " + "%{y" + hover_fmt(tipo) + "}<extra></extra>",
                showlegend=foco is None,
            )
        if mostrar_med:
            med = dd.groupby("safra")[k].median().reindex(SAFRAS)
            fig.add_scatter(x=SAFRAS, y=med.values, mode="lines", name="Mediana do grupo",
                            line=dict(color="#191919", width=2, dash="dash"),
                            hovertemplate="Mediana: %{y" + hover_fmt(tipo) + "}<extra></extra>")
        if k in LIMITES:
            fig.add_hline(y=LIMITES[k], line_dash="dot", line_color=COR_PIOR, line_width=1,
                          annotation_text=("limite " if k == "nd_ebitda" else "mínimo ") + fmt(LIMITES[k], "x"),
                          annotation_position="top left", annotation_font=dict(size=10, color=COR_PIOR))
        layout(fig, 400)
        eixo_fmt(fig, tipo)
        fig.update_layout(title=dict(text=rotulo(k), font_size=14), hovermode="x unified")
        fig.update_xaxes(title=None, type="category")
        mostrar_grafico(fig, cols[i % 2])

# ======================================================================================
# 7. FICHA DA USINA
# ======================================================================================
with tabs[6]:
    c1, c2 = st.columns(2)
    u = c1.selectbox("Usina", ordem_sel, index=ordem_sel.index(foco) if foco in ordem_sel else 0, key=f"ficha_{foco}")
    pares = ["Mediana do grupo"] + [x for x in ordem_sel if x != u]
    par = c2.selectbox("Comparar com", pares, key="ficha_par")
    hist = unico[unico["usina"] == u].sort_values("data_base")
    perfil = cad[cad["usina"] == u]

    st.subheader(u)
    if not perfil.empty:
        p = perfil.iloc[0]
        st.caption(
            f"📍 {fmt(p.get('regiao'), 'txt')}  ·  🏭 {fmt(p.get('unidades'), 'int')} unidade(s)  ·  "
            f"Capacidade {fmt(p.get('capacidade'), 'num')} mil t  ·  Canavial {fmt(p.get('idade_canavial'), 'num1')} anos  ·  "
            f"Mecanizada {fmt(p.get('mecanizada'), 'pct')}"
        )

    if u not in atual.index:
        st.info(f"{u} não tem dados na safra {safra_atual}.")
    else:
        r1 = atual.loc[u]
        r0 = anterior.loc[u] if not anterior.empty and u in anterior.index else None
        st.caption(f"Data-base: {r1['data_base']:%d/%m/%Y}"
                   + (f" · comparação: {r0['data_base']:%d/%m/%Y} ({safra_comp})" if r0 is not None else ""))

        def kpi(col, k):
            lab, tipo, _, melhor = IND[k]
            v = r1.get(k)
            txt = None
            if r0 is not None:
                _, txt = fmt_delta(v, r0.get(k), tipo)
            col.metric(lab, fmt(v, tipo), txt,
                       delta_color="normal" if melhor == "alto" else "inverse" if melhor == "baixo" else "off",
                       help=f"Posição no grupo: {posicao_txt(atual[k], u, melhor)}")

        for linha in (["receita", "ebitda", "ebitda_pct", "ll"],
                      ["divida", "nd_ebitda", "liquidez", "pl_ativo"],
                      ["moagem", "atr", "tch", "receita_tc"]):
            cs = st.columns(4)
            for c, k in zip(cs, linha):
                kpi(c, k)

        st.divider()
        c1, c2 = st.columns([1, 1])
        # Posição relativa (0 = pior, 100 = melhor)
        with c1:
            st.markdown("##### Posição no grupo")
            inds_pos = [k for k in ["nd_ebitda", "liquidez", "pl_ativo", "ebitda_pct", "mc_pct", "ml_pct",
                                    "atr", "tch", "acucar_tc", "etanol_tc", "receita_tc", "moagem"]
                        if pd.notna(r1.get(k)) and atual[k].notna().sum() > 1]
            vals = [score_relativo(atual[k], IND[k][3]).get(u) * 100 for k in inds_pos]
            fig = go.Figure()
            fig.add_vline(x=50, line_color="#9c9c9c", line_dash="dot", line_width=1)
            for k, v in zip(inds_pos, vals):
                cor = COR_MELHOR if v >= 50 else COR_PIOR
                fig.add_scatter(x=[50, v], y=[rotulo(k)] * 2, mode="lines", line=dict(color=cor, width=3),
                                showlegend=False, hoverinfo="skip")
                fig.add_scatter(x=[v], y=[rotulo(k)], mode="markers+text", showlegend=False,
                                marker=dict(size=13, color=cor, line=dict(color="white", width=2)),
                                text=[f"  {posicao_txt(atual[k], u, IND[k][3])}  "],
                                textposition="middle right" if v >= 50 else "middle left",
                                textfont=dict(size=11, color="#191919"), cliponaxis=False,
                                hovertemplate=f"{rotulo(k)}: {fmt(r1[k], IND[k][1])}<br>"
                                              f"Mediana: {fmt(atual[k].median(), IND[k][1])}<extra></extra>")
            layout(fig, 70 + 34 * len(inds_pos), legenda=False)
            fig.update_xaxes(range=[-22, 122], tickvals=[0, 50, 100], ticktext=["pior", "meio", "melhor"],
                             showgrid=False)
            fig.update_yaxes(autorange="reversed", showgrid=False)
            fig.update_layout(margin=dict(t=10, l=10, r=10))
            mostrar_grafico(fig, st)
            st.caption("Posição relativa entre as usinas do grupo: à direita do centro = melhor que a mediana.")

        # Comparação com mediana ou par
        with c2:
            st.markdown(f"##### {u} × {par}")
            linhas, estilos = [], []
            for k in ["receita", "ebitda", "ebitda_pct", "mc_pct", "ml_pct", "divida", "nd_ebitda", "liquidez",
                      "pl_ativo", "ebitda_ll", "moagem", "atr", "tch", "mix_acucar", "acucar_tc", "etanol_tc",
                      "receita_tc"]:
                lab, tipo, _, melhor = IND[k]
                v = r1.get(k)
                ref = atual[k].median() if par == "Mediana do grupo" else (
                    atual.at[par, k] if par in atual.index else np.nan)
                dv, txt = fmt_delta(v, ref, tipo)
                linhas.append({"Indicador": lab, u: fmt(v, tipo), par: fmt(ref, tipo), "Diferença": txt or "–"})
                bom = None if dv is None or melhor is None or dv == 0 else ((dv > 0) == (melhor == "alto"))
                estilos.append({"Indicador": "", u: "", par: "",
                                "Diferença": "" if bom is None else
                                f"background-color: rgb{HEAT_MELHOR if bom else HEAT_PIOR}"})
            mostrar_tabela_estilizada(pd.DataFrame(linhas), pd.DataFrame(estilos))

    st.divider()
    st.markdown("##### Histórico completo")
    if hist.empty:
        st.info("Sem histórico.")
    else:
        tab_h = []
        for k, (lab, tipo, grupo, _) in IND.items():
            if grupo == "Perfil" or k == "capacidade":
                continue
            linha = {"Grupo": grupo, "Indicador": lab}
            for _, r in hist.iterrows():
                linha[f"{r['safra']} ({r['data_base']:%m/%Y})"] = fmt(r[k], tipo)
            if len(hist) >= 2:
                _, txt = fmt_delta(hist.iloc[-1][k], hist.iloc[-2][k], tipo)
                linha["Última variação"] = txt or "–"
            tab_h.append(linha)
        st.dataframe(pd.DataFrame(tab_h), hide_index=True, width="stretch", height=38 + 35 * len(tab_h))

# ======================================================================================
# 8. BASE DE DADOS
# ======================================================================================
with tabs[7]:
    st.subheader("Base de dados")
    inv = {v: k for k, v in COLUNAS_DADOS.items()}
    bruto = base[list(COLUNAS_DADOS.values()) + ["safra"]].rename(columns=inv).rename(columns={"safra": "Safra"})
    st.dataframe(
        bruto, hide_index=True, width="stretch",
        column_config={"Data Base": st.column_config.DateColumn(format="DD/MM/YYYY")},
    )
    st.download_button("⬇️ Baixar base (CSV)", bruto.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                       "base_usinas.csv", "text/csv")

    st.markdown("**Checagens de qualidade**")
    alertas_q = []
    mix_soma = base["mix_acucar"] + base["mix_etanol"]
    for r in base[(mix_soma - 1).abs() > 0.005].itertuples():
        alertas_q.append(f"{r.usina} {r.safra}: Mix Açúcar + Etanol = {fmt(r.mix_acucar + r.mix_etanol, 'pct')}")
    for r in base[base["mc"] > base["receita"]].itertuples():
        alertas_q.append(f"{r.usina} {r.safra}: Margem de Contribuição ({fmt(r.mc, 'mm')}) maior que a Receita ({fmt(r.receita, 'mm')})")
    for r in base[base["pl"] > base["ativo"]].itertuples():
        alertas_q.append(f"{r.usina} {r.safra}: Patrimônio Líquido maior que o Ativo Total")
    dup = base[base.duplicated(["usina", "safra"], keep=False)]
    for (us, sf), _ in dup.groupby(["usina", "safra"]):
        alertas_q.append(f"{us}: mais de uma linha na safra {sf} (o app usa a de data-base mais recente)")
    sem_cad = sorted(set(df["usina"]) - set(cad["usina"]))
    if sem_cad:
        alertas_q.append("Usinas sem cadastro: " + ", ".join(sem_cad))
    vazios = []
    for k in [c for c in COLUNAS_DADOS.values() if c not in ("usina", "data_base")]:
        n = base[k].isna().sum()
        if n:
            vazios.append(f"{rotulo(k)} ({n})")
    if alertas_q:
        for a in alertas_q:
            st.warning(a)
    else:
        st.success("Nenhuma inconsistência encontrada.")
    if vazios:
        st.caption("Campos em branco (nº de linhas): " + ", ".join(vazios))

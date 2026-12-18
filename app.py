"""
Monitor de Usinas de Açúcar e Etanol
Aplicativo Streamlit para comparar indicadores de usinas.

Fonte de dados: data/Base_Dados_Usinas.xlsx (abas "Dados" e "Cadastro").
Para atualizar o app, basta substituir esse arquivo no GitHub.
"""
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

st.set_page_config(page_title="Monitor de Usinas", page_icon="🌾", layout="wide")

ARQUIVO = Path(__file__).parent / "data" / "Base_Dados_Usinas.xlsx"

# Cor fixa por usina (a cor segue a usina, não a posição)
PALETA = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
CINZA = "#C9CED6"
AZUL, AZUL_CLARO = "#1F4E78", "#9DC8F7"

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

# Indicadores na mesma ordem e agrupamento da planilha original: chave -> (rótulo, formato, grupo)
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


def variacao(v, v0, tipo):
    """p.p. para percentuais, diferença para múltiplos, % para os demais."""
    if pd.isna(v) or pd.isna(v0):
        return "–"
    if tipo == "pct":
        return f"{'+' if v >= v0 else ''}{br((v - v0) * 100, 1)} p.p."
    if tipo == "x":
        return f"{'+' if v >= v0 else ''}{br(v - v0, 2)}x"
    if v0 == 0:
        return "–"
    d = (v - v0) / abs(v0)
    return f"{'+' if d >= 0 else ''}{br(d * 100, 1)}%"


def rotulo(k):
    return IND[k][0]


def safra_de(data):
    """Ano-safra abr–mar: data-base até junho pertence à safra que terminou."""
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

CORES = {u: PALETA[i % len(PALETA)] for i, u in enumerate(ORDEM)}
SAFRAS = sorted(df["safra"].dropna().unique())

# --------------------------------------------------------------------------------------
# Filtros (barra lateral)
# --------------------------------------------------------------------------------------
st.sidebar.title("🌾 Monitor de Usinas")
usinas = st.sidebar.multiselect("Usinas", ORDEM, default=ORDEM)
safra = st.sidebar.selectbox("Safra", SAFRAS, index=len(SAFRAS) - 1)
anteriores = [s for s in SAFRAS if s < safra][::-1]
safra_ant = st.sidebar.selectbox("Comparar com a safra", ["Nenhuma"] + anteriores,
                                 index=1 if anteriores else 0)
safra_ant = None if safra_ant == "Nenhuma" else safra_ant
foco = st.sidebar.selectbox("Destacar usina nos gráficos", ["Nenhuma"] + [u for u in ORDEM if u in usinas])
foco = None if foco == "Nenhuma" else foco
st.sidebar.caption("Safra = abril a março. Data-base até junho conta na safra encerrada.")

if not usinas:
    st.info("Selecione ao menos uma usina.")
    st.stop()

ordem = [u for u in ORDEM if u in usinas]
grupo = df[df["usina"].isin(usinas)]


def recorte(s):
    if s is None:
        return pd.DataFrame()
    return grupo[grupo["safra"] == s].set_index("usina").reindex(ordem).dropna(how="all")


atual, anterior = recorte(safra), recorte(safra_ant)


def cor(u):
    return CORES[u] if foco in (None, u) else CINZA


def estilo(fig, altura, legenda=False):
    fig.update_layout(
        template="plotly_white", height=altura, separators=",.", showlegend=legenda,
        font=dict(family="Arial, sans-serif", size=12, color="#191919"),
        margin=dict(l=10, r=10, t=60 if legenda else 40, b=10),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0, title=None),
        title=dict(x=0, xref="paper", font_size=14),
    )
    fig.update_xaxes(linecolor="#BFBFBF", gridcolor="#F0F0F0")
    fig.update_yaxes(linecolor="#BFBFBF", gridcolor="#F0F0F0")
    return fig


def formato_eixo(fig, tipo, eixo="x", **kw):
    f = fig.update_xaxes if eixo == "x" else fig.update_yaxes
    if tipo == "pct":
        f(tickformat=".0%", **kw)
    elif tipo == "x":
        f(ticksuffix="x", **kw)
    else:
        f(tickformat=",.0f" if tipo in ("mm", "num", "int") else ",.1f", **kw)


_n = iter(range(10_000))


def mostrar(fig, onde=st):
    onde.plotly_chart(fig, width="stretch", key=f"g{next(_n)}", config={"displaylogo": False})


# --------------------------------------------------------------------------------------
# Cabeçalho
# --------------------------------------------------------------------------------------
st.title("Monitor de Usinas de Açúcar e Etanol")
st.caption(f"Safra **{safra}**" + (f" · comparação com **{safra_ant}**" if safra_ant else "")
           + f" · {len(atual)} usina(s) · valores em R$ milhões, salvo indicação")

aba_quadro, aba_graficos, aba_usina = st.tabs(["📋 Quadro comparativo", "📊 Gráficos", "🔎 Usina"])

# ======================================================================================
# 1. QUADRO COMPARATIVO — mesma visão da planilha original
# ======================================================================================
with aba_quadro:
    c1, c2 = st.columns([3, 1])
    grupos = ["Financeiro", "Operacional", "Produção", "Perfil"]
    grupos_sel = c1.multiselect("Indicadores", grupos, default=grupos)
    mostrar_var = c2.toggle(f"Incluir variação vs {safra_ant}" if safra_ant else "Incluir variação",
                            value=False, disabled=safra_ant is None)

    linhas = []
    for k, (lab, tipo, g) in IND.items():
        if g not in grupos_sel:
            continue
        linha = {"Indicador": lab}
        for u in atual.index:
            v = atual.at[u, k]
            txt = fmt(v, tipo)
            if mostrar_var and g != "Perfil" and k != "capacidade" and u in anterior.index:
                var = variacao(v, anterior.at[u, k], tipo)
                if var != "–":
                    txt += f"  ({var})"
            linha[u] = txt
        linha["Mediana"] = fmt(atual[k].median(), tipo) if tipo != "txt" else "–"
        linhas.append(linha)
    quadro = pd.DataFrame(linhas)

    if quadro.empty:
        st.info("Selecione ao menos um grupo de indicadores.")
    else:
        if foco and foco in quadro.columns:
            exib = quadro.style.set_properties(subset=[foco], **{"background-color": "#EAF2FC", "font-weight": "bold"})
        else:
            exib = quadro
        st.dataframe(exib, hide_index=True, width="stretch", height=38 + 35 * len(quadro),
                     column_config={"Indicador": st.column_config.TextColumn(width="medium"),
                                    "Mediana": st.column_config.TextColumn(help="Mediana das usinas selecionadas")})
        st.download_button("⬇️ Baixar quadro (CSV)", quadro.to_csv(index=False, sep=";").encode("utf-8-sig"),
                           f"quadro_{safra.replace('/', '-')}.csv", "text/csv")

    with st.expander("Ver base de dados completa"):
        inv = {v: k for k, v in COLUNAS_DADOS.items()}
        bruto = grupo[list(COLUNAS_DADOS.values()) + ["safra"]].rename(columns=inv).rename(columns={"safra": "Safra"})
        st.dataframe(bruto.sort_values(["Usina", "Data Base"]), hide_index=True, width="stretch",
                     column_config={"Data Base": st.column_config.DateColumn(format="DD/MM/YYYY")})
        st.download_button("⬇️ Baixar base (CSV)",
                           bruto.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                           "base_usinas.csv", "text/csv")

# ======================================================================================
# 2. GRÁFICOS
# ======================================================================================
with aba_graficos:
    # --- 2a. Um indicador, todas as usinas --------------------------------------------
    st.subheader("Comparar um indicador")
    c1, c2 = st.columns([2, 1])
    k = c1.selectbox("Indicador", POR_SAFRA, format_func=rotulo, index=POR_SAFRA.index("nd_ebitda"))
    visao = c2.segmented_control("Ver", ["Por usina", "Evolução"], default="Por usina")
    tipo = IND[k][1]

    if visao == "Evolução":
        fig = go.Figure()
        for u in sorted(ordem, key=lambda x: x == foco):
            s = grupo[grupo["usina"] == u].set_index("safra")[k].reindex(SAFRAS)
            if s.notna().any():
                fig.add_scatter(x=SAFRAS, y=s.values, mode="lines+markers+text", name=u, connectgaps=True,
                                line=dict(color=cor(u), width=3 if u == foco else 2), marker=dict(size=8),
                                text=[u if i == len(SAFRAS) - 1 else "" for i in range(len(SAFRAS))],
                                textposition="middle right", textfont=dict(size=11, color="#191919"),
                                hovertemplate=f"{u}<br>Safra %{{x}}: %{{customdata}}<extra></extra>",
                                customdata=[fmt(v, tipo) for v in s.values], cliponaxis=False)
        estilo(fig, 460)
        formato_eixo(fig, tipo, "y")
        fig.update_xaxes(type="category", title=None)
        fig.update_layout(title=rotulo(k), margin=dict(r=110))
        mostrar(fig)
    else:
        d = pd.DataFrame({"atual": atual[k],
                          "ant": anterior[k].reindex(atual.index) if not anterior.empty else None}).dropna(subset=["atual"])
        if d.empty:
            st.info("Sem dados para esse indicador nesta safra.")
        else:
            d = d.sort_values("atual")
            fig = go.Figure()
            # a safra atual fica em cima em cada par de barras
            fig.add_bar(y=d.index, x=d["atual"], orientation="h", name=f"Safra {safra}", marker_color=AZUL,
                        text=[fmt(v, tipo) for v in d["atual"]], textposition="outside", cliponaxis=False,
                        hovertemplate="%{y}: %{text}<extra></extra>")
            if safra_ant:
                fig.add_bar(y=d.index, x=d["ant"], orientation="h", name=f"Safra {safra_ant}",
                            marker_color=AZUL_CLARO, text=[fmt(v, tipo) for v in d["ant"]],
                            textposition="outside", textfont=dict(color="#7f7f7f", size=10), cliponaxis=False,
                            hovertemplate="%{y}: %{text}<extra></extra>")
            fig.update_layout(legend_traceorder="reversed")
            med = d["atual"].median()
            fig.add_vline(x=med, line_dash="dash", line_color="#7f7f7f", line_width=1,
                          annotation_text=f"mediana {fmt(med, tipo)}", annotation_position="top",
                          annotation_font=dict(size=11, color="#555555"))
            fig.update_traces(marker_line_color="white", marker_line_width=1.5)
            fig.update_layout(barmode="group", bargap=0.25, bargroupgap=0.05, title=rotulo(k))
            estilo(fig, 120 + 48 * len(d), legenda=bool(safra_ant))
            formato_eixo(fig, tipo, "x")
            fig.update_layout(margin=dict(r=60, t=80))
            fig.update_yaxes(ticktext=[f"<b>{u}</b>" if u == foco else u for u in d.index], tickvals=list(d.index))
            mostrar(fig)

    st.divider()

    # --- 2b. Distribuição: onde cada usina está em vários indicadores --------------------
    st.subheader("Distribuição das usinas")
    st.caption("Cada ponto é uma usina. A faixa cinza vai do 1º ao 3º quartil (as 50% centrais) e a linha "
               "vertical é a mediana do grupo.")
    inds = st.multiselect("Indicadores", POR_SAFRA, format_func=rotulo,
                          default=["nd_ebitda", "liquidez", "ebitda_pct", "pl_ativo", "atr", "tch"])
    inds = [i for i in inds if atual[i].notna().any()] if not atual.empty else []
    if inds:
        fig = make_subplots(rows=len(inds), cols=1, vertical_spacing=0.5 / len(inds),
                            subplot_titles=[f"<b>{rotulo(i)}</b>" for i in inds])
        for n, i in enumerate(inds, start=1):
            t = IND[i][1]
            s = atual[i].dropna().sort_values()
            q1, med, q3 = s.quantile(.25), s.median(), s.quantile(.75)
            pad = (s.max() - s.min()) * 0.08 or abs(s.max()) * 0.1 or 1
            fig.add_vrect(x0=q1, x1=q3, fillcolor="#EEF1F5", line_width=0, layer="below", row=n, col=1)
            fig.add_vline(x=med, line_color="#8c8c8c", line_width=1.5, layer="below", row=n, col=1)
            fig.add_scatter(
                x=s.values, y=[0] * len(s), mode="markers+text", row=n, col=1, showlegend=False,
                text=[f"<b>{u}</b>" if u == foco else u for u in s.index],
                textposition=["top center" if j % 2 == 0 else "bottom center" for j in range(len(s))],
                textfont=dict(size=11, color="#191919"), cliponaxis=False,
                marker=dict(size=[19 if u == foco else 13 for u in s.index], color=[cor(u) for u in s.index],
                            line=dict(color="white", width=2)),
                customdata=[[u, fmt(v, t)] for u, v in s.items()],
                hovertemplate=f"<b>%{{customdata[0]}}</b><br>%{{customdata[1]}}<br>Mediana: {fmt(med, t)}<extra></extra>",
            )
            formato_eixo(fig, t, "x", row=n, col=1, range=[s.min() - pad, s.max() + pad])
            fig.update_yaxes(visible=False, range=[-1.3, 1.3], row=n, col=1)
        for a in fig.layout.annotations[:len(inds)]:
            a.update(x=0, xanchor="left", font_size=13)
        estilo(fig, 110 * len(inds) + 30)
        fig.update_layout(margin=dict(t=30))
        mostrar(fig)

    st.divider()

    # --- 2c. Dispersão: dois indicadores ao mesmo tempo ----------------------------------
    st.subheader("Cruzar dois indicadores")
    c1, c2, c3 = st.columns(3)
    kx = c1.selectbox("Eixo horizontal", POR_SAFRA, format_func=rotulo, index=POR_SAFRA.index("nd_ebitda"))
    ky = c2.selectbox("Eixo vertical", POR_SAFRA, format_func=rotulo, index=POR_SAFRA.index("liquidez"))
    ks = c3.selectbox("Tamanho da bolha", ["Igual para todas"] + POR_SAFRA,
                      format_func=lambda x: x if x == "Igual para todas" else rotulo(x),
                      index=1 + POR_SAFRA.index("receita"))
    ks = None if ks == "Igual para todas" else ks
    d = atual[[c for c in dict.fromkeys([kx, ky] + ([ks] if ks else []))]].dropna(subset=[kx, ky])
    if d.empty:
        st.info("Sem dados para esses indicadores nesta safra.")
    else:
        tx, ty = IND[kx][1], IND[ky][1]
        fig = go.Figure()
        mx, my = d[kx].median(), d[ky].median()
        fig.add_vline(x=mx, line_dash="dot", line_color="#9c9c9c", line_width=1)
        fig.add_hline(y=my, line_dash="dot", line_color="#9c9c9c", line_width=1)
        smax = d[ks].abs().max() if ks else None
        for u in sorted(d.index, key=lambda x: x == foco):
            r = d.loc[u]
            tam = (14 + 36 * (abs(r[ks]) / smax) ** 0.5) if ks and smax and pd.notna(r[ks]) else 16
            extra = f"<br>{rotulo(ks)}: {fmt(r[ks], IND[ks][1])}" if ks else ""
            fig.add_scatter(x=[r[kx]], y=[r[ky]], mode="markers+text", showlegend=False,
                            text=[f"<b>{u}</b>" if u == foco else u], textposition="top center",
                            textfont=dict(size=11, color="#191919"), cliponaxis=False,
                            marker=dict(size=tam, color=cor(u), opacity=0.9, line=dict(color="white", width=2)),
                            hovertemplate=f"<b>{u}</b><br>{rotulo(kx)}: {fmt(r[kx], tx)}"
                                          f"<br>{rotulo(ky)}: {fmt(r[ky], ty)}{extra}<extra></extra>")
        estilo(fig, 520)
        formato_eixo(fig, tx, "x", title=rotulo(kx), zeroline=False)
        formato_eixo(fig, ty, "y", title=rotulo(ky), zeroline=False)
        for eixo, col in (("x", kx), ("y", ky)):
            lo, hi = d[col].min(), d[col].max()
            pad = (hi - lo) * 0.15 or 1
            (fig.update_xaxes if eixo == "x" else fig.update_yaxes)(range=[lo - pad, hi + pad])
        mostrar(fig)
        st.caption(f"Linhas pontilhadas = medianas do grupo ({fmt(mx, tx)} e {fmt(my, ty)})."
                   + (f" Tamanho da bolha = {rotulo(ks)}." if ks else ""))

# ======================================================================================
# 3. USINA — ficha individual
# ======================================================================================
with aba_usina:
    u = st.selectbox("Usina", ordem, index=ordem.index(foco) if foco in ordem else 0, key=f"usina_{foco}")
    perfil = cad[cad["usina"] == u]
    if not perfil.empty:
        p = perfil.iloc[0]
        st.caption(f"📍 {fmt(p.get('regiao'), 'txt')} · {fmt(p.get('unidades'), 'int')} unidade(s) · "
                   f"Capacidade {fmt(p.get('capacidade'), 'num')} mil t · Canavial {fmt(p.get('idade_canavial'), 'num1')} anos · "
                   f"Mecanizada {fmt(p.get('mecanizada'), 'pct')}")

    if u in atual.index:
        r1 = atual.loc[u]
        r0 = anterior.loc[u] if u in anterior.index else None
        for linha in (["receita", "ebitda", "ebitda_pct", "ll"],
                      ["divida", "nd_ebitda", "liquidez", "pl_ativo"],
                      ["moagem", "atr", "tch", "mix_acucar"]):
            for col, k in zip(st.columns(4), linha):
                t = IND[k][1]
                delta = variacao(r1[k], r0[k], t) if r0 is not None else None
                col.metric(rotulo(k), fmt(r1[k], t), None if delta in (None, "–") else f"{delta} vs {safra_ant}",
                           delta_color="off")
    else:
        st.info(f"{u} não tem dados na safra {safra}.")

    st.markdown("##### Histórico")
    hist = grupo[grupo["usina"] == u].sort_values("data_base")
    if not hist.empty:
        linhas = []
        for k in POR_SAFRA:
            lab, t, _ = IND[k]
            linha = {"Indicador": lab}
            for _, r in hist.iterrows():
                linha[f"{r['safra']} ({r['data_base']:%m/%Y})"] = fmt(r[k], t)
            linha[f"Mediana do grupo {safra}"] = fmt(atual[k].median(), t)
            linhas.append(linha)
        st.dataframe(pd.DataFrame(linhas), hide_index=True, width="stretch", height=38 + 35 * len(linhas))

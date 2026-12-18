"""
Monitor de Usinas de Açúcar e Etanol
Aplicativo Streamlit para monitorar e comparar indicadores de crédito e operação.

Fonte de dados: data/Base_Dados_Usinas.xlsx (abas "Dados" e "Cadastro").
Para atualizar o app, basta substituir esse arquivo no GitHub.
"""
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# --------------------------------------------------------------------------------------
# Configuração
# --------------------------------------------------------------------------------------
st.set_page_config(page_title="Monitor de Usinas", page_icon="🌾", layout="wide")

ARQUIVO_PADRAO = Path(__file__).parent / "data" / "Base_Dados_Usinas.xlsx"

# Paleta categórica fixa (ordem validada para daltonismo). A cor segue a usina, não o ranking.
PALETA = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
COR_OUTRAS = "#9c9c9c"
AZUL, AZUL_CLARO = "#1F4E78", "#84b9f3"

# Mapeamento: nome da coluna na planilha -> nome curto usado no código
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
# formato: "mm" = R$ MM | "pct" = % | "x" = múltiplo | "num" = número | "num2" = 2 casas
# melhor_quando: "alto", "baixo" ou None (neutro)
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


def fmt(valor, tipo):
    """Formata número no padrão brasileiro."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return "–"
    if tipo == "txt":
        return str(valor)

    def br(v, casas):
        s = f"{v:,.{casas}f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".")

    if tipo == "pct":
        return br(valor * 100, 1) + "%"
    if tipo == "x":
        return br(valor, 2) + "x"
    if tipo == "mm":
        return br(valor, 1)
    if tipo == "num2":
        return br(valor, 2)
    if tipo == "num1":
        return br(valor, 1)
    if tipo == "int":
        return br(valor, 0)
    return br(valor, 0)


def rotulo(k):
    return IND[k][0]


def safra_de(data):
    """Safra (ano-safra abr–mar). Data-base até junho pertence à safra que terminou."""
    if pd.isna(data):
        return None
    ano_fim = data.year if data.month <= 6 else data.year + 1
    return f"{(ano_fim - 1) % 100:02d}/{ano_fim % 100:02d}"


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

usinas_sel = st.sidebar.multiselect("Usinas", ORDEM, default=ORDEM)
safra_atual = st.sidebar.selectbox("Safra de referência", SAFRAS, index=len(SAFRAS) - 1)
anteriores = [s for s in SAFRAS if s < safra_atual]
safra_comp = st.sidebar.selectbox(
    "Comparar com", anteriores[::-1] if anteriores else ["—"], index=0,
    help="Safra usada para calcular variações.",
)
if safra_comp == "—":
    safra_comp = None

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


def eixo_fmt(fig, tipo, eixo="y"):
    upd = fig.update_yaxes if eixo == "y" else fig.update_xaxes
    if tipo == "pct":
        upd(tickformat=".0%")
    elif tipo == "x":
        upd(ticksuffix="x")
    return fig


def hover_fmt(tipo):
    return {"pct": ":.1%", "x": ":.2f", "mm": ":,.1f", "num2": ":,.2f", "num1": ":,.1f"}.get(tipo, ":,.0f")


# --------------------------------------------------------------------------------------
# Cabeçalho
# --------------------------------------------------------------------------------------
st.title("Monitor de Usinas de Açúcar e Etanol")
st.caption(
    f"Safra de referência **{safra_atual}**"
    + (f" · comparação com **{safra_comp}**" if safra_comp else "")
    + f" · {len(atual)} usina(s) com dados na safra · valores em R$ milhões, salvo indicação"
)

tabs = st.tabs(
    ["📋 Comparativo", "🏦 Crédito", "🌱 Operacional", "📈 Evolução", "🔎 Ficha da Usina", "🗂️ Base de Dados"]
)

# ======================================================================================
# 1. Comparativo (equivalente à planilha original)
# ======================================================================================
with tabs[0]:
    st.subheader(f"Quadro comparativo · Safra {safra_atual}")

    grupos = list(dict.fromkeys(v[2] for v in IND.values()))
    grupos_sel = st.multiselect("Grupos de indicadores", grupos, default=grupos, key="grp")
    mostrar_var = st.toggle(
        f"Mostrar variação vs {safra_comp}" if safra_comp else "Mostrar variação",
        value=False, disabled=safra_comp is None,
    )

    linhas = []
    for k, (lab, tipo, grupo, _) in IND.items():
        if grupo not in grupos_sel:
            continue
        linha = {"Grupo": grupo, "Indicador": lab}
        for u in atual.index:
            v = atual.at[u, k] if k in atual.columns else None
            txt = fmt(v, tipo)
            if mostrar_var and not anterior.empty and u in anterior.index and tipo not in ("txt",):
                v0 = anterior.at[u, k]
                if pd.notna(v) and pd.notna(v0):
                    if tipo in ("pct", "x"):
                        d = v - v0
                        txt += f"  ({'+' if d >= 0 else ''}{fmt(d, tipo).replace('%', ' p.p.') if tipo == 'pct' else fmt(d, tipo)})"
                    elif v0 != 0:
                        d = (v / v0 - 1)
                        txt += f"  ({'+' if d >= 0 else ''}{fmt(d, 'pct')})"
            linha[u] = txt
        linhas.append(linha)
    quadro = pd.DataFrame(linhas)
    if quadro.empty:
        st.info("Selecione ao menos um grupo.")
    else:
        st.dataframe(quadro, hide_index=True, width="stretch",
                     height=min(38 + 35 * len(quadro), 1100),
                     column_config={"Grupo": st.column_config.TextColumn(width="medium"),
                                    "Indicador": st.column_config.TextColumn(width="medium")})
        st.download_button("⬇️ Baixar quadro (CSV)", quadro.to_csv(index=False, sep=";").encode("utf-8-sig"),
                           f"quadro_comparativo_{safra_atual.replace('/', '-')}.csv", "text/csv")

    st.divider()
    st.subheader("Comparar um indicador entre usinas")
    c1, c2 = st.columns([2, 1])
    ind_bar = c1.selectbox("Indicador", NUMERICOS, format_func=rotulo,
                           index=NUMERICOS.index("ebitda_pct"), key="ind_bar")
    ordenar = c2.toggle("Ordenar do maior para o menor", value=True)
    tipo = IND[ind_bar][1]

    safras_plot = [s for s in [safra_comp, safra_atual] if s]
    dd = base[base["safra"].isin(safras_plot)][["usina", "safra", ind_bar]].dropna()
    if dd.empty:
        st.info("Sem dados para esse indicador.")
    else:
        ordem_x = ordem_sel
        if ordenar:
            ref = dd[dd["safra"] == safra_atual].sort_values(ind_bar, ascending=False)["usina"].tolist()
            ordem_x = ref + [u for u in ordem_sel if u not in ref]
        fig = go.Figure()
        cores_safra = {safra_atual: AZUL, safra_comp: AZUL_CLARO}
        for s in safras_plot:
            sub = dd[dd["safra"] == s].set_index("usina").reindex(ordem_x)
            fig.add_bar(
                x=sub.index, y=sub[ind_bar], name=f"Safra {s}", marker_color=cores_safra[s],
                text=[fmt(v, tipo) for v in sub[ind_bar]], textposition="outside",
                hovertemplate="%{x}<br>" + f"Safra {s}: " + "%{text}<extra></extra>",
            )
        fig.update_layout(barmode="group", bargap=0.25, bargroupgap=0.08)
        fig.update_traces(marker_line_color="white", marker_line_width=2, cliponaxis=False)
        layout(fig, 440)
        eixo_fmt(fig, tipo)
        fig.update_layout(title=dict(text=rotulo(ind_bar), font_size=14))
        st.plotly_chart(fig, width="stretch")

# ======================================================================================
# 2. Crédito
# ======================================================================================
with tabs[1]:
    st.subheader(f"Alavancagem × Liquidez · Safra {safra_atual}")
    st.caption(
        f"Quadrante verde: Net Debt/EBITDA ≤ {fmt(lim_alav, 'x')} e Liquidez ≥ {fmt(lim_liq, 'x')}. "
        "Tamanho da bolha = Receita Líquida. Ajuste os limites na barra lateral."
    )
    sc = atual.reset_index()[["usina", "nd_ebitda", "liquidez", "receita", "ebitda_pct", "divida"]].dropna(
        subset=["nd_ebitda", "liquidez"])
    if sc.empty:
        st.info("Sem dados de alavancagem e liquidez nesta safra.")
    else:
        xmax = max(sc["nd_ebitda"].max(), lim_alav) * 1.15
        ymax = max(sc["liquidez"].max(), lim_liq) * 1.15
        fig = go.Figure()
        fig.add_shape(type="rect", x0=0, x1=lim_alav, y0=lim_liq, y1=ymax,
                      fillcolor="rgba(0,138,23,0.07)", line_width=0, layer="below")
        fig.add_shape(type="rect", x0=lim_alav, x1=xmax, y0=0, y1=lim_liq,
                      fillcolor="rgba(236,70,71,0.07)", line_width=0, layer="below")
        fig.add_vline(x=lim_alav, line_dash="dash", line_color="#9c9c9c", line_width=1)
        fig.add_hline(y=lim_liq, line_dash="dash", line_color="#9c9c9c", line_width=1)
        rmax = sc["receita"].max() or 1
        for _, r in sc.iterrows():
            fig.add_scatter(
                x=[r["nd_ebitda"]], y=[r["liquidez"]], mode="markers+text", name=r["usina"],
                text=[r["usina"]], textposition="top center", textfont=dict(color="#191919"),
                marker=dict(size=18 + 42 * (r["receita"] / rmax) ** 0.5, color=CORES[r["usina"]],
                            opacity=0.85, line=dict(color="white", width=2)),
                hovertemplate=(f"<b>{r['usina']}</b><br>Net Debt/EBITDA: {fmt(r['nd_ebitda'], 'x')}"
                               f"<br>Liquidez: {fmt(r['liquidez'], 'x')}<br>Receita: R$ {fmt(r['receita'], 'mm')} MM"
                               f"<br>Margem EBITDA: {fmt(r['ebitda_pct'], 'pct')}<extra></extra>"),
            )
        layout(fig, 500, legenda=False)
        fig.update_xaxes(title="Net Debt / EBITDA (x)", range=[0, xmax], ticksuffix="x")
        fig.update_yaxes(title="Índice de Liquidez (x)", range=[0, ymax], ticksuffix="x")
        st.plotly_chart(fig, width="stretch")

        fora = sc[(sc["nd_ebitda"] > lim_alav) | (sc["liquidez"] < lim_liq)]
        if not fora.empty:
            st.warning("⚠️ Fora dos limites: " + ", ".join(
                f"**{r.usina}** (ND/EBITDA {fmt(r.nd_ebitda, 'x')}, Liquidez {fmt(r.liquidez, 'x')})"
                for r in fora.itertuples()))
        else:
            st.success("Todas as usinas selecionadas estão dentro dos limites.")

    st.divider()
    c1, c2 = st.columns(2)

    def ranking(col, k, titulo):
        tipo = IND[k][1]
        d = atual[[k]].dropna().sort_values(k, ascending=IND[k][3] != "baixo")
        if d.empty:
            col.info(f"Sem dados de {titulo}.")
            return
        fig = go.Figure(go.Bar(
            x=d[k], y=d.index, orientation="h",
            marker_color=[CORES[u] for u in d.index], marker_line_color="white", marker_line_width=2,
            text=[fmt(v, tipo) for v in d[k]], textposition="outside", cliponaxis=False,
            hovertemplate="%{y}: %{text}<extra></extra>",
        ))
        layout(fig, 60 + 42 * len(d), legenda=False)
        eixo_fmt(fig, tipo, "x")
        fig.update_layout(title=dict(text=titulo, font_size=14), margin=dict(r=60))
        col.plotly_chart(fig, width="stretch")

    ranking(c1, "nd_ebitda", "Net Debt / EBITDA (menor é melhor)")
    ranking(c2, "liquidez", "Índice de Liquidez")
    ranking(c1, "ebitda_pct", "Margem EBITDA")
    ranking(c2, "pl_ativo", "PL / Ativo")
    ranking(c1, "ml_pct", "Margem Líquida")
    ranking(c2, "ebitda_ll", "EBITDA / Lucro Líquido")

    st.divider()
    st.subheader("Endividamento × EBITDA")
    dd = atual.reset_index()[["usina", "divida", "ebitda"]].dropna()
    if not dd.empty:
        fig = go.Figure()
        fig.add_bar(x=dd["usina"], y=dd["divida"], name="Endividamento", marker_color=AZUL,
                    hovertemplate="%{x}<br>Endividamento: R$ %{y:,.1f} MM<extra></extra>")
        fig.add_bar(x=dd["usina"], y=dd["ebitda"], name="EBITDA", marker_color="#f47230",
                    hovertemplate="%{x}<br>EBITDA: R$ %{y:,.1f} MM<extra></extra>")
        fig.update_traces(marker_line_color="white", marker_line_width=2)
        fig.update_layout(barmode="group", bargap=0.25)
        layout(fig, 400)
        fig.update_yaxes(title="R$ MM")
        st.plotly_chart(fig, width="stretch")

# ======================================================================================
# 3. Operacional
# ======================================================================================
with tabs[2]:
    st.subheader(f"Indicadores agrícolas e industriais · Safra {safra_atual}")
    c1, c2 = st.columns(2)

    sc = atual.reset_index()[["usina", "atr", "tch", "moagem"]].dropna(subset=["atr", "tch"])
    with c1:
        if sc.empty:
            st.info("Sem dados de ATR e TCH.")
        else:
            fig = go.Figure()
            for _, r in sc.iterrows():
                fig.add_scatter(
                    x=[r["tch"]], y=[r["atr"]], mode="markers+text", text=[r["usina"]],
                    textposition="top center", name=r["usina"],
                    marker=dict(size=16, color=CORES[r["usina"]], line=dict(color="white", width=2)),
                    hovertemplate=f"<b>{r['usina']}</b><br>TCH: {fmt(r['tch'], 'num2')} t/ha"
                                  f"<br>ATR: {fmt(r['atr'], 'num2')} kg/t<extra></extra>",
                )
            fig.add_vline(x=sc["tch"].mean(), line_dash="dot", line_color="#9c9c9c", line_width=1)
            fig.add_hline(y=sc["atr"].mean(), line_dash="dot", line_color="#9c9c9c", line_width=1)
            layout(fig, 430, legenda=False)
            fig.update_layout(title=dict(text="ATR × TCH (linhas = média do grupo)", font_size=14))
            fig.update_xaxes(title="TCH (t/ha)")
            fig.update_yaxes(title="ATR (kg/t)")
            st.plotly_chart(fig, width="stretch")
            sem_tch = sorted(set(atual.index) - set(sc["usina"]))
            if sem_tch:
                st.caption("Sem TCH informado: " + ", ".join(sem_tch))

    with c2:
        mx = atual.reset_index()[["usina", "mix_acucar", "mix_etanol"]].dropna(how="all", subset=["mix_acucar", "mix_etanol"])
        if mx.empty:
            st.info("Sem dados de mix.")
        else:
            mx = mx.sort_values("mix_acucar")
            fig = go.Figure()
            fig.add_bar(y=mx["usina"], x=mx["mix_acucar"], name="Açúcar", orientation="h", marker_color=AZUL,
                        text=[fmt(v, "pct") for v in mx["mix_acucar"]], textposition="inside",
                        insidetextanchor="middle", textfont_color="white",
                        hovertemplate="%{y}<br>Açúcar: %{x:.1%}<extra></extra>")
            fig.add_bar(y=mx["usina"], x=mx["mix_etanol"], name="Etanol", orientation="h", marker_color="#00b894",
                        text=[fmt(v, "pct") for v in mx["mix_etanol"]], textposition="inside",
                        insidetextanchor="middle", textfont_color="#191919",
                        hovertemplate="%{y}<br>Etanol: %{x:.1%}<extra></extra>")
            fig.update_traces(marker_line_color="white", marker_line_width=2)
            fig.update_layout(barmode="stack", title=dict(text="Mix de produção", font_size=14), legend_traceorder="normal")
            layout(fig, 430)
            fig.update_xaxes(tickformat=".0%", range=[0, 1])
            st.plotly_chart(fig, width="stretch")

    st.divider()
    st.subheader("Moagem: capacidade × realizado")
    mg = atual.reset_index()[["usina", "capacidade", "moagem"]]
    if safra_comp and not anterior.empty:
        mg = mg.merge(anterior.reset_index()[["usina", "moagem"]].rename(columns={"moagem": "moagem_ant"}),
                      on="usina", how="left")
    fig = go.Figure()
    fig.add_bar(x=mg["usina"], y=mg["capacidade"], name="Capacidade", marker_color="#D9D9D9",
                hovertemplate="%{x}<br>Capacidade: %{y:,.0f} mil t<extra></extra>")
    if "moagem_ant" in mg:
        fig.add_bar(x=mg["usina"], y=mg["moagem_ant"], name=f"Moagem {safra_comp}", marker_color=AZUL_CLARO,
                    hovertemplate="%{x}<br>" + f"Moagem {safra_comp}: " + "%{y:,.0f} mil t<extra></extra>")
    fig.add_bar(x=mg["usina"], y=mg["moagem"], name=f"Moagem {safra_atual}", marker_color=AZUL,
                hovertemplate="%{x}<br>" + f"Moagem {safra_atual}: " + "%{y:,.0f} mil t<extra></extra>")
    fig.update_traces(marker_line_color="white", marker_line_width=2)
    fig.update_layout(barmode="group", bargap=0.2)
    layout(fig, 400)
    fig.update_yaxes(title="mil t")
    st.plotly_chart(fig, width="stretch")

    st.divider()
    st.subheader("Produção e produtividade por tonelada de cana")
    opcoes = ["acucar", "etanol", "energia", "acucar_tc", "etanol_tc", "receita_tc", "cana_propria", "atr", "tch"]
    c1, c2 = st.columns([2, 1])
    ind_op = c1.selectbox("Indicador", opcoes, format_func=rotulo, index=5, key="ind_op")
    tipo = IND[ind_op][1]
    dd = atual[[ind_op]].dropna().sort_values(ind_op, ascending=False)
    if dd.empty:
        st.info("Sem dados para esse indicador.")
    else:
        fig = go.Figure(go.Bar(
            x=dd.index, y=dd[ind_op], marker_color=[CORES[u] for u in dd.index],
            marker_line_color="white", marker_line_width=2,
            text=[fmt(v, tipo) for v in dd[ind_op]], textposition="outside", cliponaxis=False,
            hovertemplate="%{x}: %{text}<extra></extra>",
        ))
        layout(fig, 400, legenda=False)
        eixo_fmt(fig, tipo)
        fig.update_layout(title=dict(text=rotulo(ind_op), font_size=14))
        st.plotly_chart(fig, width="stretch")

# ======================================================================================
# 4. Evolução
# ======================================================================================
with tabs[3]:
    st.subheader("Evolução histórica por safra")
    if len(SAFRAS) < 2:
        st.info("A evolução aparece quando houver pelo menos duas safras na base.")
    inds_ev = st.multiselect(
        "Indicadores (um gráfico por indicador)", NUMERICOS, format_func=rotulo,
        default=["nd_ebitda", "ebitda_pct", "liquidez", "atr"], key="ind_ev", max_selections=6,
    )
    cols = st.columns(2)
    for i, k in enumerate(inds_ev):
        tipo = IND[k][1]
        dd = base[["usina", "safra", k]].dropna()
        if dd.empty:
            cols[i % 2].info(f"Sem dados de {rotulo(k)}.")
            continue
        fig = px.line(dd, x="safra", y=k, color="usina", markers=True,
                      color_discrete_map=CORES, category_orders={"usina": ordem_sel, "safra": SAFRAS},
                      custom_data=["usina"])
        fig.update_traces(line_width=2, marker_size=8,
                          hovertemplate="%{customdata[0]}<br>Safra %{x}: %{y" + hover_fmt(tipo) + "}<extra></extra>")
        if k == "nd_ebitda":
            fig.add_hline(y=lim_alav, line_dash="dash", line_color="#ec4647", line_width=1,
                          annotation_text=f"limite {fmt(lim_alav, 'x')}", annotation_position="top left")
        if k == "liquidez":
            fig.add_hline(y=lim_liq, line_dash="dash", line_color="#ec4647", line_width=1,
                          annotation_text=f"mínimo {fmt(lim_liq, 'x')}", annotation_position="bottom left")
        layout(fig, 380)
        eixo_fmt(fig, tipo)
        fig.update_layout(title=dict(text=rotulo(k), font_size=14), hovermode="x unified")
        fig.update_xaxes(title=None, type="category")
        fig.update_yaxes(title=None)
        cols[i % 2].plotly_chart(fig, width="stretch")

# ======================================================================================
# 5. Ficha da usina
# ======================================================================================
with tabs[4]:
    u = st.selectbox("Usina", ordem_sel, key="ficha")
    hist = base[base["usina"] == u].sort_values("data_base")
    perfil = cad[cad["usina"] == u]

    st.subheader(u)
    if not perfil.empty:
        p = perfil.iloc[0]
        st.caption(
            f"📍 {fmt(p.get('regiao'), 'txt')}  ·  🏭 {fmt(p.get('unidades'), 'int')} unidade(s)  ·  "
            f"Capacidade {fmt(p.get('capacidade'), 'num')} mil t  ·  Canavial {fmt(p.get('idade_canavial'), 'num1')} anos  ·  "
            f"Mecanizada {fmt(p.get('mecanizada'), 'pct')}"
        )

    ult = hist[hist["safra"] == safra_atual]
    ant = hist[hist["safra"] == safra_comp] if safra_comp else pd.DataFrame()
    if ult.empty:
        st.info(f"{u} não tem dados na safra {safra_atual}.")
    else:
        r1 = ult.iloc[-1]
        r0 = ant.iloc[-1] if not ant.empty else None
        st.caption(f"Data-base: {r1['data_base']:%d/%m/%Y}"
                   + (f" · comparação: {r0['data_base']:%d/%m/%Y}" if r0 is not None else ""))

        def kpi(col, k):
            lab, tipo, _, melhor = IND[k]
            v = r1.get(k)
            delta, cor = None, "off"
            if r0 is not None and pd.notna(v) and pd.notna(r0.get(k)):
                v0 = r0.get(k)
                if tipo == "pct":
                    delta = f"{(v - v0) * 100:+.1f} p.p.".replace(".", ",")
                elif tipo == "x":
                    delta = f"{v - v0:+.2f}x".replace(".", ",")
                elif v0:
                    delta = f"{(v / v0 - 1) * 100:+.1f}%".replace(".", ",")
                cor = "normal" if melhor == "alto" else "inverse" if melhor == "baixo" else "off"
            col.metric(lab, fmt(v, tipo), delta, delta_color=cor)

        for linha in (["receita", "ebitda", "ebitda_pct", "ll"],
                      ["divida", "nd_ebitda", "liquidez", "pl_ativo"],
                      ["moagem", "atr", "tch", "receita_tc"]):
            cs = st.columns(4)
            for c, k in zip(cs, linha):
                kpi(c, k)

    st.divider()
    st.markdown("**Histórico completo**")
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
            tab_h.append(linha)
        st.dataframe(pd.DataFrame(tab_h), hide_index=True, width="stretch", height=38 + 35 * len(tab_h))

# ======================================================================================
# 6. Base de dados
# ======================================================================================
with tabs[5]:
    st.subheader("Base de dados")
    inv = {v: k for k, v in COLUNAS_DADOS.items()}
    bruto = base[list(COLUNAS_DADOS.values()) + ["safra"]].rename(columns=inv).rename(columns={"safra": "Safra"})
    st.dataframe(
        bruto, hide_index=True, width="stretch",
        column_config={"Data Base": st.column_config.DateColumn(format="DD/MM/YYYY")},
    )
    st.download_button("⬇️ Baixar base (CSV)", bruto.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                       "base_usinas.csv", "text/csv")

    # Checagens de qualidade dos dados
    st.markdown("**Checagens de qualidade**")
    alertas = []
    mix_soma = base["mix_acucar"] + base["mix_etanol"]
    for r in base[(mix_soma - 1).abs() > 0.005].itertuples():
        alertas.append(f"{r.usina} {r.safra}: Mix Açúcar + Etanol = {fmt(r.mix_acucar + r.mix_etanol, 'pct')}")
    for r in base[base["mc"] > base["receita"]].itertuples():
        alertas.append(f"{r.usina} {r.safra}: Margem de Contribuição ({fmt(r.mc, 'mm')}) maior que a Receita ({fmt(r.receita, 'mm')})")
    for r in base[base["pl"] > base["ativo"]].itertuples():
        alertas.append(f"{r.usina} {r.safra}: Patrimônio Líquido maior que o Ativo Total")
    dup = base[base.duplicated(["usina", "safra"], keep=False)]
    for (us, sf), _ in dup.groupby(["usina", "safra"]):
        alertas.append(f"{us}: mais de uma linha na safra {sf} (o app usa a de data-base mais recente)")
    sem_cad = sorted(set(df["usina"]) - set(cad["usina"]))
    if sem_cad:
        alertas.append("Usinas sem cadastro: " + ", ".join(sem_cad))
    vazios = []
    for k in [c for c in COLUNAS_DADOS.values() if c not in ("usina", "data_base")]:
        n = base[k].isna().sum()
        if n:
            vazios.append(f"{rotulo(k)} ({n})")
    if alertas:
        for a in alertas:
            st.warning(a)
    else:
        st.success("Nenhuma inconsistência encontrada.")
    if vazios:
        st.caption("Campos em branco (nº de linhas): " + ", ".join(vazios))

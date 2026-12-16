"""
Relatório de suspeitas SIGMA: quem criou, horário e status.

Uso:
    streamlit run app_relatorio.py
"""

from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

PASTA = Path(__file__).resolve().parent
HISTORICO = PASTA / "historico_suspeita.xlsx"

# Cores fixas por status (a cor segue o status, mesmo quando um filtro esconde algum).
# Cada status tem uma versão para tema claro e outra para tema escuro.
CORES_STATUS_CLARO = {
    "PROCEDIDO": "#257de0",
    "IMPROCEDIDO": "#f47230",
    "ASSOCIADO": "#00b894",
    "CANCELADO": "#f2a600",
    "ABERTO": "#ee7fac",
}
CORES_STATUS_ESCURO = {
    "PROCEDIDO": "#338ced",
    "IMPROCEDIDO": "#e76624",
    "ASSOCIADO": "#00a888",
    "CANCELADO": "#d28e05",
    "ABERTO": "#e24d8b",
}
USUARIOS_AUTOMATICOS = ["SIGMA"]
ORDEM_STATUS = {estado: i for i, estado in enumerate(CORES_STATUS_CLARO)}


def fmt(n: float) -> str:
    return f"{n:,.0f}".replace(",", ".")


def pct(x: float, casas: int = 1) -> str:
    if 0 < x < 10 ** -(casas + 2):
        return f"<{10 ** -casas:.{casas}f}%".replace(".", ",")
    return f"{x:.{casas}%}".replace(".", ",")


# Eixos com separador de milhar brasileiro (1.200 em vez de 1,200).
EIXO_MILHAR = dict(format=",.0f", labelExpr="replace(datum.label, /,/g, '.')")


@st.cache_data(show_spinner="Carregando planilha...")
def carregar(caminho: str, sheet: str, _mtime: float) -> pd.DataFrame:
    df = pd.read_excel(caminho, sheet_name=sheet, engine="openpyxl")
    df["USUARIO"] = df["USUARIO"].fillna("(sem usuário)").astype(str).str.strip()
    df["ESTADO"] = df["ESTADO"].fillna("(sem status)").astype(str).str.strip()
    df["DATA_SUSPEITA"] = pd.to_datetime(df["DATA_SUSPEITA"])
    df["HORA"] = df["DATA_SUSPEITA"].dt.hour
    df["DIA"] = df["DATA_SUSPEITA"].dt.normalize()
    df["ORDEM_STATUS"] = df["ESTADO"].map(ORDEM_STATUS).fillna(len(ORDEM_STATUS))
    return df


def fonte_de_dados() -> tuple[Path, str]:
    if HISTORICO.exists():
        return HISTORICO, "Suspeita"
    cargas = [p for p in PASTA.glob("carga*.xlsx") if not p.name.startswith("~$")]
    if not cargas:
        st.error("Não encontrei o histórico nem uma planilha de carga. Rode `python atualizar_historico.py` primeiro.")
        st.stop()
    carga = max(cargas, key=lambda p: p.stat().st_mtime)
    st.warning(f"Histórico ainda não existe; mostrando a carga **{carga.name}**. Rode `python atualizar_historico.py` para criar.")
    return carga, "Suspeita"


st.set_page_config(page_title="Relatório de Suspeitas SIGMA", layout="wide")

# Cores conforme o tema (claro/escuro) do navegador; o contorno das barras usa a cor do fundo.
TEMA_ESCURO = st.context.theme.type == "dark"
CORES_STATUS = CORES_STATUS_ESCURO if TEMA_ESCURO else CORES_STATUS_CLARO
FUNDO = "#0e1117" if TEMA_ESCURO else "#ffffff"
COR_LINHA = CORES_STATUS["PROCEDIDO"]
ESCALA_STATUS = alt.Scale(domain=list(CORES_STATUS), range=list(CORES_STATUS.values()))
st.title("Relatório de Suspeitas")

caminho, aba = fonte_de_dados()
df = carregar(str(caminho), aba, caminho.stat().st_mtime)
st.caption(f"Fonte: {caminho.name} · {fmt(len(df))} suspeitas · "
           f"de {df['DATA_SUSPEITA'].min():%d/%m/%Y} a {df['DATA_SUSPEITA'].max():%d/%m/%Y}")

# ---------------- Filtros ----------------
data_min, data_max = df["DIA"].min().date(), df["DIA"].max().date()
f1, f2, f3, f4 = st.columns([1.2, 1.4, 1.4, 1])
periodo = f1.date_input("Período", value=(data_min, data_max), min_value=data_min, max_value=data_max, format="DD/MM/YYYY")
status_sel = f2.multiselect("Status", sorted(df["ESTADO"].unique()), placeholder="Todos")
usuarios_sel = f3.multiselect("Criado por", df["USUARIO"].value_counts().index.tolist(), placeholder="Todos")
uf_sel = f4.multiselect("UF", sorted(df["UF"].dropna().unique()), placeholder="Todas")

if isinstance(periodo, (tuple, list)) and len(periodo) == 2:
    inicio, fim = periodo
else:  # usuário escolheu só a data inicial
    inicio = fim = periodo[0] if isinstance(periodo, (tuple, list)) else periodo

filtro = df["DIA"].between(pd.Timestamp(inicio), pd.Timestamp(fim))
if status_sel:
    filtro &= df["ESTADO"].isin(status_sel)
if usuarios_sel:
    filtro &= df["USUARIO"].isin(usuarios_sel)
if uf_sel:
    filtro &= df["UF"].isin(uf_sel)
dados = df[filtro]

if dados.empty:
    st.info("Nenhuma suspeita com esses filtros.")
    st.stop()

# ---------------- Indicadores ----------------
total = len(dados)
contagem = dados["ESTADO"].value_counts()
k = st.columns(5)
k[0].metric("Suspeitas", fmt(total))
for col, estado in zip(k[1:], ["PROCEDIDO", "IMPROCEDIDO", "ASSOCIADO", "ABERTO"]):
    n = int(contagem.get(estado, 0))
    col.metric(estado.capitalize(), fmt(n), f"{pct(n / total)} do total", delta_color="off", delta_arrow="off")

legenda = alt.Legend(title=None, orient="top", direction="horizontal")
tooltip_status = [
    alt.Tooltip("ESTADO:N", title="Status"),
    alt.Tooltip("qtd:Q", title="Suspeitas", format="d"),
]

# ---------------- Quem criou ----------------
st.subheader("Quem criou")
c1, c2 = st.columns([3, 1])
mostrar_auto = c2.toggle("Incluir SIGMA (automático)", value=False)
top_n = c2.slider("Quantos usuários mostrar", 5, 40, 15)

base_usuarios = dados if mostrar_auto else dados[~dados["USUARIO"].isin(USUARIOS_AUTOMATICOS)]
n_auto = int(dados["USUARIO"].isin(USUARIOS_AUTOMATICOS).sum())
if not mostrar_auto and n_auto:
    c2.caption(f"SIGMA criou {fmt(n_auto)} suspeitas ({pct(n_auto / total, 0)}) e está fora do gráfico.")

if base_usuarios.empty:
    c1.info("Sem suspeitas criadas por usuários com esses filtros.")
else:
    top = base_usuarios["USUARIO"].value_counts().head(top_n)
    por_usuario = (
        base_usuarios[base_usuarios["USUARIO"].isin(top.index)]
        .groupby(["USUARIO", "ESTADO", "ORDEM_STATUS"]).size().reset_index(name="qtd")
    )
    por_usuario["total_usuario"] = por_usuario["USUARIO"].map(top)
    grafico_usuarios = (
        alt.Chart(por_usuario)
        .mark_bar(size=18, cornerRadiusEnd=4, stroke=FUNDO, strokeWidth=2)
        .encode(
            y=alt.Y("USUARIO:N", sort=top.index.tolist(), title=None, axis=alt.Axis(labelLimit=260)),
            x=alt.X("qtd:Q", stack="zero", title="Suspeitas criadas", axis=alt.Axis(grid=True, **EIXO_MILHAR)),
            color=alt.Color("ESTADO:N", scale=ESCALA_STATUS, legend=legenda),
            order=alt.Order("ORDEM_STATUS:Q"),
            tooltip=[alt.Tooltip("USUARIO:N", title="Criado por"), *tooltip_status,
                     alt.Tooltip("total_usuario:Q", title="Total do usuário", format="d")],
        )
    )
    c1.altair_chart(grafico_usuarios, width="stretch", height=max(260, 28 * len(top) + 60))

# ---------------- Horário ----------------
st.subheader("Horário de criação")
h1, h2 = st.columns(2)

por_hora = dados.groupby(["HORA", "ESTADO", "ORDEM_STATUS"]).size().reset_index(name="qtd")
grafico_hora = (
    alt.Chart(por_hora)
    .mark_bar(size=16, cornerRadiusTopLeft=4, cornerRadiusTopRight=4, stroke=FUNDO, strokeWidth=2)
    .encode(
        x=alt.X("HORA:O", title="Hora do dia", scale=alt.Scale(domain=list(range(24))),
                axis=alt.Axis(labelAngle=0, labelExpr="datum.value + 'h'")),
        y=alt.Y("qtd:Q", stack="zero", title="Suspeitas", axis=alt.Axis(**EIXO_MILHAR)),
        color=alt.Color("ESTADO:N", scale=ESCALA_STATUS, legend=legenda),
        order=alt.Order("ORDEM_STATUS:Q"),
        tooltip=[alt.Tooltip("HORA:O", title="Hora"), *tooltip_status],
    )
    .properties(title="Por hora do dia")
)
h1.altair_chart(grafico_hora, width="stretch", height=340)

por_dia = dados.groupby("DIA").size().reset_index(name="qtd")
hover = alt.selection_point(fields=["DIA"], nearest=True, on="pointerover", empty=False)
linha = alt.Chart(por_dia).encode(
    x=alt.X("DIA:T", title=None, axis=alt.Axis(format="%d/%m")),
    y=alt.Y("qtd:Q", title="Suspeitas por dia", axis=alt.Axis(**EIXO_MILHAR)),
)
grafico_dia = alt.layer(
    linha.mark_line(strokeWidth=2, color=COR_LINHA),
    linha.mark_rule(color="#474747" if TEMA_ESCURO else "#c2c2c2").encode(
        opacity=alt.condition(hover, alt.value(1), alt.value(0)),
        tooltip=[alt.Tooltip("DIA:T", title="Dia", format="%d/%m/%Y"),
                 alt.Tooltip("qtd:Q", title="Suspeitas", format="d")],
    ).add_params(hover),
    linha.mark_point(size=60, filled=True, color=COR_LINHA, stroke=FUNDO, strokeWidth=2).encode(
        opacity=alt.condition(hover, alt.value(1), alt.value(0)),
    ),
).properties(title="Por dia")
h2.altair_chart(grafico_dia, width="stretch", height=340)

# ---------------- Status ----------------
st.subheader("Status")
resumo = (
    dados["ESTADO"].value_counts().rename_axis("Status").reset_index(name="Suspeitas")
    .assign(Percentual=lambda d: d["Suspeitas"] / total)
)
s1, s2 = st.columns([1, 2])
s1.dataframe(
    resumo, hide_index=True, width="stretch",
    column_config={"Percentual": st.column_config.NumberColumn(format="percent")},
)
cruzado = pd.crosstab(dados["USUARIO"], dados["ESTADO"], margins=True, margins_name="TOTAL")
cruzado = cruzado.sort_values("TOTAL", ascending=False)
s2.caption("Status por usuário")
s2.dataframe(cruzado, width="stretch", height=300)

# ---------------- Detalhe ----------------
st.subheader("Suspeitas")
colunas = ["ID_SUSPEITA", "DATA_SUSPEITA", "USUARIO", "ESTADO", "ORIGEM", "UF", "MUNICIPIO",
           "ARMARIO", "DATA_SUSPEITA_FINAL", "AFETACAO"]
detalhe = dados.sort_values("DATA_SUSPEITA", ascending=False)[colunas].rename(columns={
    "DATA_SUSPEITA": "Criada em", "USUARIO": "Criado por", "ESTADO": "Status",
    "DATA_SUSPEITA_FINAL": "Finalizada em",
})
st.dataframe(
    detalhe, hide_index=True, width="stretch", height=420,
    column_config={
        "ID_SUSPEITA": st.column_config.NumberColumn(format="%d"),
        "Criada em": st.column_config.DatetimeColumn(format="DD/MM/YYYY HH:mm:ss"),
        "Finalizada em": st.column_config.DatetimeColumn(format="DD/MM/YYYY HH:mm:ss"),
    },
)
st.download_button(
    "Baixar CSV filtrado",
    detalhe.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
    file_name="suspeitas_filtradas.csv",
    mime="text/csv",
)

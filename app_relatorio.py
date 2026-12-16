"""
Relatório de suspeitas SIGMA: quem criou, horário e status.

Uso:
    streamlit run app_relatorio.py
"""

from __future__ import annotations

import inspect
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


# ---------------- Compatibilidade com versões antigas do Streamlit ----------------
# O app usa recursos novos quando a versão instalada tem, e a forma antiga quando não tem.

def _parametros(func) -> dict:
    try:
        return dict(inspect.signature(func).parameters)
    except (TypeError, ValueError):
        return {}


def chamar(func, *args, **kwargs):
    """Chama a função do Streamlit descartando argumentos que a versão instalada não conhece."""
    params = _parametros(func)
    aceita_tudo = any(p.kind == p.VAR_KEYWORD for p in params.values())
    if params and not aceita_tudo:
        kwargs = {k: v for k, v in kwargs.items() if k in params}
    return func(*args, **kwargs)


_PARAMS_TABELA = _parametros(st.dataframe)
TABELA_LARGURA_NOVA = isinstance(getattr(_PARAMS_TABELA.get("width"), "default", None), str)
GRAFICO_ALTURA_NOVA = "height" in _parametros(st.altair_chart)
METRICA_SEM_SETA = "delta_arrow" in _parametros(st.metric)


def mostrar_grafico(local, grafico, altura: int) -> None:
    if GRAFICO_ALTURA_NOVA:
        local.altair_chart(grafico, width="stretch", height=altura)
    else:
        local.altair_chart(grafico.properties(height=altura), use_container_width=True)


def mostrar_tabela(local, tabela: pd.DataFrame, **kwargs) -> None:
    if TABELA_LARGURA_NOVA:
        chamar(local.dataframe, tabela, width="stretch", **kwargs)
    else:
        chamar(local.dataframe, tabela, use_container_width=True, **kwargs)


COLUNAS_CONFIG = getattr(st, "column_config", None)  # st.column_config existe a partir do 1.23
ALTAIR_5 = hasattr(alt, "selection_point")
cache = getattr(st, "cache_data", None) or st.cache


def detectar_tema_escuro() -> bool | None:
    """True/False quando dá para saber o tema; None quando a versão do Streamlit não informa."""
    tema = getattr(getattr(st, "context", None), "theme", None)  # st.context.theme só existe a partir do 1.46
    tipo = getattr(tema, "type", None)
    if tipo is None:
        tipo = st.get_option("theme.base")  # tema fixado em .streamlit/config.toml, se houver
    if tipo in ("dark", "light"):
        return tipo == "dark"
    return None


@cache(show_spinner="Carregando planilha...")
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

# Cores conforme o tema (claro/escuro). O contorno entre as barras usa a cor do fundo;
# se a versão do Streamlit não informa o tema, as barras ficam sem contorno (funciona nos dois temas).
TEMA_ESCURO = detectar_tema_escuro()
CORES_STATUS = CORES_STATUS_ESCURO if TEMA_ESCURO else CORES_STATUS_CLARO
if TEMA_ESCURO is None:
    CONTORNO = {}
else:
    CONTORNO = dict(stroke="#0e1117" if TEMA_ESCURO else "#ffffff", strokeWidth=2)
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
periodo = chamar(f1.date_input, "Período", value=(data_min, data_max), min_value=data_min, max_value=data_max, format="DD/MM/YYYY")
status_sel = chamar(f2.multiselect, "Status", sorted(df["ESTADO"].unique()), placeholder="Todos")
usuarios_sel = chamar(f3.multiselect, "Criado por", df["USUARIO"].value_counts().index.tolist(), placeholder="Todos")
uf_sel = chamar(f4.multiselect, "UF", sorted(df["UF"].dropna().unique()), placeholder="Todas")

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
    if METRICA_SEM_SETA:
        col.metric(estado.capitalize(), fmt(n), f"{pct(n / total)} do total", delta_color="off", delta_arrow="off")
    else:  # versões antigas sempre desenham uma seta no delta; o percentual vai como legenda
        col.metric(estado.capitalize(), fmt(n))
        col.caption(f"{pct(n / total)} do total")

legenda = alt.Legend(title=None, orient="top", direction="horizontal")
tooltip_status = [
    alt.Tooltip("ESTADO:N", title="Status"),
    alt.Tooltip("qtd:Q", title="Suspeitas", format="d"),
]

# ---------------- Quem criou ----------------
st.subheader("Quem criou")
c1, c2 = st.columns([3, 1])
mostrar_auto = getattr(c2, "toggle", c2.checkbox)("Incluir SIGMA (automático)", value=False)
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
        .mark_bar(size=18, cornerRadiusEnd=4, **CONTORNO)
        .encode(
            y=alt.Y("USUARIO:N", sort=top.index.tolist(), title=None, axis=alt.Axis(labelLimit=260)),
            x=alt.X("qtd:Q", stack="zero", title="Suspeitas criadas", axis=alt.Axis(grid=True, **EIXO_MILHAR)),
            color=alt.Color("ESTADO:N", scale=ESCALA_STATUS, legend=legenda),
            order=alt.Order("ORDEM_STATUS:Q"),
            tooltip=[alt.Tooltip("USUARIO:N", title="Criado por"), *tooltip_status,
                     alt.Tooltip("total_usuario:Q", title="Total do usuário", format="d")],
        )
    )
    mostrar_grafico(c1, grafico_usuarios, max(260, 28 * len(top) + 60))

# ---------------- Horário ----------------
st.subheader("Horário de criação")
h1, h2 = st.columns(2)

por_hora = dados.groupby(["HORA", "ESTADO", "ORDEM_STATUS"]).size().reset_index(name="qtd")
grafico_hora = (
    alt.Chart(por_hora)
    .mark_bar(size=16, cornerRadiusTopLeft=4, cornerRadiusTopRight=4, **CONTORNO)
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
mostrar_grafico(h1, grafico_hora, 340)

por_dia = dados.groupby("DIA").size().reset_index(name="qtd")
linha = alt.Chart(por_dia).encode(
    x=alt.X("DIA:T", title=None, axis=alt.Axis(format="%d/%m")),
    y=alt.Y("qtd:Q", title="Suspeitas por dia", axis=alt.Axis(**EIXO_MILHAR)),
)
tooltip_dia = [alt.Tooltip("DIA:T", title="Dia", format="%d/%m/%Y"),
               alt.Tooltip("qtd:Q", title="Suspeitas", format="d")]
if ALTAIR_5:
    # Linha vertical + ponto acompanhando o mouse.
    hover = alt.selection_point(fields=["DIA"], nearest=True, on="pointerover", empty=False)
    grafico_dia = alt.layer(
        linha.mark_line(strokeWidth=2, color=COR_LINHA),
        linha.mark_rule(color="#474747" if TEMA_ESCURO else "#c2c2c2").encode(
            opacity=alt.condition(hover, alt.value(1), alt.value(0)),
            tooltip=tooltip_dia,
        ).add_params(hover),
        linha.mark_point(size=60, filled=True, color=COR_LINHA, **CONTORNO).encode(
            opacity=alt.condition(hover, alt.value(1), alt.value(0)),
        ),
    )
else:  # Altair 4: linha com dica ao passar o mouse sobre os pontos
    grafico_dia = linha.mark_line(strokeWidth=2, color=COR_LINHA, point=alt.OverlayMarkDef(size=20, opacity=0.01)).encode(
        tooltip=tooltip_dia,
    )
grafico_dia = grafico_dia.properties(title="Por dia")
mostrar_grafico(h2, grafico_dia, 340)

# ---------------- Status ----------------
st.subheader("Status")
resumo = (
    dados["ESTADO"].value_counts().rename_axis("Status").reset_index(name="Suspeitas")
    .assign(Percentual=lambda d: [pct(x, 2) for x in d["Suspeitas"] / total])
)
s1, s2 = st.columns([1, 2])
mostrar_tabela(s1, resumo, hide_index=True)
cruzado = pd.crosstab(dados["USUARIO"], dados["ESTADO"], margins=True, margins_name="TOTAL")
cruzado = cruzado.sort_values("TOTAL", ascending=False)
s2.caption("Status por usuário")
mostrar_tabela(s2, cruzado, height=300)

# ---------------- Detalhe ----------------
st.subheader("Suspeitas")
colunas = ["ID_SUSPEITA", "DATA_SUSPEITA", "USUARIO", "ESTADO", "ORIGEM", "UF", "MUNICIPIO",
           "ARMARIO", "DATA_SUSPEITA_FINAL", "AFETACAO"]
detalhe = dados.sort_values("DATA_SUSPEITA", ascending=False)[colunas].rename(columns={
    "DATA_SUSPEITA": "Criada em", "USUARIO": "Criado por", "ESTADO": "Status",
    "DATA_SUSPEITA_FINAL": "Finalizada em",
})
config_detalhe = None
if COLUNAS_CONFIG is not None:
    config_detalhe = {
        "ID_SUSPEITA": COLUNAS_CONFIG.NumberColumn(format="%d"),
        "Criada em": COLUNAS_CONFIG.DatetimeColumn(format="DD/MM/YYYY HH:mm:ss"),
        "Finalizada em": COLUNAS_CONFIG.DatetimeColumn(format="DD/MM/YYYY HH:mm:ss"),
    }
mostrar_tabela(st, detalhe, hide_index=True, height=420, column_config=config_detalhe)
st.download_button(
    "Baixar CSV filtrado",
    detalhe.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
    file_name="suspeitas_filtradas.csv",
    mime="text/csv",
)

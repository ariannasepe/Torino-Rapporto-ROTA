"""
3_economia_innovazione.py — Sezione "Economia e innovazione"
Città Metropolitana di Torino
"""
import textwrap

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from shared_rota import SHARED_CSS, render_header, render_sidebar_nav, section_header, kpi_card, plotly_layout

# ── Percorsi dataset ─────────────────────────────────────────────────────
# Modifica questi percorsi con quelli corretti sul tuo computer.
PATH_ANDAMENTO_ECONOMIA = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\economia\Economia (andamento dell_economia) .xlsx"
PATH_IMPRESE_OCCUPAZIONE = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\economia\Economia (Imprese e Occupazione).xls.xlsx"
PATH_SCAMBI_ESTERO = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\economia\Economia (scambi con l_estero).xlsx"

st.set_page_config(
    page_title="Economia e innovazione — Rapporto Giorgio Rota",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown(SHARED_CSS, unsafe_allow_html=True)

render_sidebar_nav(active_key="economia_innovazione")
render_header(subtitle="Economia e innovazione", detail="Occupazione, disoccupazione, import/export, innovazione e imprese")

section_header("Area tematica 3 / 8", "Economia e innovazione")


def wrap_title(text: str, width: int = 70) -> str:
    """Spezza un titolo lungo su più righe con <br>, per evitare che Plotly
    lo tagli quando il grafico è stretto (es. due colonne affiancate)."""
    return "<br>".join(textwrap.wrap(text, width=width))


def add_trend(fig, x, y, color, name="Trend lineare"):
    """Aggiunge una retta di tendenza tratteggiata (regressione lineare)."""
    coeffs = np.polyfit(x, y, 1)
    trend_y = np.polyval(coeffs, x)
    fig.add_trace(go.Scatter(
        x=x, y=trend_y, mode="lines", name=name,
        line=dict(color=color, width=1.5, dash="dot"),
        hoverinfo="skip", showlegend=False,
    ))


def load_disoccupazione(path: str) -> pd.DataFrame:
    """Foglio 'Economia 2.13' — Tassi di disoccupazione generale e giovanile
    nella città metropolitana di Torino."""
    df = pd.read_excel(path, sheet_name="Economia 2.13", header=7)
    df.columns = ["anno", "generale", "giovanile"]
    df["anno"] = pd.to_numeric(df["anno"], errors="coerce")
    df["generale"] = pd.to_numeric(df["generale"], errors="coerce")
    df["giovanile"] = pd.to_numeric(df["giovanile"], errors="coerce")
    df = df.dropna(subset=["anno"])
    df["anno"] = df["anno"].astype(int)
    return df.reset_index(drop=True)


def load_import_export(path: str) -> pd.DataFrame:
    """Foglio 'Economia 2.19' — Importazioni ed esportazioni della città
    metropolitana di Torino."""
    df = pd.read_excel(path, sheet_name="Economia 2.19", header=5)
    df.columns = ["anno", "importazioni", "esportazioni", "saldo"]
    for col in ["anno", "importazioni", "esportazioni", "saldo"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df = df.dropna(subset=["anno"])
    df["anno"] = df["anno"].astype(int)
    return df.reset_index(drop=True)


@st.cache_data
def get_disoccupazione():
    return load_disoccupazione(PATH_IMPRESE_OCCUPAZIONE)


@st.cache_data
def get_import_export():
    return load_import_export(PATH_SCAMBI_ESTERO)


try:
    df_disoccupazione = get_disoccupazione()
    df_import_export = get_import_export()
    DATA_OK = True
except FileNotFoundError as e:
    DATA_OK = False
    st.error(
        f"Non trovo i file dati. Controlla i percorsi impostati in "
        f"PATH_IMPRESE_OCCUPAZIONE e PATH_SCAMBI_ESTERO in cima a questo file. Dettaglio: {e}"
    )

# ── KPI di sintesi ──────────────────────────────────────────────────────
c1, c2, c3, c4 = st.columns(4)
if DATA_OK:
    ultimo_anno_disocc = df_disoccupazione["anno"].max()
    riga_ultimo = df_disoccupazione.loc[df_disoccupazione["anno"] == ultimo_anno_disocc].iloc[0]
    riga_picco_giovanile = df_disoccupazione.loc[df_disoccupazione["giovanile"].idxmax()]

    ultimo_anno_ie = df_import_export["anno"].max()
    riga_ie_ultimo = df_import_export.loc[df_import_export["anno"] == ultimo_anno_ie].iloc[0]
else:
    riga_ultimo = riga_picco_giovanile = riga_ie_ultimo = None
    ultimo_anno_disocc = ultimo_anno_ie = None

with c1:
    kpi_card(
        "Disoccupazione generale",
        f"{riga_ultimo['generale']:.1f}%" if DATA_OK else "—",
        f"Città metropolitana di Torino, {ultimo_anno_disocc if DATA_OK else 'ultimo anno'}",
        color="#2E86AB",
    )
with c2:
    kpi_card(
        "Disoccupazione giovanile",
        f"{riga_ultimo['giovanile']:.1f}%" if DATA_OK else "—",
        f"Città metropolitana di Torino, {ultimo_anno_disocc if DATA_OK else 'ultimo anno'}",
        color="#E85933",
    )
with c3:
    kpi_card(
        "Picco disoccupazione giovanile",
        f"{riga_picco_giovanile['giovanile']:.1f}%" if DATA_OK else "—",
        f"Raggiunto nel {int(riga_picco_giovanile['anno']) if DATA_OK else '—'}",
        color="#E85933",
    )
with c4:
    kpi_card(
        "Saldo commerciale",
        f"{riga_ie_ultimo['saldo']:,.0f} mln €".replace(",", ".") if DATA_OK else "—",
        f"Importazioni/esportazioni, {ultimo_anno_ie if DATA_OK else 'ultimo anno'}",
        color="#00880D",
    )

st.write("")

# ── Sotto-sezioni tematiche ─────────────────────────────────────────────────
tab_lavoro, tab_estero = st.tabs(["Occupazione e disoccupazione", "Scambi con l'estero"])

with tab_lavoro:
    st.markdown(f"""
    <div class="insight-box">
        Differenze marcate nella magnitudine tra il tasso di disoccupazione generale e
        quello giovanile, con un picco della disoccupazione giovanile nel
        {int(riga_picco_giovanile['anno']) if DATA_OK else 2014}
        ({riga_picco_giovanile['giovanile']:.1f}% se disponibile). Un nuovo aumento si
        osserva nel 2020, seguito da un lieve decremento in entrambi i casi. Fonte:
        <em>Economia_Imprese_e_Occupazione</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        fig = go.Figure()
        fig.add_trace(go.Scatter(
            x=df_disoccupazione["anno"], y=df_disoccupazione["generale"],
            mode="lines", name="Generale", line=dict(color="#2E86AB", width=2.5),
        ))
        fig.add_trace(go.Scatter(
            x=df_disoccupazione["anno"], y=df_disoccupazione["giovanile"],
            mode="lines", name="Giovanile", line=dict(color="#E85933", width=2.5),
        ))
        add_trend(fig, df_disoccupazione["anno"], df_disoccupazione["generale"], color="#8fb8d0")
        add_trend(fig, df_disoccupazione["anno"], df_disoccupazione["giovanile"], color="#f2b193")
        fig.update_layout(**plotly_layout(
            title=dict(text=wrap_title(
                "Tassi di disoccupazione generale e giovanile nella città metropolitana di Torino"
            )),
            xaxis_title=None, yaxis_title=None,
            yaxis=dict(ticksuffix="%"),
            height=460,
        ))
        st.plotly_chart(fig, use_container_width=True)

with tab_estero:
    st.markdown("""
    <div class="insight-box">
        Andamento delle importazioni ed esportazioni della città metropolitana di Torino,
        sia nel lungo periodo che durante gli anni della pandemia da COVID-19. Fonte:
        <em>Economia_scambi_con_l_estero</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        col_decenni, col_covid = st.columns(2)

        with col_decenni:
            df_decenni = df_import_export[df_import_export["anno"].isin([1991, 2001, 2011, 2021])]
            df_decenni_long = df_decenni.melt(
                id_vars="anno",
                value_vars=["importazioni", "esportazioni", "saldo"],
                var_name="tipo", value_name="valore",
            )
            df_decenni_long["tipo"] = df_decenni_long["tipo"].str.capitalize()
            fig2 = px.bar(
                df_decenni_long, x="anno", y="valore", color="tipo", barmode="group",
                title=wrap_title("Importazioni ed esportazioni della città metropolitana di Torino nel corso dei decenni"),
                color_discrete_map={"Importazioni": "#2E86AB", "Esportazioni": "#F4511E", "Saldo": "#B0B0B0"},
            )
            fig2.update_layout(**plotly_layout(
                xaxis_title=None, yaxis_title=None, legend_title=None,
                xaxis=dict(type="category"),
                yaxis=dict(ticksuffix=" mln €"),
            ))
            st.plotly_chart(fig2, use_container_width=True)

        with col_covid:
            df_covid = df_import_export[df_import_export["anno"].isin([2019, 2020, 2021])]
            df_covid_long = df_covid.melt(
                id_vars="anno",
                value_vars=["importazioni", "esportazioni", "saldo"],
                var_name="tipo", value_name="valore",
            )
            df_covid_long["tipo"] = df_covid_long["tipo"].str.capitalize()
            fig3 = px.bar(
                df_covid_long, x="anno", y="valore", color="tipo", barmode="group",
                title=wrap_title("Importazioni ed esportazioni della città metropolitana di Torino durante il periodo del COVID-19"),
                color_discrete_map={"Importazioni": "#2E86AB", "Esportazioni": "#F4511E", "Saldo": "#B0B0B0"},
            )
            fig3.update_layout(**plotly_layout(
                xaxis_title=None, yaxis_title=None, legend_title=None,
                xaxis=dict(type="category"),
                yaxis=dict(ticksuffix=" mln €"),
            ))
            st.plotly_chart(fig3, use_container_width=True)

st.write("")
st.markdown('<div class="divider"></div>', unsafe_allow_html=True)
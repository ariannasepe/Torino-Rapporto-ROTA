"""
2_situazione_demografica.py — Sezione "Demografia"
Città Metropolitana di Torino
"""
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from shared_rota import (
    SHARED_CSS, render_header, render_sidebar_nav, section_header,
    kpi_card, wip_placeholder, plotly_layout, AREA_COLORS,
)

st.set_page_config(
    page_title="Demografia — Rapporto Giorgio Rota",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown(SHARED_CSS, unsafe_allow_html=True)

render_sidebar_nav(active_key="demografia")
render_header(
    subtitle="Demografia",
    detail="Popolazione residente, natalità/mortalità, saldo migratorio, incidenza stranieri",
)

section_header("Area tematica 2 / 8", "Demografia")

# ── Caricamento dati ─────────────────────────────────────────────────────────
DATA_PATH = Path(r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\demografia\Demografia_.xlsx")


@st.cache_data
def load_popolazione(path: Path) -> pd.DataFrame:
    """Sheet 'Demografia 1.1' — popolazione residente nel comune di Torino."""
    df = pd.read_excel(path, sheet_name="Demografia 1.1", header=7)
    df.columns = ["Anno", "Comune_Ufficio", "Comune_Istat"]
    df["Anno"] = pd.to_numeric(df["Anno"], errors="coerce")
    df["Comune_Istat"] = pd.to_numeric(df["Comune_Istat"], errors="coerce")
    df = df.dropna(subset=["Anno", "Comune_Istat"])
    df["Anno"] = df["Anno"].astype(int)
    return df[["Anno", "Comune_Istat"]].reset_index(drop=True)


@st.cache_data
def load_stranieri(path: Path) -> pd.DataFrame:
    """Sheet 'Demografia 1.13' — % stranieri su residenti nel comune di Torino."""
    df = pd.read_excel(path, sheet_name="Demografia 1.13", header=8)
    df = df.rename(columns={
        df.columns[0]: "Anno",
        "% stranieri su residenti": "Pct_stranieri",
    })
    df["Anno"] = pd.to_numeric(df["Anno"], errors="coerce")
    df["Pct_stranieri"] = pd.to_numeric(df["Pct_stranieri"], errors="coerce")
    df = df.dropna(subset=["Anno", "Pct_stranieri"])
    df["Anno"] = df["Anno"].astype(int)
    return df[["Anno", "Pct_stranieri"]].reset_index(drop=True)


def add_trend(fig, x, y, color, name="Trend lineare"):
    """Aggiunge una retta di tendenza tratteggiata (regressione lineare) al grafico."""
    coeffs = np.polyfit(x, y, 1)
    trend_y = np.polyval(coeffs, x)
    fig.add_trace(go.Scatter(
        x=x, y=trend_y, mode="lines", name=name,
        line=dict(color=color, width=1.5, dash="dot"),
        hoverinfo="skip",
    ))


try:
    pop = load_popolazione(DATA_PATH)
    stra = load_stranieri(DATA_PATH)
    data_ok = True
except FileNotFoundError:
    data_ok = False

if not data_ok:
    st.error(
        f"File dati non trovato in `{DATA_PATH}`. "
        "Copia `Demografia_.xlsx` nella cartella `data/` del progetto e ricarica la pagina."
    )
    wip_placeholder("👥", "Dati non disponibili", "Verifica il percorso del file Demografia_.xlsx")
else:
    color = AREA_COLORS["demografia"]

    # ── KPI di sintesi ───────────────────────────────────────────────────────
    pop_ultimo = pop.iloc[-1]
    pop_primo = pop.iloc[0]
    var_pct = (pop_ultimo["Comune_Istat"] - pop_primo["Comune_Istat"]) / pop_primo["Comune_Istat"] * 100
    stra_ultimo = stra.iloc[-1]
    stra_max = stra.loc[stra["Pct_stranieri"].idxmax()]

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        kpi_card("Popolazione residente", f"{pop_ultimo['Comune_Istat']:,.0f}".replace(",", "."),
                  f"Comune di Torino, {int(pop_ultimo['Anno'])}", color=color)
    with c2:
        kpi_card("Variazione dal 1982", f"{var_pct:,.1f}%".replace(".", ","),
                  f"Periodo {int(pop_primo['Anno'])}–{int(pop_ultimo['Anno'])}", color="#E85933")
    with c3:
        kpi_card("Incidenza stranieri", f"{stra_ultimo['Pct_stranieri']:,.1f}%".replace(".", ","),
                  f"Sul totale residenti, {int(stra_ultimo['Anno'])}", color=color)
    with c4:
        kpi_card("Picco incidenza stranieri", f"{stra_max['Pct_stranieri']:,.1f}%".replace(".", ","),
                  f"Raggiunto nel {int(stra_max['Anno'])}", color="#E85933")

    st.write("")

    tab_pop, tab_stranieri = st.tabs(["Popolazione residente", "Incidenza stranieri"])

    # ── Grafico 1: popolazione residente ─────────────────────────────────────
    with tab_pop:
        st.markdown("""
        <div class="insight-box">
            <strong>Trend demografico negativo</strong>, con una leggera ripresa nei primi 10 anni
            del 2000. La popolazione residente nel comune di Torino è passata da circa 1,18 milioni
            di abitanti nel 1982 agli attuali livelli, in calo pressoché costante.
        </div>
        """, unsafe_allow_html=True)

        fig = go.Figure()
        fig.add_trace(go.Scatter(
            x=pop["Anno"], y=pop["Comune_Istat"], mode="lines",
            name="Popolazione residente", line=dict(color=color, width=2.5),
            fill="tozeroy", fillcolor=f"rgba(46,134,171,0.08)",
        ))
        add_trend(fig, pop["Anno"], pop["Comune_Istat"], color="#8a96a3")
        fig.update_layout(**plotly_layout(
            yaxis=dict(range=[600000, 1300000], tickformat=",.0f"),
            title=dict(text="Popolazione residente nella città di Torino (dati Istat)"),
            height=420,
        ))
        st.plotly_chart(fig, use_container_width=True)

    # ── Grafico 2: incidenza stranieri ───────────────────────────────────────
    with tab_stranieri:
        st.markdown(f"""
        <div class="insight-box">
            <strong>Incremento sostanziale della percentuale di stranieri</strong> sul totale dei
            residenti, con un picco nel {int(stra_max['Anno'])} ({stra_max['Pct_stranieri']:.1f}%),
            seguito da una lieve stabilizzazione negli anni più recenti.
        </div>
        """, unsafe_allow_html=True)

        fig2 = go.Figure()
        fig2.add_trace(go.Scatter(
            x=stra["Anno"], y=stra["Pct_stranieri"], mode="lines",
            name="% stranieri su residenti", line=dict(color=color, width=2.5),
        ))
        add_trend(fig2, stra["Anno"], stra["Pct_stranieri"], color="#8a96a3")
        fig2.update_layout(**plotly_layout(
            yaxis=dict(ticksuffix="%"),
            title=dict(text="% stranieri su residenti nel comune di Torino"),
            height=420,
        ))
        st.plotly_chart(fig2, use_container_width=True)

    st.write("")
    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

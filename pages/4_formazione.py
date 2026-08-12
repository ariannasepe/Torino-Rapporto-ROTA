"""
4_formazione.py — Sezione "Formazione"
Città Metropolitana di Torino
"""
import textwrap

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from shared_rota import SHARED_CSS, render_header, render_sidebar_nav, section_header, kpi_card, plotly_layout

# ── Percorsi dataset ─────────────────────────────────────────────────────
# Modifica questi percorsi con quelli corretti sul tuo computer.
PATH_ISTRUZIONE_PRIMARIA = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\formazione\istruzione primaria e secondaria).xlsx"
PATH_UNIVERSITA = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\formazione\Formazione (università).xlsx"

st.set_page_config(
    page_title="Formazione — Rapporto Giorgio Rota",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown(SHARED_CSS, unsafe_allow_html=True)

render_sidebar_nav(active_key="formazione")
render_header(subtitle="Formazione", detail="Istruzione primaria e secondaria, università, NEET")

section_header("Area tematica 4 / 8", "Formazione")


def wrap_title(text: str, width: int = 70) -> str:
    """Spezza un titolo lungo su più righe con <br>, per evitare che Plotly
    lo tagli quando il grafico è stretto (es. due colonne affiancate)."""
    return "<br>".join(textwrap.wrap(text, width=width))


# ── Funzioni di caricamento dati ─────────────────────────────────────────
def load_iscritti_sedi(path: str) -> pd.DataFrame:
    """Foglio 'Formazione 3.2', blocco 'TOT città metropolitana' — iscritti e
    sedi per grado di istruzione (Nidi, Materne, Elementari, Medie inferiori)."""
    raw = pd.read_excel(path, sheet_name="Formazione 3.2", header=None)
    tot_row = raw[raw[1] == "TOT città metropolitana"].index[0]
    year_row = tot_row + 1
    data_start = tot_row + 3
    categorie = ["Nidi*", "Materne", "Elementari ", "Medie inferiori "]
    target_years = ["1996-97", "2006-07", "2016-17", "2021-22"]

    records = []
    for anno in target_years:
        col = raw.loc[year_row][raw.loc[year_row] == anno].index[0]
        for i, cat in enumerate(categorie):
            row_idx = data_start + i
            records.append({
                "anno": anno,
                "categoria": cat.strip(),
                "iscritti": raw.iloc[row_idx, col],
                "sedi": raw.iloc[row_idx, col + 1],
            })
    df = pd.DataFrame(records)
    df["iscritti"] = pd.to_numeric(df["iscritti"], errors="coerce")
    df["sedi"] = pd.to_numeric(df["sedi"], errors="coerce")
    return df


def load_neet(path: str) -> pd.DataFrame:
    """Foglio 'Formazione 3.6' — giovani che non studiano né lavorano (Neet)
    nella città di Torino, 2004-2019."""
    df = pd.read_excel(path, sheet_name="Formazione 3.6", header=6)
    df = df.rename(columns={df.columns[0]: "città"})
    torino = df[df["città"] == "Torino"].iloc[0]
    year_cols = [c for c in df.columns if c != "città"]
    out = pd.DataFrame({
        "anno": [int(c) for c in year_cols],
        "neet_pct": [torino[c] for c in year_cols],
    })
    out["neet_pct"] = pd.to_numeric(out["neet_pct"], errors="coerce")
    return out.dropna().reset_index(drop=True)


def load_atenei(path: str) -> pd.DataFrame:
    """Foglio 'Formazione 3.9' — iscritti a Università di Torino e Politecnico
    di Torino, 2013/14-2020/21.

    Nota: nel file caricato non è disponibile una serie storica per Università
    del Piemonte Orientale, Università Cattolica e Università di Scienze
    Gastronomiche di Bra (presenti solo come singolo anno nel foglio 3.10) —
    per ora il grafico include quindi solo i due atenei torinesi principali.
    """
    raw = pd.read_excel(path, sheet_name="Formazione 3.9", header=None)
    year_row = raw.iloc[5]
    target_years = ["2013-14", "2014-15", "2015-16", "2016-17",
                     "2017-18", "2018-19", "2019-20", "2020-21"]
    unis = {"Torino Università": "Università di Torino", "Torino Politecnico": "Politecnico di Torino"}

    records = []
    for idx, val in raw[0].items():
        if val in unis:
            for anno in target_years:
                col = year_row[year_row == anno].index[0]
                records.append({"anno": anno, "ateneo": unis[val], "iscritti": raw.iloc[idx, col]})
    df = pd.DataFrame(records)
    df["iscritti"] = pd.to_numeric(df["iscritti"], errors="coerce")
    return df


@st.cache_data
def get_iscritti_sedi():
    return load_iscritti_sedi(PATH_ISTRUZIONE_PRIMARIA)


@st.cache_data
def get_neet():
    return load_neet(PATH_ISTRUZIONE_PRIMARIA)


@st.cache_data
def get_atenei():
    return load_atenei(PATH_UNIVERSITA)


try:
    df_iscritti_sedi = get_iscritti_sedi()
    df_neet = get_neet()
    df_atenei = get_atenei()
    DATA_OK = True
except FileNotFoundError as e:
    DATA_OK = False
    st.error(
        f"Non trovo i file dati. Controlla i percorsi impostati in "
        f"PATH_ISTRUZIONE_PRIMARIA e PATH_UNIVERSITA in cima a questo file. Dettaglio: {e}"
    )

# ── KPI di sintesi ──────────────────────────────────────────────────────
c1, c2, c3, c4 = st.columns(4)
if DATA_OK:
    ultimo_iscritti = df_iscritti_sedi[df_iscritti_sedi["anno"] == "2021-22"]["iscritti"].sum()
    ultimo_sedi = df_iscritti_sedi[df_iscritti_sedi["anno"] == "2021-22"]["sedi"].sum()
    neet_ultimo = df_neet.iloc[-1]
    neet_picco = df_neet.loc[df_neet["neet_pct"].idxmax()]
    ultimo_anno_ateneo = df_atenei["anno"].max()
    torino_uni_ultimo = df_atenei.loc[
        (df_atenei["ateneo"] == "Università di Torino") & (df_atenei["anno"] == ultimo_anno_ateneo), "iscritti"
    ].iloc[0]
else:
    ultimo_iscritti = ultimo_sedi = neet_ultimo = neet_picco = torino_uni_ultimo = None

with c1:
    kpi_card(
        "Iscritti (fino alle medie)",
        f"{ultimo_iscritti:,.0f}".replace(",", ".") if DATA_OK else "—",
        "Città metropolitana, 2021/22", color="#F9A825",
    )
with c2:
    kpi_card(
        "Sedi istituti", f"{ultimo_sedi:,.0f}".replace(",", ".") if DATA_OK else "—",
        "Nidi, materne, elementari, medie inferiori — 2021/22", color="#F9A825",
    )
with c3:
    kpi_card(
        "NEET", f"{neet_ultimo['neet_pct']:.1f}%" if DATA_OK else "—",
        f"Torino città, {int(neet_ultimo['anno']) if DATA_OK else '—'}"
        + (f" · picco {neet_picco['neet_pct']:.1f}% nel {int(neet_picco['anno'])}" if DATA_OK else ""),
        color="#E85933",
    )
with c4:
    kpi_card(
        "Iscritti Università di Torino",
        f"{torino_uni_ultimo:,.0f}".replace(",", ".") if DATA_OK else "—",
        f"A.a. {ultimo_anno_ateneo if DATA_OK else '—'}", color="#2E86AB",
    )

st.write("")

# ── Sotto-sezioni tematiche ─────────────────────────────────────────────────
tab_primaria, tab_universita = st.tabs(["Istruzione primaria e secondaria", "Istruzione universitaria"])

with tab_primaria:
    st.markdown("""
    <div class="insight-box">
        Iscritti e sedi degli istituti di istruzione (nidi, materne, elementari, medie inferiori)
        nella città metropolitana di Torino, a confronto tra il 1996/97 e il 2021/22.
        Fonte: <em>istruzione_primaria_e_secondaria</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        col_iscritti, col_sedi = st.columns(2)

        with col_iscritti:
            fig1 = px.bar(
                df_iscritti_sedi, x="anno", y="iscritti", color="categoria", barmode="stack",
                title=wrap_title("Iscritti per grado di istruzione (fino alle medie inferiori) nella città metropolitana di Torino"),
                color_discrete_map={"Nidi*": "#2E86AB", "Materne": "#F4511E", "Elementari": "#B0B0B0", "Medie inferiori": "#F9A825"},
            )
            fig1.update_layout(**plotly_layout(
                xaxis_title=None, yaxis_title=None, legend_title=None,
                xaxis=dict(type="category"),
            ))
            st.plotly_chart(fig1, use_container_width=True)

        with col_sedi:
            fig2 = px.bar(
                df_iscritti_sedi, x="categoria", y="sedi", color="anno", barmode="group",
                title=wrap_title("Numero delle sedi di istituti di istruzione nella città metropolitana di Torino"),
                color_discrete_sequence=["#2E86AB", "#F4511E", "#B0B0B0", "#F9A825"],
            )
            fig2.update_layout(**plotly_layout(
                xaxis_title=None, yaxis_title=None, legend_title=None,
                xaxis=dict(type="category"),
            ))
            st.plotly_chart(fig2, use_container_width=True)

with tab_universita:
    st.markdown(f"""
    <div class="insight-box">
        Andamento dei giovani che non studiano né lavorano (NEET) a Torino, con un picco nel
        {int(neet_picco['anno']) if DATA_OK else 2013} ({neet_picco['neet_pct']:.1f}% se disponibile),
        e iscritti ai due principali atenei torinesi. Fonti: <em>istruzione_primaria_e_secondaria</em>,
        <em>Formazione_università</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        col_neet, col_atenei = st.columns(2)

        with col_neet:
            fig3 = go.Figure()
            fig3.add_trace(go.Scatter(
                x=df_neet["anno"], y=df_neet["neet_pct"], mode="lines",
                name="NEET Torino", line=dict(color="#2E86AB", width=2.5),
            ))
            import numpy as np
            coeffs = np.polyfit(df_neet["anno"], df_neet["neet_pct"], 1)
            fig3.add_trace(go.Scatter(
                x=df_neet["anno"], y=np.polyval(coeffs, df_neet["anno"]), mode="lines",
                name="Trend lineare", line=dict(color="#8a96a3", width=1.5, dash="dot"),
                hoverinfo="skip", showlegend=False,
            ))
            fig3.update_layout(**plotly_layout(
                title=dict(text=wrap_title("Giovani che non studiano e non lavorano nella città di Torino")),
                xaxis_title=None, yaxis_title=None,
                xaxis=dict(type="category"), yaxis=dict(ticksuffix="%"),
            ))
            st.plotly_chart(fig3, use_container_width=True)

        with col_atenei:
            fig4 = px.bar(
                df_atenei, x="anno", y="iscritti", color="ateneo", barmode="group",
                title=wrap_title("Iscritti negli atenei piemontesi: 2013/14 - 2020/21"),
                color_discrete_map={"Università di Torino": "#2E86AB", "Politecnico di Torino": "#F4511E"},
            )
            fig4.update_layout(**plotly_layout(
                xaxis_title=None, yaxis_title=None, legend_title=None,
                xaxis=dict(type="category"),
            ))
            st.plotly_chart(fig4, use_container_width=True)

st.write("")
st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

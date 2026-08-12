"""
8_cultura.py — Sezione "Cultura"
Città Metropolitana di Torino
"""
import textwrap

import openpyxl
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from shared_rota import SHARED_CSS, render_header, render_sidebar_nav, section_header, kpi_card, plotly_layout

# ── Percorsi dataset ─────────────────────────────────────────────────────
# Modifica questo percorso con quello corretto sul tuo computer.
PATH_CULTURA = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\cultura\Cultura.xlsx"

st.set_page_config(
    page_title="Cultura — Rapporto Giorgio Rota",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown(SHARED_CSS, unsafe_allow_html=True)

render_sidebar_nav(active_key="cultura")
render_header(subtitle="Cultura", detail="Musei, spettacoli, partecipazione culturale, turismo")

section_header("Area tematica 8 / 8", "Cultura")


def wrap_title(text: str, width: int = 70) -> str:
    """Spezza un titolo lungo su più righe con <br>, per evitare che Plotly
    lo tagli quando il grafico è stretto (es. due colonne affiancate)."""
    return "<br>".join(textwrap.wrap(text, width=width))


# ── Funzioni di caricamento dati ─────────────────────────────────────────
def load_spese_cultura_enti(path: str, anni=(2000, 2010, 2017)) -> pd.DataFrame:
    """Foglio 'Cultura 8.7' — spese per la cultura nella città metropolitana
    di Torino, per tipologia di ente (Stato, Regione, Provincia, Comuni,
    Fondazioni, TOT), per gli anni indicati (anno, ente, valore)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Cultura 8.7"]

    enti = ["Stato", "Regione", "Provincia", "Comuni", "Fondazioni", "TOT"]

    records = []
    for row in ws.iter_rows(min_row=7, max_row=30, values_only=True):
        anno = row[0]
        if anno not in anni:
            continue
        for ente, val in zip(enti, row[1:7]):
            if isinstance(val, (int, float)):
                records.append({"anno": int(anno), "ente": ente, "valore": val})

    return pd.DataFrame(records).sort_values(["ente", "anno"]).reset_index(drop=True)


def load_spesa_comunale_cultura(path: str, città=("Roma", "Milano", "Napoli", "Torino")) -> pd.DataFrame:
    """Foglio 'Cultura 8.8' — spesa dell'amministrazione comunale per la
    cultura (milioni di euro) nei capoluoghi metropolitani, 2016-2020
    (anno, città, valore)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Cultura 8.8"]

    # riga 6: anni ogni 4 colonne (B, F, J, N, R); per ciascun blocco la
    # prima colonna dati è "Spesa per cultura (milioni euro)" (indici 0-based
    # nella riga: 1, 5, 9, 13, 17)
    anni_colonne = {1: 2016, 5: 2017, 9: 2018, 13: 2019, 17: 2020}  # indice 0-based nella riga

    records = []
    for row in ws.iter_rows(min_row=8, max_row=22, values_only=True):
        city = row[0]
        if city not in città:
            continue
        for col_idx, anno in anni_colonne.items():
            val = row[col_idx]
            if isinstance(val, (int, float)):
                records.append({"anno": anno, "città": city, "valore": val})

    return pd.DataFrame(records).sort_values(["città", "anno"]).reset_index(drop=True)


def load_ingressi_musei(path: str) -> pd.DataFrame:
    """Foglio 'Cultura 8.1' — numero di ingressi annuali (2006-2021) nei 5
    complessi museali più visitati della città di Torino: Museo Egizio,
    Museo Nazionale Cinema, Musei Reali (riga 'Palazzo Reale', che dal 2013
    rappresenta il complesso unificato), La Venaria (anno, museo, valore)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Cultura 8.1"]

    years = [c.value for c in ws[7]][4:20]  # colonne E:T, anni 2006-2021
    musei = {
        8: "Museo Egizio",
        9: "Museo Nazionale Cinema",
        12: "Musei Reali",
        15: "La Venaria",
    }

    records = []
    for row_idx, nome in musei.items():
        row = [c.value for c in ws[row_idx]][4:20]
        for year, val in zip(years, row):
            if isinstance(year, (int, float)) and isinstance(val, (int, float)):
                records.append({"anno": int(year), "museo": nome, "valore": val})

    return pd.DataFrame(records).sort_values(["museo", "anno"]).reset_index(drop=True)


# ── Caricamento dati (con cache) ─────────────────────────────────────────
@st.cache_data
def get_spese_cultura_enti():
    return load_spese_cultura_enti(PATH_CULTURA)


@st.cache_data
def get_spesa_comunale_cultura():
    return load_spesa_comunale_cultura(PATH_CULTURA)


@st.cache_data
def get_ingressi_musei():
    return load_ingressi_musei(PATH_CULTURA)


try:
    df_spese_enti = get_spese_cultura_enti()
    df_spesa_comunale = get_spesa_comunale_cultura()
    df_ingressi_musei = get_ingressi_musei()
    DATA_OK = True
except FileNotFoundError as e:
    DATA_OK = False
    st.error(
        f"Non trovo il file dati. Controlla il percorso impostato in "
        f"PATH_CULTURA in cima a questo file. Dettaglio: {e}"
    )

# ── KPI di sintesi ──────────────────────────────────────────────────────
c1, c2, c3, c4 = st.columns(4)
if DATA_OK:
    tot_serie = df_spese_enti[df_spese_enti["ente"] == "TOT"].sort_values("anno")
    tot_ultimo = tot_serie.iloc[-1]
    tot_primo = tot_serie.iloc[0]
    var_tot_pct = (tot_ultimo["valore"] - tot_primo["valore"]) / tot_primo["valore"] * 100

    torino_comunale = df_spesa_comunale[df_spesa_comunale["città"] == "Torino"].sort_values("anno")
    comunale_ultimo = torino_comunale.iloc[-1]

    egizio = df_ingressi_musei[df_ingressi_musei["museo"] == "Museo Egizio"].sort_values("anno")
    egizio_ultimo = egizio.iloc[-1]
    egizio_picco = egizio.loc[egizio["valore"].idxmax()]
else:
    tot_ultimo = tot_primo = var_tot_pct = comunale_ultimo = egizio_ultimo = egizio_picco = None

with c1:
    kpi_card(
        "Spese per la cultura (TOT)",
        f"{tot_ultimo['valore']:,.0f} mln €".replace(",", ".") if DATA_OK else "—",
        f"Città metropolitana di Torino, {int(tot_ultimo['anno']) if DATA_OK else '—'}",
        color="#F9A825",
    )
with c2:
    kpi_card(
        "Variazione dal " + (f"{int(tot_primo['anno'])}" if DATA_OK else "—"),
        f"{var_tot_pct:+.1f}%".replace(".", ",") if DATA_OK else "—",
        "Spese totali per la cultura",
        color="#2E86AB",
    )
with c3:
    kpi_card(
        "Spesa comunale per cultura",
        f"{comunale_ultimo['valore']:,.1f} mln €".replace(",", ".") if DATA_OK else "—",
        f"Comune di Torino, {int(comunale_ultimo['anno']) if DATA_OK else '—'}",
        color="#F4511E",
    )
with c4:
    kpi_card(
        "Ingressi Museo Egizio",
        f"{egizio_ultimo['valore']:,.0f}".replace(",", ".") if DATA_OK else "—",
        f"{int(egizio_ultimo['anno']) if DATA_OK else '—'} "
        f"(picco: {egizio_picco['valore']:,.0f} nel {int(egizio_picco['anno'])})".replace(",", ".") if DATA_OK else "",
        color="#00880D",
    )

st.write("")

# ── Sotto-sezioni tematiche ─────────────────────────────────────────────────
tab_spese, tab_musei = st.tabs(["Spese per la cultura", "Situazione museale"])

with tab_spese:
    st.markdown("""
    <div class="insight-box">
        Picco nel 2010 nei milioni di euro spesi per fini culturali nella città metropolitana di
        Torino, seguito da un decremento sostanziale tra il 2010 e il 2017. Il Comune di Torino si
        conferma il principale finanziatore. Fonte: <em>Cultura</em> (foglio "Cultura 8.7").
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        colori_anni = {2000: "#2E86AB", 2010: "#F4511E", 2017: "#8a96a3"}
        ordine_enti = ["Stato", "Regione", "Provincia", "Comuni", "Fondazioni", "TOT"]

        fig = go.Figure()
        for anno, colore in colori_anni.items():
            serie = df_spese_enti[df_spese_enti["anno"] == anno].set_index("ente").reindex(ordine_enti)
            fig.add_trace(go.Bar(
                x=ordine_enti, y=serie["valore"], name=str(anno), marker_color=colore,
            ))
        fig.update_layout(**plotly_layout(
            title=dict(text=wrap_title("Spese per la cultura nella città metropolitana di Torino (in milioni di euro)")),
            xaxis_title=None, yaxis_title=None,
            barmode="group",
            height=460,
        ))
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("""
    <div class="insight-box">
        Confronto con le altre principali città italiane: spesa dell'amministrazione comunale per
        la cultura, 2016-2020.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        colori_città = {"Roma": "#2E86AB", "Milano": "#F4511E", "Napoli": "#8a96a3", "Torino": "#F9A825"}

        fig2 = go.Figure()
        for città, colore in colori_città.items():
            serie = df_spesa_comunale[df_spesa_comunale["città"] == città].sort_values("anno")
            fig2.add_trace(go.Scatter(
                x=serie["anno"], y=serie["valore"], mode="lines", name=città,
                line=dict(color=colore, width=2.2),
            ))
        fig2.update_layout(**plotly_layout(
            title=dict(text=wrap_title("Spesa dell'amministrazione comunale per la cultura (in milioni di euro) nelle 4 principali città metropolitane italiane")),
            xaxis_title=None, yaxis_title=None,
            xaxis=dict(type="category"),
            height=460,
        ))
        st.plotly_chart(fig2, use_container_width=True)

with tab_musei:
    st.markdown("""
    <div class="insight-box">
        Numero di ingressi annuali nei 5 complessi museali più visitati della città di Torino.
        Fonte: <em>Cultura</em> (foglio "Cultura 8.1").
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        colori_musei = {
            "Museo Egizio": "#2E86AB",
            "Museo Nazionale Cinema": "#F4511E",
            "Musei Reali": "#8a96a3",
            "La Venaria": "#F9A825",
        }

        fig3 = go.Figure()
        for museo, colore in colori_musei.items():
            serie = df_ingressi_musei[df_ingressi_musei["museo"] == museo].sort_values("anno")
            fig3.add_trace(go.Scatter(
                x=serie["anno"], y=serie["valore"], mode="lines", name=museo,
                line=dict(color=colore, width=2.2),
            ))
        fig3.update_layout(**plotly_layout(
            title=dict(text=wrap_title("Numero di ingressi annuali nei 5 complessi museali più visitati della città di Torino")),
            xaxis_title=None, yaxis_title=None,
            xaxis=dict(type="category"),
            height=460,
        ))
        st.plotly_chart(fig3, use_container_width=True)

st.write("")
st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

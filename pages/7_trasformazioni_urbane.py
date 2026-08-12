"""
7_trasformazioni_urbane.py — Sezione "Trasformazioni urbane"
Città Metropolitana di Torino
"""
import textwrap

import openpyxl
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from shared_rota import SHARED_CSS, render_header, render_sidebar_nav, section_header, kpi_card, plotly_layout

# ── Percorsi dataset ─────────────────────────────────────────────────────
# Modifica questi percorsi con quelli corretti sul tuo computer.
PATH_ATTIVITA_EDILIZIA = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\trasformazioni urbane\Trasformazioni Urbane (attività edilizia).xlsx"
PATH_MERCATO_IMMOBILIARE = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\trasformazioni urbane\Trasformazioni urbane (mercato immobiliare).xlsx"

st.set_page_config(
    page_title="Trasformazioni urbane — Rapporto Giorgio Rota",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown(SHARED_CSS, unsafe_allow_html=True)

render_sidebar_nav(active_key="trasformazioni_urbane")
render_header(subtitle="Trasformazioni urbane", detail="Rigenerazione urbana, edilizia, uso del suolo")

section_header("Area tematica 7 / 8", "Trasformazioni urbane")


def wrap_title(text: str, width: int = 70) -> str:
    """Spezza un titolo lungo su più righe con <br>, per evitare che Plotly
    lo tagli quando il grafico è stretto (es. due colonne affiancate)."""
    return "<br>".join(textwrap.wrap(text, width=width))


# ── Funzioni di caricamento dati ─────────────────────────────────────────
def load_prezzi_zone_torino(path: str) -> pd.DataFrame:
    """Foglio 'Trasformazioni urbane 7.8' — prezzi medi (€/mq) delle
    abitazioni in 3 zone di Torino (Zona via Roma, Vanchiglia, Zona via
    Porpora), per gli anni 2003, 2009, 2015, 2018 (anno, zona, valore)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Trasformazioni urbane 7.8"]

    # riga 5: anni nelle colonne B, D, F, H, J, K, L, M — servono solo
    # B=2003, F=2009, J=2015, M=2018 per replicare il grafico di riferimento
    colonne_anni = {"B": 2003, "F": 2009, "J": 2015, "M": 2018}
    zone_interesse = {
        "Zona via Roma": "Zona via Roma",
        "Vanchiglia ": "Vanchiglia",
        "Zona via Porpora": "Zona via Porpora",
    }

    records = []
    for row in ws.iter_rows(min_row=6, max_row=41):
        zona = row[0].value
        if zona not in zone_interesse:
            continue
        for col_lettera, anno in colonne_anni.items():
            val = ws[f"{col_lettera}{row[0].row}"].value
            if isinstance(val, (int, float)):
                records.append({"anno": anno, "zona": zone_interesse[zona], "valore": val})

    return pd.DataFrame(records).sort_values(["zona", "anno"]).reset_index(drop=True)


def load_prezzi_capoluoghi(path: str, città=("Torino", "Milano", "Roma", "Napoli")) -> pd.DataFrame:
    """Foglio 'Trasformazioni urbane 7.9', blocco 'Capoluogo' — prezzi medi
    (€/mq) delle abitazioni per le città indicate, 2011 e 2015-2021
    (anno, città, valore)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Trasformazioni urbane 7.9"]

    years = [c.value for c in ws[7]][1:10]  # colonne B:J del blocco "Capoluogo"

    records = []
    for row in ws.iter_rows(min_row=8, max_row=22, values_only=True):
        city = row[0]
        if city not in città:
            continue
        for year, val in zip(years, row[1:10]):
            if isinstance(year, (int, float)) and isinstance(val, (int, float)):
                records.append({"anno": int(year), "città": city, "valore": val})

    return pd.DataFrame(records).sort_values(["città", "anno"]).reset_index(drop=True)


def load_compravendite_capoluoghi(path: str, città=("Torino", "Milano", "Roma", "Napoli")) -> pd.DataFrame:
    """Foglio 'Trasformazioni urbane 7.13' — numero di compravendite di
    immobili residenziali per le città indicate, 2004-2021
    (anno, città, valore)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Trasformazioni urbane 7.13"]

    years = [c.value for c in ws[7]][1:]  # dalla colonna B in poi

    records = []
    for row in ws.iter_rows(min_row=8, max_row=22, values_only=True):
        city = row[0]
        if city not in città:
            continue
        for year, val in zip(years, row[1:]):
            if isinstance(year, (int, float)) and isinstance(val, (int, float)):
                records.append({"anno": int(year), "città": city, "valore": val})

    return pd.DataFrame(records).sort_values(["città", "anno"]).reset_index(drop=True)


# ── Caricamento dati (con cache) ─────────────────────────────────────────
@st.cache_data
def get_prezzi_zone_torino():
    return load_prezzi_zone_torino(PATH_ATTIVITA_EDILIZIA)


@st.cache_data
def get_prezzi_capoluoghi():
    return load_prezzi_capoluoghi(PATH_MERCATO_IMMOBILIARE)


@st.cache_data
def get_compravendite_capoluoghi():
    return load_compravendite_capoluoghi(PATH_MERCATO_IMMOBILIARE)


try:
    df_prezzi_zone = get_prezzi_zone_torino()
    df_prezzi_capoluoghi = get_prezzi_capoluoghi()
    df_compravendite = get_compravendite_capoluoghi()
    DATA_OK = True
except FileNotFoundError as e:
    DATA_OK = False
    st.error(
        f"Non trovo i file dati. Controlla i percorsi impostati in "
        f"PATH_ATTIVITA_EDILIZIA e PATH_MERCATO_IMMOBILIARE in cima a questo file. Dettaglio: {e}"
    )

# ── KPI di sintesi ──────────────────────────────────────────────────────
c1, c2, c3, c4 = st.columns(4)
if DATA_OK:
    torino_prezzi = df_prezzi_capoluoghi[df_prezzi_capoluoghi["città"] == "Torino"].sort_values("anno")
    prezzo_ultimo = torino_prezzi.iloc[-1]
    prezzo_primo = torino_prezzi.iloc[0]
    var_prezzo_pct = (prezzo_ultimo["valore"] - prezzo_primo["valore"]) / prezzo_primo["valore"] * 100

    torino_compravendite = df_compravendite[df_compravendite["città"] == "Torino"].sort_values("anno")
    compravendite_ultimo = torino_compravendite.iloc[-1]

    ultimo_anno_zone = df_prezzi_zone["anno"].max()
    zone_ultimo_anno = df_prezzi_zone[df_prezzi_zone["anno"] == ultimo_anno_zone].sort_values("valore", ascending=False)
    zona_top = zone_ultimo_anno.iloc[0]
else:
    prezzo_ultimo = prezzo_primo = var_prezzo_pct = compravendite_ultimo = zona_top = ultimo_anno_zone = None

with c1:
    kpi_card(
        "Prezzo medio abitazioni",
        f"{prezzo_ultimo['valore']:,.0f} €/mq".replace(",", ".") if DATA_OK else "—",
        f"Torino città, {int(prezzo_ultimo['anno']) if DATA_OK else '—'}",
        color="#2E86AB",
    )
with c2:
    kpi_card(
        "Variazione dal " + (f"{int(prezzo_primo['anno'])}" if DATA_OK else "—"),
        f"{var_prezzo_pct:+.1f}%".replace(".", ",") if DATA_OK else "—",
        "Torino, prezzo medio abitazioni",
        color="#F4511E",
    )
with c3:
    kpi_card(
        "Compravendite residenziali",
        f"{compravendite_ultimo['valore']:,.0f}".replace(",", ".") if DATA_OK else "—",
        f"Torino, {int(compravendite_ultimo['anno']) if DATA_OK else '—'}",
        color="#F4511E",
    )
with c4:
    kpi_card(
        "Zona più cara di Torino",
        zona_top["zona"] if DATA_OK else "—",
        f"{zona_top['valore']:,.0f} €/mq, {int(ultimo_anno_zone) if DATA_OK else '—'}".replace(",", ".") if DATA_OK else "",
        color="#00880D",
    )

st.write("")

# ── Sotto-sezioni tematiche ─────────────────────────────────────────────────
tab_torino, tab_confronto = st.tabs(["Torino: prezzi per zona", "Confronto con altre città"])

with tab_torino:
    st.markdown("""
    <div class="insight-box">
        Andamento differente nelle varie zone di Torino nei prezzi medi delle abitazioni: riduzione
        sostanziale in Zona via Porpora, incremento a Vanchiglia. Fonte:
        <em>Trasformazioni_Urbane_attività_edilizia</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        colori_zone = {
            "Zona via Roma": "#2E86AB",
            "Vanchiglia": "#F4511E",
            "Zona via Porpora": "#8a96a3",
        }

        fig = go.Figure()
        for zona, colore in colori_zone.items():
            serie = df_prezzi_zone[df_prezzi_zone["zona"] == zona].sort_values("anno")
            fig.add_trace(go.Bar(
                x=serie["anno"], y=serie["valore"], name=zona, marker_color=colore,
            ))
        fig.update_layout(**plotly_layout(
            title=dict(text=wrap_title("Prezzi medi (in euro al metro quadro) delle abitazioni in 3 zone di Torino")),
            xaxis_title=None, yaxis_title=None,
            xaxis=dict(type="category"),
            barmode="group",
            height=460,
        ))
        st.plotly_chart(fig, use_container_width=True)

with tab_confronto:
    st.markdown("""
    <div class="insight-box">
        Confronto di Torino con Milano, Roma e Napoli su prezzi medi delle abitazioni e numero di
        compravendite di immobili residenziali. Fonte: <em>Trasformazioni_urbane_mercato_immobiliare</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        colori_città = {"Milano": "#2E86AB", "Roma": "#F4511E", "Torino": "#8a96a3", "Napoli": "#F9A825"}
        col_prezzi, col_compravendite = st.columns(2)

        with col_prezzi:
            fig2 = go.Figure()
            for città, colore in colori_città.items():
                serie = df_prezzi_capoluoghi[df_prezzi_capoluoghi["città"] == città].sort_values("anno")
                fig2.add_trace(go.Scatter(
                    x=serie["anno"], y=serie["valore"], mode="lines", name=città,
                    line=dict(color=colore, width=2.2),
                ))
            fig2.update_layout(**plotly_layout(
                title=dict(text=wrap_title("Prezzi medi delle abitazioni (in euro al metro quadro) nelle quattro principali città italiane")),
                xaxis_title=None, yaxis_title=None,
                xaxis=dict(type="category"),
                height=460,
            ))
            st.plotly_chart(fig2, use_container_width=True)

        with col_compravendite:
            fig3 = go.Figure()
            for città, colore in colori_città.items():
                serie = df_compravendite[df_compravendite["città"] == città].sort_values("anno")
                fig3.add_trace(go.Scatter(
                    x=serie["anno"], y=serie["valore"], mode="lines", name=città,
                    line=dict(color=colore, width=2.2),
                ))
            fig3.update_layout(**plotly_layout(
                title=dict(text=wrap_title("Compravendita di immobili residenziali nelle principali città metropolitane")),
                xaxis_title=None, yaxis_title=None,
                xaxis=dict(type="category"),
                height=460,
            ))
            st.plotly_chart(fig3, use_container_width=True)

st.write("")
st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

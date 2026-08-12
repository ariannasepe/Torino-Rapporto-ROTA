"""
1_ambiente_e_sicurezza.py — Sezione "Ambiente e sicurezza"
Città Metropolitana di Torino
"""
import os
import textwrap

import openpyxl
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from shared_rota import SHARED_CSS, render_header, render_sidebar_nav, section_header, kpi_card, plotly_layout

# ── Percorsi dataset ─────────────────────────────────────────────────────
# Modifica questi percorsi con quelli corretti sul tuo computer.
PATH_INDICATORI_AMBIENTALI = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\ambiente e sicurezza\Ambiente (indicatori ambientali).xlsx"
PATH_SICUREZZA = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\ambiente e sicurezza\Sicurezza .xlsx"
PATH_ENERGIA = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\ambiente e sicurezza\Energie .xlsx"

st.set_page_config(
    page_title="Ambiente e sicurezza — Rapporto Giorgio Rota",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown(SHARED_CSS, unsafe_allow_html=True)

render_sidebar_nav(active_key="ambiente")
render_header(subtitle="Ambiente e sicurezza", detail="Aria, rifiuti, energia, sicurezza urbana")

section_header("Area tematica 1 / 8", "Ambiente e sicurezza")

PALETTE_CITTA = {
    "Torino": "#00880D",
    "Milano": "#2E86AB",
    "Bologna": "#F4511E",
    "Trieste": "#1f77b4",
    "Reggio C.": "#ff7f0e",
    "Venezia": "#7f7f7f",
    "Cagliari": "#bcbd22",
    "Firenze": "#4472C4",
}


def wrap_title(text: str, width: int = 70) -> str:
    """Spezza un titolo lungo su più righe con <br>, per evitare che Plotly
    lo tagli quando il grafico è stretto (es. due colonne affiancate)."""
    return "<br>".join(textwrap.wrap(text, width=width))


# ── Funzioni di caricamento dati ─────────────────────────────────────────
def load_verde_urbano_procapite(path_indicatori: str) -> pd.DataFrame:
    """Legge il foglio 'Ambiente 4.7 ' e restituisce i metri quadri di verde
    urbano per abitante, per città e anno (colonne H:M del foglio)."""
    wb = openpyxl.load_workbook(path_indicatori, data_only=True)
    ws = wb["Ambiente 4.7 "]

    years = [ws.cell(row=7, column=c).value for c in range(9, 14)]

    records = []
    for row in ws.iter_rows(min_row=8, max_row=22, values_only=True):
        city = row[7]  # colonna H = nome città per il blocco "mq per abitante"
        if not city:
            continue
        values = row[8:13]  # colonne I:M
        for year, val in zip(years, values):
            if isinstance(val, (int, float)):
                records.append({"città": city.strip(), "anno": year, "mq_per_abitante": val})

    return pd.DataFrame(records)


def load_verde_urbano_superficie_pct(path_indicatori: str) -> pd.DataFrame:
    """Legge la tabella '% Superficie comunale a verde urbano' (2021) più in
    basso nello stesso foglio 'Ambiente 4.7 '."""
    wb = openpyxl.load_workbook(path_indicatori, data_only=True)
    ws = wb["Ambiente 4.7 "]

    records = []
    for row in ws.iter_rows(min_row=29, max_row=36, values_only=True):
        city, pct = row[0], row[1]
        if city and isinstance(pct, (int, float)):
            records.append({"città": city.strip(), "pct_superficie_verde": pct})

    return pd.DataFrame(records)


def load_aria_rifiuti_torino(path_indicatori: str, anni=(2019, 2020, 2021)) -> pd.DataFrame:
    """Legge il foglio 'Ambiente 4.1' (organizzato in blocchi ripetuti per
    anno) e restituisce, per gli anni richiesti, NO2, PM10, il terzo
    indicatore (PM2,5 dal 2020 in poi; giorni di supero PM10 nel 2019 —
    incoerenza della fonte originale, mantenuta per fedeltà al dato) e i
    rifiuti urbani pro capite, per Torino."""
    wb = openpyxl.load_workbook(path_indicatori, data_only=True)
    ws = wb["Ambiente 4.1"]

    records = {}
    current_year = None
    for row in ws.iter_rows(min_row=1, max_row=305, values_only=True):
        first = row[0]
        if isinstance(first, (int, float)) and int(first) in anni and isinstance(row[1], str):
            current_year = int(first)
            continue
        if current_year is not None and isinstance(first, str) and first.strip() == "Torino":
            records[current_year] = {
                "anno": current_year,
                "NO2": row[1],
                "PM10": row[2],
                "PM2_5_o_giorni_supero": row[3],
                "rifiuti_procapite_kg": row[4],
                "raccolta_differenziata_pct": row[5],
            }
            current_year = None

    return pd.DataFrame(records.values()).sort_values("anno")


REATI_TORINO_COLONNE = {
    "Borseggi e scippi Torino città": 1,
    "Furti in appartamento Torino città": 3,
    "Furti di auto Torino città": 5,
    "Furti su auto in sosta Torino città": 7,
    "Rapine Torino città": 9,
    "Truffe e frodi informatiche Torino città": 11,
}


def load_reati_torino_nel_tempo(path_sicurezza: str) -> pd.DataFrame:
    """Legge il foglio 'Sicurezza 4.12' (Torino città vs resto città
    metropolitana) e restituisce, in formato long, l'andamento delle
    principali tipologie di reato nella sola Torino città."""
    wb = openpyxl.load_workbook(path_sicurezza, data_only=True)
    ws = wb["Sicurezza 4.12"]

    records = []
    for row in ws.iter_rows(min_row=8, max_row=44, values_only=True):
        year = row[0]
        if not isinstance(year, (int, str)):
            continue
        try:
            year_int = int(str(year).replace("*", ""))
        except ValueError:
            continue
        for categoria, col in REATI_TORINO_COLONNE.items():
            val = row[col]
            if isinstance(val, (int, float)):
                records.append({"anno": year_int, "categoria": categoria, "valore": val})

    return pd.DataFrame(records)


def load_confronto_reati_totali(path_sicurezza: str, città=("MILANO", "TORINO", "BOLOGNA")) -> pd.DataFrame:
    """Legge il foglio 'Sicurezza 4.13' (blocchi ripetuti per anno, reati
    ogni 100.000 abitanti) ed estrae il totale reati per le città richieste,
    dal 2004 al 2021."""
    wb = openpyxl.load_workbook(path_sicurezza, data_only=True)
    ws = wb["Sicurezza 4.13"]

    nomi_target = {c.upper() for c in città}

    records = []
    current_year = None
    for row in ws.iter_rows(min_row=1, max_row=348, values_only=True):
        first = row[0]
        # riga di intestazione blocco: prima cella è l'anno (talvolta con
        # note, es. '2008 **'), seconda cella è il nome della prima colonna reato
        if first is not None and isinstance(row[1], str) and row[1].strip() == "Borseggi":
            try:
                current_year = int(str(first).split()[0].replace("*", ""))
            except ValueError:
                current_year = None
            continue
        if current_year is not None and isinstance(first, str):
            city_name = first.strip().upper().replace("*", "")
            if city_name in nomi_target:
                # la colonna "Totale reati ***" è sempre l'ultima cella numerica popolata del blocco
                totale = next((v for v in reversed(row) if isinstance(v, (int, float))), None)
                if totale is not None:
                    records.append({
                        "anno": current_year,
                        "città": city_name.title(),
                        "totale_reati_100k": totale,
                    })

    return pd.DataFrame(records).sort_values(["città", "anno"])


def load_consumi_domestici_torino(path: str) -> pd.DataFrame:
    """Foglio 'Energie 4.16', blocco 'Consumi procapite (Kwh/ab)' — riga Torino.
    Il foglio ha due blocchi (consumi totali e consumi procapite) con la
    stessa struttura; cerchiamo la seconda occorrenza di 'Torino' (quella
    dopo l'intestazione del blocco procapite)."""
    raw = pd.read_excel(path, sheet_name="Energie 4.16", header=None)
    header_row = raw[raw[1] == "Consumi procapite (Kwh/ab)"].index[0]
    year_row = header_row + 1
    torino_row = raw[raw[0] == "Torino"].index
    torino_row = torino_row[torino_row > year_row][0]

    anni = raw.loc[year_row, 1:]
    valori = raw.loc[torino_row, 1:]
    df = pd.DataFrame({"anno": anni.values, "kwh_procapite": valori.values})
    df["anno"] = pd.to_numeric(df["anno"], errors="coerce")
    df["kwh_procapite"] = pd.to_numeric(df["kwh_procapite"], errors="coerce")
    return df.dropna().reset_index(drop=True)


@st.cache_data
def get_verde_urbano():
    return (
        load_verde_urbano_procapite(PATH_INDICATORI_AMBIENTALI),
        load_verde_urbano_superficie_pct(PATH_INDICATORI_AMBIENTALI),
    )


@st.cache_data
def get_aria_rifiuti_torino():
    return load_aria_rifiuti_torino(PATH_INDICATORI_AMBIENTALI)


@st.cache_data
def get_reati_torino():
    return load_reati_torino_nel_tempo(PATH_SICUREZZA)


@st.cache_data
def get_confronto_reati():
    return load_confronto_reati_totali(PATH_SICUREZZA)


@st.cache_data
def get_consumi_domestici():
    return load_consumi_domestici_torino(PATH_ENERGIA)


try:
    df_verde, df_verde_pct = get_verde_urbano()
    df_aria_rifiuti = get_aria_rifiuti_torino()
    df_reati_torino = get_reati_torino()
    df_confronto_reati = get_confronto_reati()
    df_consumi_domestici = get_consumi_domestici()
    DATA_OK = True
except FileNotFoundError as e:
    DATA_OK = False
    st.error(
        f"Non trovo i file dati. Controlla i percorsi impostati in "
        f"PATH_INDICATORI_AMBIENTALI, PATH_SICUREZZA e PATH_ENERGIA in cima a questo file. Dettaglio: {e}"
    )

# ── KPI di sintesi ──────────────────────────────────────────────────────
c1, c2, c3, c4 = st.columns(4)
if DATA_OK:
    ultimo_anno = df_aria_rifiuti["anno"].max()
    pm10_ultimo = df_aria_rifiuti.loc[df_aria_rifiuti["anno"] == ultimo_anno, "PM10"].iloc[0]
    racc_diff_ultimo = df_aria_rifiuti.loc[df_aria_rifiuti["anno"] == ultimo_anno, "raccolta_differenziata_pct"].iloc[0]

    ultimo_anno_reati = df_reati_torino["anno"].max()
    reati_torino_ultimo = df_confronto_reati.loc[
        (df_confronto_reati["città"] == "Torino") & (df_confronto_reati["anno"] == df_confronto_reati["anno"].max()),
        "totale_reati_100k",
    ]
    reati_torino_ultimo = reati_torino_ultimo.iloc[0] if not reati_torino_ultimo.empty else None

    consumi_ultimo = df_consumi_domestici.sort_values("anno").iloc[-1]
else:
    ultimo_anno = pm10_ultimo = racc_diff_ultimo = reati_torino_ultimo = None
    consumi_ultimo = None

with c1:
    kpi_card(
        "PM10 medio annuo",
        f"{pm10_ultimo:.1f} μg/m³" if pm10_ultimo is not None else "—",
        f"Torino città, {ultimo_anno if ultimo_anno else 'ultimo anno disponibile'}",
        color="#00880D",
    )
with c2:
    kpi_card(
        "Raccolta differenziata",
        f"{racc_diff_ultimo:.1f}%" if racc_diff_ultimo is not None else "—",
        "% su rifiuti prodotti",
        color="#2E86AB",
    )
with c3:
    kpi_card(
        "Consumi elettrici domestici",
        f"{consumi_ultimo['kwh_procapite']:,.0f} kWh/ab".replace(",", ".") if consumi_ultimo is not None else "—",
        f"Torino, {int(consumi_ultimo['anno']) if consumi_ultimo is not None else 'ultimo anno'}",
        color="#F4511E",
    )
with c4:
    kpi_card(
        "Reati totali (per 100.000 ab.)",
        f"{reati_torino_ultimo:,.0f}".replace(",", ".") if reati_torino_ultimo is not None else "—",
        "Torino, per 100.000 abitanti",
        color="#D81B60",
    )

st.write("")

# ── Sotto-sezioni tematiche ─────────────────────────────────────────────────
tab_aria, tab_sicurezza, tab_confronto = st.tabs([
    "Aria e rifiuti", "Sicurezza", "Confronto con altre città"
])

with tab_aria:
    st.markdown("""
    <div class="insight-box">
        Impatto del COVID-19. Fonte: <em>Ambiente_indicatori_ambientali</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        col_aria, col_rifiuti = st.columns(2)

        with col_aria:
            df_inquinanti = df_aria_rifiuti.melt(
                id_vars="anno",
                value_vars=["NO2", "PM10", "PM2_5_o_giorni_supero"],
                var_name="inquinante",
                value_name="valore",
            )
            etichette = {
                "NO2": "Biossido di azoto NO2<br>Media annuale (μg/m3)",
                "PM10": "Micropolveri sottili Pm10<br>Media annuale (μg/m3)",
                "PM2_5_o_giorni_supero": "Micropolveri sottili Pm2,5<br>Media annuale (μg/m3)",
            }
            df_inquinanti["inquinante"] = df_inquinanti["inquinante"].map(etichette)
            fig = px.bar(
                df_inquinanti,
                x="anno",
                y="valore",
                color="inquinante",
                barmode="group",
                title=wrap_title("Medie annuali delle concentrazioni di NO2, Pm10 e Pm2,5 tra il 2019 e il 2021 a Torino"),
                color_discrete_sequence=["#2E86AB", "#F4511E", "#B0B0B0"],
            )
            fig.update_layout(**plotly_layout(
                xaxis_title=None, yaxis_title=None, legend_title=None,
                xaxis=dict(dtick=1),
            ))
            st.plotly_chart(fig, use_container_width=True)

        with col_rifiuti:
            fig2 = px.bar(
                df_aria_rifiuti,
                x="anno",
                y="rifiuti_procapite_kg",
                title=wrap_title("Rifiuti urbani pro capite (kg/ab/anno) a Torino tra il 2019 e il 2021"),
                color_discrete_sequence=["#2E86AB"],
            )
            fig2.update_layout(**plotly_layout(
                xaxis_title=None, yaxis_title=None,
                xaxis=dict(dtick=1),
            ))
            st.plotly_chart(fig2, use_container_width=True)

with tab_sicurezza:
    st.markdown("""
    <div class="insight-box">
        Principali reati nel comune e nella città metropolitana di Torino (borseggi, furti,
        rapine, truffe informatiche). Fonte: <em>Sicurezza</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        col_torino, col_confronto = st.columns(2)

        with col_torino:
            fig3 = px.line(
                df_reati_torino,
                x="anno",
                y="valore",
                color="categoria",
                title=wrap_title("Andamento nei decenni del numero di principali reati (Torino)"),
                markers=False,
            )
            fig3.update_layout(**plotly_layout(
                xaxis_title=None, yaxis_title=None, legend_title=None,
            ))
            st.plotly_chart(fig3, use_container_width=True)

        with col_confronto:
            fig4 = px.line(
                df_confronto_reati,
                x="anno",
                y="totale_reati_100k",
                color="città",
                title=wrap_title("Andamento nel numero totale di reati nelle tre città italiane per numero di reati commessi"),
                color_discrete_map={"Milano": "#1f77b4", "Torino": "#F4511E", "Bologna": "#7f7f7f"},
            )
            fig4.update_layout(**plotly_layout(
                xaxis_title=None, yaxis_title=None, legend_title=None,
            ))
            st.plotly_chart(fig4, use_container_width=True)

with tab_confronto:
    st.markdown("""
    <div class="insight-box">
        Confronto di Torino con le altre città metropolitane italiane sugli indicatori ambientali
        disponibili (aria, rifiuti, energia, verde urbano).
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        cities_verde = ["Trieste", "Reggio C.", "Venezia", "Cagliari", "Firenze", "Torino"]
        df_verde_plot = df_verde[df_verde["città"].isin(cities_verde)]

        fig5 = px.line(
            df_verde_plot,
            x="anno",
            y="mq_per_abitante",
            color="città",
            title=wrap_title("Metri quadri per abitante di verde urbano: prime sei città in Italia"),
            color_discrete_map=PALETTE_CITTA,
        )
        fig5.update_layout(**plotly_layout(
            xaxis_title=None, yaxis_title=None, legend_title=None,
            xaxis=dict(dtick=2),
        ))

        col_chart, col_insight = st.columns([2, 1])
        with col_chart:
            st.plotly_chart(fig5, use_container_width=True)

        with col_insight:
            rank_procapite = (
                df_verde[df_verde["anno"] == df_verde["anno"].max()]
                .sort_values("mq_per_abitante", ascending=False)
                .reset_index(drop=True)
            )
            posto_torino = rank_procapite.index[rank_procapite["città"] == "Torino"].tolist()
            posto_torino = posto_torino[0] + 1 if posto_torino else None

            rank_pct = df_verde_pct.sort_values("pct_superficie_verde", ascending=False).reset_index(drop=True)
            posto_torino_pct = rank_pct.index[rank_pct["città"] == "Torino"].tolist()
            posto_torino_pct = posto_torino_pct[0] + 1 if posto_torino_pct else None

            st.markdown(f"""
            <div class="insight-box">
                <ul>
                    <li>Torino si posiziona {posto_torino}ª tra le città metropolitane per metri
                    quadri pro capite di verde urbano</li>
                    <li>Tuttavia, è la {posto_torino_pct}ª città per superficie % comunale adibita
                    a verde urbano</li>
                </ul>
            </div>
            """, unsafe_allow_html=True)

st.write("")
st.markdown('<div class="divider"></div>', unsafe_allow_html=True)
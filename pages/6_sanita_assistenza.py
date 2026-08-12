"""
6_sanita_assistenza.py — Sezione "Sanità ed assistenza"
Città Metropolitana di Torino
"""
import textwrap

import openpyxl
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import xlrd

from shared_rota import SHARED_CSS, render_header, render_sidebar_nav, section_header, kpi_card, plotly_layout

# ── Percorsi dataset ─────────────────────────────────────────────────────
# Modifica questi percorsi con quelli corretti sul tuo computer.
PATH_SISTEMA_SANITARIO = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\sanita ed assistenza\Sanità (sistema sanitario).xlsx"
PATH_ASSISTENZA_SOCIALE = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\sanita ed assistenza\Sanità (assistenza sociale).xls"

st.set_page_config(
    page_title="Sanità ed assistenza — Rapporto Giorgio Rota",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown(SHARED_CSS, unsafe_allow_html=True)

render_sidebar_nav(active_key="sanita_assistenza")
render_header(subtitle="Sanità ed assistenza", detail="Strutture sanitarie, assistenza agli anziani, indicatori di salute")

section_header("Area tematica 6 / 8", "Sanità ed assistenza")


def wrap_title(text: str, width: int = 70) -> str:
    """Spezza un titolo lungo su più righe con <br>, per evitare che Plotly
    lo tagli quando il grafico è stretto (es. due colonne affiancate)."""
    return "<br>".join(textwrap.wrap(text, width=width))


# ── Funzioni di caricamento dati ─────────────────────────────────────────
def load_posti_letto(path: str) -> pd.DataFrame:
    """Foglio 'Sanità 6.1', blocco 'Posti letto ordinari ogni 10.000 ab.' —
    serie storica per Torino e per l'Italia (anno, città, valore)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Sanità 6.1"]

    years = [c.value for c in ws[8]][1:]  # riga 8: anni, da colonna B in poi

    records = []
    for row in ws.iter_rows(min_row=9, max_row=24, values_only=True):
        city = row[0]
        if city not in ("Torino", "Italia"):
            continue
        for year, val in zip(years, row[1:]):
            if isinstance(year, (int, float)) and isinstance(val, (int, float)):
                records.append({"anno": int(year), "città": city, "valore": val})

    return pd.DataFrame(records).sort_values(["città", "anno"]).reset_index(drop=True)


def load_speranza_vita(path: str) -> pd.DataFrame:
    """Foglio 'Sanità 6.3' (blocchi 'Maschi' e 'Femmine') — serie storica
    della speranza di vita a Torino, per sesso (anno, sesso, valore)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Sanità 6.3"]

    records = []
    sesso_corrente = None
    years = None
    for row in ws.iter_rows(min_row=1, max_row=45, values_only=True):
        first, second = row[0], row[1]
        if first is None and second in ("Maschi", "Femmine"):
            sesso_corrente = second
            continue
        if first is None and isinstance(second, (int, float)):
            years = row[1:]
            continue
        if sesso_corrente is not None and years is not None and first == "Torino":
            for year, val in zip(years, row[1:]):
                if isinstance(year, (int, float)) and isinstance(val, (int, float)):
                    records.append({"anno": int(year), "sesso": sesso_corrente, "valore": val})

    return pd.DataFrame(records).sort_values(["sesso", "anno"]).reset_index(drop=True)


def load_interventi_sostegno_reddito(path: str) -> pd.DataFrame:
    """Foglio 'Assistenza 6.7' (file .xls legacy), riga aggregata
    'TOT Torino' — numero di assistiti ogni 1.000 residenti della stessa
    categoria (Minorenni, Adulti, Anziani, Stranieri), per anno."""
    wb = xlrd.open_workbook(path)
    ws = wb.sheet_by_name("Assistenza 6.7")

    riga_anni = ws.row_values(6)       # riga 7 (1-based): anni, ripetuti ogni 5 colonne
    riga_categorie = ws.row_values(7)  # riga 8 (1-based): Minorenni/Adulti/Anziani/Stranieri
    riga_tot = None
    for i in range(ws.nrows):
        if ws.row_values(i)[0] == "TOT Torino":
            riga_tot = ws.row_values(i)
            break

    records = []
    anno_corrente = None
    for anno, categoria, val in zip(riga_anni, riga_categorie, riga_tot):
        if isinstance(anno, float) and anno:
            anno_corrente = int(anno)
        if anno_corrente is not None and categoria in ("Minorenni", "Adulti", "Anziani", "Stranieri"):
            if isinstance(val, float):
                records.append({"anno": anno_corrente, "categoria": categoria, "valore": val})

    return pd.DataFrame(records).sort_values(["categoria", "anno"]).reset_index(drop=True)


# ── Caricamento dati (con cache) ─────────────────────────────────────────
@st.cache_data
def get_posti_letto():
    return load_posti_letto(PATH_SISTEMA_SANITARIO)


@st.cache_data
def get_speranza_vita():
    return load_speranza_vita(PATH_SISTEMA_SANITARIO)


@st.cache_data
def get_interventi_sostegno_reddito():
    return load_interventi_sostegno_reddito(PATH_ASSISTENZA_SOCIALE)


try:
    df_posti_letto = get_posti_letto()
    df_speranza_vita = get_speranza_vita()
    df_interventi = get_interventi_sostegno_reddito()
    DATA_OK = True
except FileNotFoundError as e:
    DATA_OK = False
    st.error(
        f"Non trovo i file dati. Controlla i percorsi impostati in "
        f"PATH_SISTEMA_SANITARIO e PATH_ASSISTENZA_SOCIALE in cima a questo file. Dettaglio: {e}"
    )

# ── KPI di sintesi ──────────────────────────────────────────────────────
c1, c2, c3, c4 = st.columns(4)
if DATA_OK:
    torino_posti = df_posti_letto[df_posti_letto["città"] == "Torino"].sort_values("anno")
    posti_ultimo = torino_posti.iloc[-1]
    posti_primo = torino_posti.iloc[0]
    var_posti_pct = (posti_ultimo["valore"] - posti_primo["valore"]) / posti_primo["valore"] * 100

    femmine = df_speranza_vita[df_speranza_vita["sesso"] == "Femmine"].sort_values("anno").iloc[-1]
    maschi = df_speranza_vita[df_speranza_vita["sesso"] == "Maschi"].sort_values("anno").iloc[-1]

    tot_per_anno = df_interventi.groupby("anno")["valore"].sum()
    anno_picco_interventi = tot_per_anno.idxmax()
    ultimo_anno_interventi = df_interventi["anno"].max()
    tot_ultimo_interventi = tot_per_anno.loc[ultimo_anno_interventi]
else:
    posti_ultimo = posti_primo = var_posti_pct = femmine = maschi = None
    anno_picco_interventi = ultimo_anno_interventi = tot_ultimo_interventi = None

with c1:
    kpi_card(
        "Posti letto ordinari",
        f"{posti_ultimo['valore']:.1f}".replace(".", ",") if DATA_OK else "—",
        f"Ogni 10.000 ab., Torino {int(posti_ultimo['anno']) if DATA_OK else '—'}",
        color="#2E86AB",
    )
with c2:
    kpi_card(
        "Variazione dal " + (f"{int(posti_primo['anno'])}" if DATA_OK else "—"),
        f"{var_posti_pct:+.1f}%".replace(".", ",") if DATA_OK else "—",
        f"Torino, posti letto ordinari",
        color="#F4511E",
    )
with c3:
    kpi_card(
        "Speranza di vita",
        f"{maschi['valore']:.1f} / {femmine['valore']:.1f}".replace(".", ",") if DATA_OK else "—",
        f"Anni, Torino {int(maschi['anno']) if DATA_OK else '—'} (M / F)",
        color="#F4511E",
    )
with c4:
    kpi_card(
        "Interventi sostegno al reddito",
        f"{tot_ultimo_interventi:.1f}".replace(".", ",") if DATA_OK else "—",
        f"Ogni 1.000 residenti, Torino {int(ultimo_anno_interventi) if DATA_OK else '—'} "
        f"(picco nel {int(anno_picco_interventi) if DATA_OK else '—'})",
        color="#00880D",
    )

st.write("")

# ── Sotto-sezioni tematiche ─────────────────────────────────────────────────
tab_sistema, tab_assistenza = st.tabs(["Sistema sanitario", "Assistenza sociale"])

with tab_sistema:
    st.markdown("""
    <div class="insight-box">
        Decremento nel numero di posti letto a Torino nel corso dei decenni, tendenza registrata
        anche a livello nazionale. Incremento nella speranza di vita, con una battuta d'arresto
        legata alla pandemia. Fonte: <em>Sanità_sistema_sanitario</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        col_posti, col_vita = st.columns(2)

        with col_posti:
            torino = df_posti_letto[df_posti_letto["città"] == "Torino"].sort_values("anno")
            italia = df_posti_letto[df_posti_letto["città"] == "Italia"].sort_values("anno")

            fig = go.Figure()
            fig.add_trace(go.Bar(
                x=torino["anno"], y=torino["valore"], name="Torino", marker_color="#2E86AB",
            ))
            fig.add_trace(go.Scatter(
                x=italia["anno"], y=italia["valore"], mode="lines", name="Italia",
                line=dict(color="#F4511E", width=2.2),
            ))
            fig.update_layout(**plotly_layout(
                title=dict(text=wrap_title("Posti letto ordinari ogni 10.000 abitanti a Torino, comparati con la media italiana")),
                xaxis_title=None, yaxis_title=None,
                xaxis=dict(type="category"),
                height=460,
            ))
            st.plotly_chart(fig, use_container_width=True)

        with col_vita:
            maschi_serie = df_speranza_vita[df_speranza_vita["sesso"] == "Maschi"].sort_values("anno")
            femmine_serie = df_speranza_vita[df_speranza_vita["sesso"] == "Femmine"].sort_values("anno")

            fig2 = go.Figure()
            fig2.add_trace(go.Scatter(
                x=maschi_serie["anno"], y=maschi_serie["valore"], mode="lines", name="Maschi",
                line=dict(color="#2E86AB", width=2.2),
            ))
            fig2.add_trace(go.Scatter(
                x=femmine_serie["anno"], y=femmine_serie["valore"], mode="lines", name="Femmine",
                line=dict(color="#F4511E", width=2.2),
            ))
            fig2.update_layout(**plotly_layout(
                title=dict(text=wrap_title("Speranza di vita a Torino nel corso dei decenni")),
                xaxis_title=None, yaxis_title=None,
                height=460,
            ))
            st.plotly_chart(fig2, use_container_width=True)

with tab_assistenza:
    st.markdown("""
    <div class="insight-box">
        Decremento sostanziale nel numero di interventi di sostegno al reddito erogati dai servizi
        sociali della Città di Torino, con picco raggiunto nel 2017 e diminuzione graduale negli
        anni successivi. Fonte: <em>Sanità_assistenza_sociale</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        colori_categorie = {
            "Minorenni": "#2E86AB",
            "Adulti": "#F4511E",
            "Anziani": "#8a96a3",
            "Stranieri": "#F9A825",
        }

        fig3 = go.Figure()
        for categoria, colore in colori_categorie.items():
            serie = df_interventi[df_interventi["categoria"] == categoria].sort_values("anno")
            fig3.add_trace(go.Scatter(
                x=serie["anno"], y=serie["valore"], mode="lines", name=categoria,
                line=dict(color=colore, width=2.2),
            ))
        fig3.update_layout(**plotly_layout(
            title=dict(text=wrap_title(
                "Numero di interventi di sostegno al reddito erogati dai servizi sociali "
                "(ogni 1.000 residenti della stessa categoria) nella città di Torino"
            )),
            xaxis_title=None, yaxis_title=None,
            xaxis=dict(type="category"),
            height=460,
        ))
        st.plotly_chart(fig3, use_container_width=True)

st.write("")
st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

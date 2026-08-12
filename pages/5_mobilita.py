"""
5_mobilita.py — Sezione "Mobilità"
Città Metropolitana di Torino
"""
import textwrap

import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

from shared_rota import SHARED_CSS, render_header, render_sidebar_nav, section_header, kpi_card, plotly_layout

# ── Percorsi dataset ─────────────────────────────────────────────────────
# Modifica questi percorsi con quelli corretti sul tuo computer.
PATH_TRAFFICO_URBANO = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\mobilita\Mobilità (traffico urbano).xlsx"
PATH_TRASPORTO_PUBBLICO = r"C:\Users\ary20\OneDrive\Desktop\SBL\Torino rapporto ROTA\data\mobilita\Mobilità (transporto pubblico).xlsx"

st.set_page_config(
    page_title="Mobilità — Rapporto Giorgio Rota",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown(SHARED_CSS, unsafe_allow_html=True)

render_sidebar_nav(active_key="mobilita")
render_header(subtitle="Mobilità", detail="Trasporto pubblico, mobilità sostenibile, traffico e infrastrutture")

section_header("Area tematica 5 / 8", "Mobilità")


def wrap_title(text: str, width: int = 70) -> str:
    """Spezza un titolo lungo su più righe con <br>, per evitare che Plotly
    lo tagli quando il grafico è stretto (es. due colonne affiancate)."""
    return "<br>".join(textwrap.wrap(text, width=width))


# ── Funzioni di caricamento dati ─────────────────────────────────────────
def load_tassi_motorizzazione(path: str) -> pd.DataFrame:
    """Foglio 'Mobilità 5.4' — autovetture ogni 1.000 abitanti, per città
    (Italia*, Roma, Napoli, Torino, Milano)."""
    df = pd.read_excel(path, sheet_name="Mobilità 5.4", header=6)
    df = df.rename(columns={df.columns[0]: "città"})
    new_cols = {}
    for c in df.columns:
        if c == "città":
            continue
        new_cols[c] = int(str(c).replace("*", "").strip())
    df = df.rename(columns=new_cols)

    citta_interesse = ["Italia*", "Roma", "Napoli", "Torino", "Milano"]
    df_sel = df[df["città"].isin(citta_interesse)]
    long = df_sel.melt(id_vars="città", var_name="anno", value_name="valore")
    long["valore"] = pd.to_numeric(long["valore"], errors="coerce")
    return long.dropna(subset=["valore"]).sort_values(["città", "anno"]).reset_index(drop=True)


def load_passeggeri_tpl(path: str) -> pd.DataFrame:
    """Foglio 'Mobilità 5.14' — passeggeri sui mezzi pubblici urbani a Torino
    (autobus/tram e metro)."""
    df = pd.read_excel(path, sheet_name="Mobilità 5.14", header=5)
    df.columns = ["anno", "autobus_tram", "metro", "tot"]
    # Il file sorgente ha un doppio '1992' (probabile refuso, il secondo è il
    # 1993 mancante nella serie) e un'etichetta '2013*' per il cambio di
    # metodo di conteggio GTT: entrambi vengono normalizzati mantenendo
    # l'ordine cronologico corretto.
    df["anno"] = df["anno"].astype(str).str.replace("*", "", regex=False)
    df["anno"] = pd.to_numeric(df["anno"], errors="coerce")
    df = df.dropna(subset=["anno"]).reset_index(drop=True)
    dup_1992 = df.index[df["anno"] == 1992].tolist()
    if len(dup_1992) == 2:
        df.loc[dup_1992[1], "anno"] = 1993
    for col in ["autobus_tram", "metro"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    df["anno"] = df["anno"].astype(int)
    return df


@st.cache_data
def get_tassi_motorizzazione():
    return load_tassi_motorizzazione(PATH_TRAFFICO_URBANO)


@st.cache_data
def get_passeggeri_tpl():
    return load_passeggeri_tpl(PATH_TRASPORTO_PUBBLICO)


try:
    df_moto = get_tassi_motorizzazione()
    df_tpl = get_passeggeri_tpl()
    DATA_OK = True
except FileNotFoundError as e:
    DATA_OK = False
    st.error(
        f"Non trovo i file dati. Controlla i percorsi impostati in "
        f"PATH_TRAFFICO_URBANO e PATH_TRASPORTO_PUBBLICO in cima a questo file. Dettaglio: {e}"
    )

# ── KPI di sintesi ──────────────────────────────────────────────────────
c1, c2, c3, c4 = st.columns(4)
if DATA_OK:
    torino_moto = df_moto[df_moto["città"] == "Torino"].sort_values("anno")
    moto_ultimo = torino_moto.iloc[-1]
    moto_primo = torino_moto.iloc[0]
    var_moto_pct = (moto_ultimo["valore"] - moto_primo["valore"]) / moto_primo["valore"] * 100

    tpl_ultimo = df_tpl.sort_values("anno").iloc[-1]
    tpl_picco = df_tpl.loc[df_tpl["tot"].idxmax()]
else:
    torino_moto = moto_ultimo = moto_primo = var_moto_pct = tpl_ultimo = tpl_picco = None

with c1:
    kpi_card(
        "Tasso di motorizzazione",
        f"{moto_ultimo['valore']:,.0f}".replace(",", ".") if DATA_OK else "—",
        f"Autovetture/1.000 ab., Torino {int(moto_ultimo['anno']) if DATA_OK else '—'}",
        color="#2E86AB",
    )
with c2:
    kpi_card(
        "Variazione dal 2000", f"{var_moto_pct:+.1f}%".replace(".", ",") if DATA_OK else "—",
        f"Torino, {int(moto_primo['anno']) if DATA_OK else '—'}–{int(moto_ultimo['anno']) if DATA_OK else '—'}",
        color="#F4511E",
    )
with c3:
    kpi_card(
        "Passeggeri mezzi pubblici", f"{tpl_ultimo['tot']:,.1f} mln".replace(",", ".") if DATA_OK else "—",
        f"Torino, {int(tpl_ultimo['anno']) if DATA_OK else '—'}", color="#F4511E",
    )
with c4:
    kpi_card(
        "Picco storico passeggeri", f"{tpl_picco['tot']:,.1f} mln".replace(",", ".") if DATA_OK else "—",
        f"Raggiunto nel {int(tpl_picco['anno']) if DATA_OK else '—'}", color="#00880D",
    )

st.write("")

# ── Sotto-sezioni tematiche ─────────────────────────────────────────────────
tab_traffico, tab_pubblico = st.tabs(["Trasporto urbano", "Trasporto pubblico"])

with tab_traffico:
    st.markdown("""
    <div class="insight-box">
        Diminuzione del tasso di motorizzazione a Torino, Napoli e Milano negli ultimi anni,
        a fronte di un lieve aumento a Roma e a livello nazionale. Fonte:
        <em>Mobilità_traffico_urbano</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        italia = df_moto[df_moto["città"] == "Italia*"].sort_values("anno")
        colori_linee = {"Roma": "#2E86AB", "Napoli": "#F4511E", "Torino": "#8a96a3", "Milano": "#F9A825"}

        fig = make_subplots(specs=[[{"secondary_y": True}]])
        fig.add_trace(go.Bar(
            x=italia["anno"], y=italia["valore"], name="Italia*", marker_color="#c9dbe6",
        ), secondary_y=False)
        for città, colore in colori_linee.items():
            serie = df_moto[df_moto["città"] == città].sort_values("anno")
            fig.add_trace(go.Scatter(
                x=serie["anno"], y=serie["valore"], mode="lines", name=città,
                line=dict(color=colore, width=2.2),
            ), secondary_y=True)

        fig.update_layout(**plotly_layout(
            title=dict(text=wrap_title("Numero di autovetture ogni 1.000 abitanti nelle principali città italiane")),
            xaxis_title=None, height=460,
        ))
        fig.update_yaxes(title_text=None, secondary_y=False)
        fig.update_yaxes(title_text=None, secondary_y=True, showgrid=False)
        st.plotly_chart(fig, use_container_width=True)

with tab_pubblico:
    st.markdown(f"""
    <div class="insight-box">
        Incremento nei milioni di passeggeri sui mezzi pubblici a Torino tra il 2009 e il 2019
        (picco nel {int(tpl_picco['anno']) if DATA_OK else 2019}), seguito da un netto decremento
        nel 2020 e nel 2021 a causa della pandemia. Fonte: <em>Mobilità_trasporto_pubblico</em>.
    </div>
    """, unsafe_allow_html=True)

    if DATA_OK:
        fig2 = go.Figure()
        fig2.add_trace(go.Bar(
            x=df_tpl["anno"], y=df_tpl["autobus_tram"], name="Autobus e tram", marker_color="#2E86AB",
        ))
        fig2.add_trace(go.Bar(
            x=df_tpl["anno"], y=df_tpl["metro"], name="Metro", marker_color="#F4511E",
        ))
        fig2.update_layout(**plotly_layout(
            title=dict(text=wrap_title("Passeggeri sui mezzi pubblici urbani a Torino")),
            xaxis_title=None, yaxis_title=None,
            barmode="stack",
            xaxis=dict(type="category"),
            height=460,
        ))
        st.plotly_chart(fig2, use_container_width=True)

st.write("")
st.markdown('<div class="divider"></div>', unsafe_allow_html=True)
st.markdown("""
<div class="insight-box">
    <strong>Dataset di riferimento:</strong> Mobilità_traffico_urbano (foglio "Mobilità 5.4") ·
    Mobilità_trasporto_pubblico (foglio "Mobilità 5.14").
</div>
""", unsafe_allow_html=True)
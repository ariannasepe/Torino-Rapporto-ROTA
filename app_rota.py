"""
app_rota.py — Homepage della dashboard "Rapporto Giorgio Rota"
Città Metropolitana di Torino
"""
import streamlit as st
from shared_rota import SHARED_CSS, render_header, render_sidebar_nav, section_header, SECTIONS

st.set_page_config(
    page_title="Torino Rapporto ROTA",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown(SHARED_CSS, unsafe_allow_html=True)

render_sidebar_nav()
render_header(
    subtitle="Strumento esplorativo per l'analisi del caso studio",
    detail="8 aree tematiche · Indicatori · Rappresentazioni grafiche",
)

section_header("Panoramica", "Le 8 aree tematiche del Rapporto + Mappa interattiva")

st.markdown("""
<div class="insight-box">
    Questa dashboard consente di navigare il dataset completo del Rapporto Rota,
    filtrare le osservazioni per variabili chiave e ottenere indicatori e rappresentazioni
    grafiche in forma dinamica e accessibile. Seleziona un'area tematica per
    iniziare l'esplorazione.
</div>
""", unsafe_allow_html=True)

st.write("")

# Griglia di card per le 8 aree, in 2 righe da 4
cols_per_row = 4
for row_start in range(0, len(SECTIONS), cols_per_row):
    cols = st.columns(cols_per_row)
    for col, s in zip(cols, SECTIONS[row_start:row_start + cols_per_row]):
        with col:
            st.markdown(f"""
            <div class="kpi-card" style="min-height:150px;display:flex;flex-direction:column;justify-content:center;align-items:center;text-align:center;gap:0.4rem;">
                <div style="font-weight:700;color:#1c3448;font-size:0.9rem;">{s['label']}</div>
            </div>
            """, unsafe_allow_html=True)
            st.page_link(s["file"], label="Apri sezione →", use_container_width=True)

st.write("")
st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

with st.expander("Nota metodologica"):
    st.markdown("""
**Fonti dei dati:** Rapporto Giorgio Rota; ISTAT; Geoportale
Piemonte e Geoportale del Comune di Torino (confini delle microzone censuarie
OICT); 
 
**Copertura geografica:** Abbiamo sezioni relative alla città di Torino e altre sezioni relative alle città metropolitane
(es. Mobilità, Cultura).
 
**Corrispondenza tra nomenclature:** Nella sezione "Trasformazioni Urbane",
i nomi di zona usati nel dataset dei prezzi immobiliari non coincidono sempre
con la denominazione ufficiale delle microzone censuarie OICT: la
corrispondenza tra le due nomenclature è stata ricostruita per prossimità
geografica.
 
**Periodo di riferimento:** Varia per area tematica; gli anni
2020-2021 vanno letti tenendo conto dell'impatto della pandemia da Covid-19
sugli indicatori (es. spettacoli, mobilità).
    """)

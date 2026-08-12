import streamlit as st
import streamlit.components.v1 as components
from pathlib import Path
from shared_rota import SHARED_CSS, render_header, render_sidebar_nav, section_header

st.set_page_config(page_title="Mappa interattiva — Rapporto Giorgio Rota", layout="wide")
st.markdown(SHARED_CSS, unsafe_allow_html=True)

render_sidebar_nav(active_key="mappa")
render_header(subtitle="Mappa interattiva", detail="Focus sugli 8 layers della dashboard")
section_header("Mappa", "Mappa interattiva")

# --- Mappa Leaflet multilivello (8 layer tematici) ---
# Il file caricato qui è la versione "embedded": i geojson sono già
# incorporati nell'HTML (vedi build_embedded_map.py), quindi non serve
# nessun file .geojson separato accanto a questa pagina — solo l'HTML.
MAPPA_HTML_PATH = Path(__file__).parent / "mappa_rapporto_rota_embedded.html"

if MAPPA_HTML_PATH.exists():
    html_mappa = MAPPA_HTML_PATH.read_text(encoding="utf-8")
    components.html(html_mappa, height=750, scrolling=False)
else:
    st.warning(
        f"File mappa non trovato: {MAPPA_HTML_PATH.name}. "
        "Genera la versione embedded con build_embedded_map.py e mettila "
        "nella stessa cartella di questa pagina."
    )

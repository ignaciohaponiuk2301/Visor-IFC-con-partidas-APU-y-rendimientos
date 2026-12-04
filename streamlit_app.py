from __future__ import annotations

import threading
from http.server import ThreadingHTTPServer
from urllib.error import URLError
from urllib.request import urlopen

import streamlit as st
import streamlit.components.v1 as components

from server import Handler, IFC_FILE, PORT, XLSX_FILE


@st.cache_resource
def ensure_ifc_api() -> ThreadingHTTPServer | None:
    try:
        with urlopen(f"http://127.0.0.1:{PORT}/api/health", timeout=1) as response:
            if response.status == 200:
                return None
    except (URLError, TimeoutError):
        pass

    api_server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    thread = threading.Thread(
        target=api_server.serve_forever,
        name="ifc-api-server",
        daemon=True,
    )
    thread.start()
    return api_server


st.set_page_config(
    page_title="Visor IFC · Partidas y materiales",
    layout="wide",
)

if not IFC_FILE.is_file() or not XLSX_FILE.is_file():
    st.error("No se encontraron el archivo IFC y el itemizado Excel junto a la aplicación.")
    st.stop()

try:
    ensure_ifc_api()
except OSError as error:
    st.error(f"No se pudo iniciar la API del visor en el puerto {PORT}: {error}")
    st.stop()

st.title("Visor IFC · Partidas y materiales")
st.caption("Selecciona una partida o un elemento para consultar sus asociaciones y materiales.")
components.iframe(f"http://127.0.0.1:{PORT}/", height=900, scrolling=True)

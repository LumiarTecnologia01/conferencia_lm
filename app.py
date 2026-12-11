"""Conferência de Listas de Materiais — ponto de entrada.

Executar:  streamlit run app.py
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import streamlit as st  # noqa: E402

from core.config import APP_NOME, APP_VERSAO  # noqa: E402
from ui import (pagina_aderencia, pagina_conferencia, pagina_config, pagina_historico,  # noqa: E402
                pagina_inicio, pagina_insumos, pagina_padroes)
from ui.componentes import aplicar_estilo, banco  # noqa: E402
from ui.navegacao import PAGINAS  # noqa: E402

ASSETS = Path(__file__).resolve().parent / "assets"
st.set_page_config(page_title=APP_NOME, page_icon=str(ASSETS / "icone.png"), layout="wide",
                   initial_sidebar_state="expanded")
aplicar_estilo()
banco()

PAGINAS.update({
    "inicio": st.Page(pagina_inicio.render, title="Painel", icon=":material/dashboard:", default=True),
    "conferencia": st.Page(pagina_conferencia.render, title="Nova Conferência", icon=":material/fact_check:",
                           url_path="conferencia"),
    "historico": st.Page(pagina_historico.render, title="Histórico", icon=":material/history:", url_path="historico"),
    "aderencia": st.Page(pagina_aderencia.render, title="Aderência Multiprojeto", icon=":material/grid_on:",
                         url_path="aderencia"),
    "padroes": st.Page(pagina_padroes.render, title="Listas Padrão", icon=":material/library_books:", url_path="padroes"),
    "insumos": st.Page(pagina_insumos.render, title="Insumos", icon=":material/inventory_2:", url_path="insumos"),
    "config": st.Page(pagina_config.render, title="Configurações", icon=":material/settings:", url_path="configuracoes"),
})

nav = st.navigation({
    "": [PAGINAS["inicio"]],
    "Conferência": [PAGINAS["conferencia"], PAGINAS["historico"], PAGINAS["aderencia"]],
    "Cadastros": [PAGINAS["padroes"], PAGINAS["insumos"], PAGINAS["config"]],
})

st.logo(str(ASSETS / "logo@2x.png"), size="large", icon_image=str(ASSETS / "icone.png"))

nav.run()

with st.sidebar:
    st.markdown(f'<div class="clm-side-rodape"><b>{APP_NOME}</b><br>Engenharia · versão {APP_VERSAO}<br>'
                'Sistema local · dados em <code>data/</code></div>', unsafe_allow_html=True)

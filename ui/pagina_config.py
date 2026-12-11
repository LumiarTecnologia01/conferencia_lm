"""Tela: Configurações (parâmetros, unidades equivalentes, backup)."""
from __future__ import annotations

from datetime import datetime

import pandas as pd
import streamlit as st

from core.config import BASE_DIR, DB_PATH, UNIDADES_PADRAO

from .componentes import banco, cabecalho


def render() -> None:
    db = banco()
    cabecalho("Configurações", secao="Cadastros", subtitulo="Critérios de comparação, tabela de unidades equivalentes e cópia de segurança do banco.")
    par = db.parametros()
    t1, t2, t3 = st.tabs(["Parâmetros", "Unidades equivalentes", "Banco de dados"])
    with t1:
        with st.form("f_par"):
            c1, c2 = st.columns(2)
            empresa = c1.text_input("Nome exibido nos relatórios", par.get("empresa", "Engenharia"))
            usuario = c2.text_input("Responsável padrão", par.get("usuario_padrao", ""))
            c3, c4, c5, c6 = st.columns(4)
            tp = c3.number_input("Tolerância de quantidade (%)", 0.0, 100.0, float(par.get("tolerancia_qtd_pct", 0)), 1.0)
            ta = c4.number_input("Tolerância de quantidade (absoluta)", 0.0, 1e6, float(par.get("tolerancia_qtd_abs", 0)), 0.5)
            lim = c5.slider("Similaridade mínima de descrição", 0.5, 1.0, float(par.get("limiar_descricao", 0.85)), 0.01,
                            help="Abaixo deste valor a descrição é considerada divergente.")
            simb = c6.number_input("Qtd simbólica (até)", 0.0, 1.0, float(par.get("qtd_simbolica_max", 0.001)), 0.001,
                                   format="%.4f", help="Quantidades positivas até este valor (ex.: 0,0001) são sinalizadas.")
            if st.form_submit_button("Salvar parâmetros", type="primary"):
                db.salvar_parametros({"empresa": empresa, "usuario_padrao": usuario, "tolerancia_qtd_pct": tp,
                                      "tolerancia_qtd_abs": ta, "limiar_descricao": lim, "qtd_simbolica_max": simb})
                st.toast("Parâmetros salvos.", icon=":material/check_circle:")
        st.caption("Os parâmetros são o padrão de novas conferências e ficam registrados em cada conferência realizada.")
    with t2:
        st.caption("Grafias consideradas equivalentes na comparação de unidades (ex.: PC = PÇ = UN). "
                   "Inclua novas linhas ou edite a unidade canônica.")
        df = pd.DataFrame(sorted(db.unidades().items()), columns=["Grafia", "Unidade canônica"])
        ed = st.data_editor(df, num_rows="dynamic", hide_index=True, width="stretch", height=420, key="ed_un")
        b1, b2, _ = st.columns([1, 1.3, 3])
        if b1.button("Salvar unidades", type="primary"):
            db.salvar_unidades({r["Grafia"]: r["Unidade canônica"] for _, r in ed.dropna().iterrows()})
            st.cache_data.clear()
            st.toast("Tabela de unidades salva.")
        if b2.button("Restaurar tabela padrão"):
            db.salvar_unidades(UNIDADES_PADRAO)
            st.cache_data.clear()
            st.rerun()
    with t3:
        st.markdown(f"Arquivo do banco: `{DB_PATH}`")
        exemplo = BASE_DIR / "exemplos" / "Conferencia_Listas_x_Padrao_Clinico.xlsx"
        if exemplo.exists():
            with st.expander("Dados de exemplo", icon=":material/dataset:"):
                st.caption("Importa da planilha de referência os padrões LME/LMM/LMH (abas ocultas) e as 15 listas de "
                           "projeto como conferências. Útil para conhecer o sistema; padrões já cadastrados não são duplicados.")
                if st.button("Carregar dados de exemplo"):
                    import contextlib
                    import io as _io

                    from scripts.carregar_exemplo import carregar
                    log = _io.StringIO()
                    with st.spinner("Carregando..."), contextlib.redirect_stdout(log):
                        carregar(exemplo, DB_PATH)
                    st.code(log.getvalue() or "Nada a carregar.")
        st.caption("Faça cópias periódicas. Para restaurar, feche o sistema e substitua o arquivo `conferencia.db`.")
        if st.button("Gerar cópia de segurança", icon=":material/backup:"):
            destino = DB_PATH.parent / f"backup_{datetime.now():%Y%m%d_%H%M%S}.db"
            db.backup(destino)
            st.session_state["bkp"] = str(destino)
        if st.session_state.get("bkp"):
            from pathlib import Path
            p = Path(st.session_state["bkp"])
            if p.exists():
                st.success(f"Cópia gerada: `{p}`")
                st.download_button("Baixar cópia", p.read_bytes(), p.name, icon=":material/download:")

"""Tela: Histórico de conferências."""
from __future__ import annotations

import io
from datetime import date, timedelta

import pandas as pd
import streamlit as st

from core.config import ESPECIALIDADES, SEGMENTOS

from .componentes import ROT_LISTA, ROT_SEG, banco, cabecalho, esp_rotulo
from .painel_resultado import painel


def render() -> None:
    db = banco()
    cabecalho("Histórico de Conferências", secao="Conferência", subtitulo="Consulte conferências por especialidade, projeto, data, tipo de lista e revisão do padrão utilizado.")
    f0, f1, f2, f3, f4 = st.columns([1.5, 1.3, 1.7, 1.7, 1.5])
    segs = f0.multiselect(ROT_SEG, SEGMENTOS, placeholder="Todas")
    esps = f1.multiselect(ROT_LISTA, list(ESPECIALIDADES), default=list(ESPECIALIDADES))
    termo = f2.text_input("Projeto / cliente", placeholder="SP-428, Belabru…", icon=":material/search:")
    periodo = f3.date_input("Período", value=(date.today() - timedelta(days=365), date.today()), format="DD/MM/YYYY")
    padroes = db.listar_padroes()
    if segs:
        padroes = padroes[padroes["segmento"].isin(segs)]
    op_pad = {0: "Todas"} | {r.id: f"{r.segmento} · {r.especialidade} rev. {r.revisao}" for r in padroes.itertuples()}
    pad = f4.selectbox("Revisão do padrão", list(op_pad), format_func=op_pad.get)
    ini, fim = (periodo if isinstance(periodo, tuple) and len(periodo) == 2 else (None, None))
    df = db.listar_conferencias(projeto=termo or None, data_ini=str(ini) if ini else None,
                                data_fim=str(fim) if fim else None, padrao_id=pad or None)
    if not df.empty:
        df = df[df["especialidade"].isin(esps)]
        if segs:
            df = df[df["segmento"].isin(segs)]
    if df.empty:
        st.info("Nenhuma conferência encontrada com os filtros selecionados.")
        return
    vis = df[["id", "data", "projeto", "projeto_nome", "segmento", "especialidade", "revisao_lista", "revisao_padrao",
              "indice_conformidade", "conformes", "divergentes", "ausentes", "nao_previstos", "insumos", "duplicados",
              "inconsistencias", "usuario", "arquivo"]].rename(columns={
        "id": "Nº", "data": "Data", "projeto": "Projeto", "projeto_nome": "Descrição", "segmento": "Especialidade", "especialidade": "Lista",
        "revisao_lista": "Rev. lista", "revisao_padrao": "Rev. padrão", "indice_conformidade": "Conformidade",
        "conformes": "Conformes", "divergentes": "Divergentes", "ausentes": "Ausentes", "nao_previstos": "Não previstos", "insumos": "Insumos",
        "duplicados": "Duplicados", "inconsistencias": "Inconsist.", "usuario": "Responsável", "arquivo": "Arquivo"})
    st.caption(f"{len(vis)} conferência(s) · selecione uma linha para abrir o resultado")
    sel = st.dataframe(vis, hide_index=True, width="stretch", on_select="rerun", selection_mode="single-row",
                       height=min(420, 38 + 35 * len(vis)), key="hist_tab",
                       column_config={"Conformidade": st.column_config.ProgressColumn(format="%.1f%%", min_value=0, max_value=100),
                                      "Descrição": st.column_config.TextColumn(width="medium")})
    buf = io.BytesIO()
    vis.to_excel(buf, index=False, sheet_name="Histórico")
    st.download_button("Exportar lista do histórico (Excel)", buf.getvalue(), "Historico_conferencias.xlsx",
                       icon=":material/download:")
    linhas = sel.selection.rows if sel and sel.selection else []
    if not linhas:
        return
    cid = int(vis.iloc[linhas[0]]["Nº"])
    c = db.conferencia(cid)
    if not c:
        return
    st.divider()
    t1, t2 = st.columns([5, 1])
    t1.markdown(f"### Conferência nº {cid} — {c['projeto']} · {c.get('segmento') or '-'} · {esp_rotulo(c['especialidade'])}")
    t1.caption(f"{c['data']} · padrão {c.get('segmento') or ''} {c['especialidade']} rev. **{c['revisao_padrao']}** ({c.get('titulo_padrao') or ''}) · lista "
               f"{c['arquivo']} / aba {c['aba']} rev. {c['revisao_lista'] or '-'} · responsável {c['usuario'] or '-'}"
               + (f" · obs.: {c['observacoes']}" if c.get("observacoes") else ""))
    with t2.popover("Excluir", icon=":material/delete:"):
        st.write("Excluir esta conferência do histórico? A versão do padrão não é afetada.")
        if st.button("Confirmar exclusão", type="primary", key=f"del_{cid}"):
            db.excluir_conferencia(cid)
            st.rerun()
    painel(c, c["itens"], c["duplicados"], c["inconsistencias"], c["resumo"], f"h{cid}")

"""Painel de resultado de uma conferência (usado após executar e ao reabrir pelo histórico)."""
from __future__ import annotations

import re

import pandas as pd
import streamlit as st

from core import exportacao as ex
from core.config import ST_AUSENTE, ST_CONFORME, ST_DIVERGENTE, ST_INSUMO, ST_NAO_PREVISTO, STATUS_CORES
from core.visoes import TITULOS, preparar

from .componentes import LARANJA, banco, cor_indice, grafico_divergencias, grafico_status, linha_kpis

CONFIG_COLUNAS = {
    TITULOS["qtd_padrao"]: st.column_config.NumberColumn(format="%.4g", help="Quantidade na LISTA PADRÃO (Σ qtd no kit × qtd do kit)"),
    TITULOS["qtd_projeto"]: st.column_config.NumberColumn(format="%.4g", help="Quantidade na LISTA DO PROJETO conferida"),
    TITULOS["dif_qtd"]: st.column_config.NumberColumn(format="%+.4g", help="Positivo = projeto tem MAIS que o padrão; negativo = MENOS"),
    "Dif. %": st.column_config.NumberColumn(format="%+.1f%%"),
    TITULOS["similaridade_desc"]: st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1, width="small"),
    TITULOS["descricao_padrao"]: st.column_config.TextColumn(width="large", help="Descrição na LISTA PADRÃO"),
    TITULOS["descricao_projeto"]: st.column_config.TextColumn(width="large", help="Descrição na LISTA DO PROJETO"),
    TITULOS["unidade_padrao"]: st.column_config.TextColumn(help="Unidade na LISTA PADRÃO"),
    TITULOS["unidade_projeto"]: st.column_config.TextColumn(help="Unidade na LISTA DO PROJETO"),
    TITULOS["resumo_divergencia"]: st.column_config.TextColumn(width="large", help="O que está diferente, do padrão para o projeto"),
    TITULOS["presenca"]: st.column_config.TextColumn(help="Em qual lista o código aparece"),
    TITULOS["descricao_insumo"]: st.column_config.TextColumn(width="large", help="Descrição cadastrada na BASE DE INSUMOS"),
    "Descrição": st.column_config.TextColumn(width="large"),
    "Observações": st.column_config.TextColumn(width="large"),
    "Descrição do Problema": st.column_config.TextColumn(width="large"),
    "Linha": st.column_config.NumberColumn(format="%d", width="small"),
}

ICONES_STATUS = {ST_CONFORME: "✔ ", ST_DIVERGENTE: "▲ ", ST_AUSENTE: "✖ ", ST_NAO_PREVISTO: "＋ ", ST_INSUMO: "● "}


def _nome_arquivo(info: dict, ext: str) -> str:
    base = f"Conferencia_{info.get('projeto', '')}_{info.get('segmento') or ''}_{info.get('especialidade', '')}_Padrao-{info.get('revisao_padrao', '')}_{info.get('id', '')}"
    return re.sub(r"[^\w\-.]+", "_", base) + f".{ext}"


def _filtrar(df: pd.DataFrame, termo: str) -> pd.DataFrame:
    if not termo or df.empty:
        return df
    t = termo.strip().upper()
    mask = df.astype(str).apply(lambda col: col.str.upper().str.contains(t, regex=False, na=False)).any(axis=1)
    return df[mask]


def _tabela(df: pd.DataFrame, chave: str, termo: str, altura: int = 420) -> None:
    df = _filtrar(df, termo)
    if df.empty:
        st.info("Nenhum registro nesta categoria." if not termo else "Nenhum registro corresponde à busca.")
        return
    if "Status" in df.columns:
        df = df.copy()
        df["Status"] = df["Status"].map(lambda s: ICONES_STATUS.get(s, "") + s)
    st.dataframe(df, hide_index=True, width="stretch", height=min(altura, 38 + 35 * len(df)),
                 column_config=CONFIG_COLUNAS, key=f"tab_{chave}")
    st.caption(f"{len(df)} registro(s)")


def painel(info: dict, itens: pd.DataFrame, duplicados: pd.DataFrame, inconsistencias: pd.DataFrame,
           resumo: dict, chave: str) -> None:
    ic = resumo.get("indice_conformidade", 0)
    linha_kpis([
        ("Conformidade", f"{ic:.1f}%", cor_indice(ic), f"cobertura do padrão {resumo.get('indice_cobertura', 0):.1f}%"),
        ("Itens analisados", resumo.get("itens_analisados", 0), LARANJA,
         f"padrão {resumo.get('itens_padrao', 0)} · projeto {resumo.get('itens_projeto', 0)}"),
        ("Conformes", resumo.get("conformes", 0), STATUS_CORES[ST_CONFORME], ""),
        ("Divergentes", resumo.get("divergentes", 0), STATUS_CORES[ST_DIVERGENTE],
         f"qtd {resumo.get('div_quantidade', 0)} · un {resumo.get('div_unidade', 0)} · desc {resumo.get('div_descricao', 0)}"),
        ("Ausentes no projeto", resumo.get("ausentes", 0), STATUS_CORES[ST_AUSENTE], ""),
        ("Não previstos", resumo.get("nao_previstos", 0), STATUS_CORES[ST_NAO_PREVISTO], "fora do padrão, exceto insumos"),
        ("Insumos", resumo.get("insumos", 0), STATUS_CORES[ST_INSUMO], "fora do padrão, na base de insumos"),
    ])
    st.write("")
    nv = resumo.get("qtd_nao_verificavel", 0)
    if nv:
        st.warning(f"**{nv} item(ns) com quantidade não verificável** (vazia ou com erro de fórmula, ex.: `#VALUE!`). "
                   "Para esses itens a conformidade considera apenas presença, unidade e descrição.", icon=":material/warning:")
    if resumo.get("inconsistencias_alta", 0):
        st.error(f"**{resumo['inconsistencias_alta']} inconsistência(s) de severidade alta** na lista do projeto — ver aba Inconsistências.",
                 icon=":material/error:")

    g1, g2, g3 = st.columns([1.3, 1, 1.1])
    g1.plotly_chart(grafico_status(resumo), width="stretch", config={"displayModeBar": False}, key=f"g1_{chave}")
    g2.plotly_chart(grafico_divergencias(resumo), width="stretch", config={"displayModeBar": False}, key=f"g2_{chave}")
    with g3:
        st.markdown("**Exportar relatório**")
        dados = {**info, "empresa": banco().parametros().get("empresa", "Engenharia")}
        incl = st.checkbox("Incluir itens conformes no PDF", key=f"incl_{chave}")
        try:
            xlsx = ex.gerar_excel_conferencia(dados, itens, duplicados, inconsistencias, resumo)
            pdf = ex.gerar_pdf_conferencia(dados, itens, duplicados, inconsistencias, resumo, incluir_conformes=incl)
        except Exception as e:  # pragma: no cover
            st.error(f"Falha ao gerar relatórios: {e}")
            xlsx = pdf = None
        if xlsx:
            st.download_button("Baixar Excel", xlsx, _nome_arquivo(info, "xlsx"), icon=":material/table_view:",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               width="stretch", key=f"dx_{chave}", type="primary")
        if pdf:
            st.download_button("Baixar PDF", pdf, _nome_arquivo(info, "pdf"), icon=":material/picture_as_pdf:",
                               mime="application/pdf", width="stretch", key=f"dp_{chave}")
        st.caption(f"Conferência nº {info.get('id', '-')} · {info.get('data', '')}\n\n"
                   f"Padrão {info.get('segmento') or ''} · {info.get('especialidade', '')} rev. **{info.get('revisao_padrao', '')}** · "
                   f"lista rev. **{info.get('revisao_lista') or '-'}**")

    termo = st.text_input("Buscar código ou descrição", key=f"busca_{chave}", placeholder="Ex.: EE.CABO.0027 ou DISJUNTOR",
                          label_visibility="collapsed", icon=":material/search:")
    abas = st.tabs([
        f"Divergências ({resumo.get('divergentes', 0)})",
        f"Ausentes ({resumo.get('ausentes', 0)})",
        f"Não previstos ({resumo.get('nao_previstos', 0)})",
        f"Insumos ({resumo.get('insumos', 0)})",
        f"Duplicados ({resumo.get('duplicados', 0)})",
        f"Inconsistências ({resumo.get('inconsistencias', 0)})",
        f"Conformes ({resumo.get('conformes', 0)})",
        "Todos os itens",
    ])
    visoes = ["divergencias", "ausentes", "nao_previstos", "insumos", "duplicados", "inconsistencias", "conformes", "todos"]
    padrao_txt = f"lista padrão **{info.get('segmento') or ''} {info.get('especialidade', '')} rev. {info.get('revisao_padrao', '')}**"
    projeto_txt = f"lista do projeto **{info.get('projeto', '')}** ({info.get('arquivo', '')} · aba {info.get('aba', '')})"
    explica = {
        "divergencias": f"O código está **nas duas listas**, mas com quantidade, unidade ou descrição diferentes. "
                        f"Colunas **Padrão:** = valor na {padrao_txt} · colunas **Projeto:** = valor na {projeto_txt}.",
        "ausentes": f"Itens que estão **só na {padrao_txt}** e não foram encontrados na lista do projeto.",
        "nao_previstos": f"Itens que estão **só na {projeto_txt}**, não constam na lista padrão e **não são insumos** cadastrados.",
        "insumos": f"Itens que estão **só na {projeto_txt}**, não constam na lista padrão, mas estão na **base de insumos** "
                   "(Cadastros → Insumos). Não são considerados erro; confira apenas se a descrição bate com a base.",
        "duplicados": f"Códigos que aparecem mais de uma vez na {projeto_txt}.",
        "inconsistencias": f"Problemas de preenchimento encontrados na {projeto_txt}.",
        "conformes": "O código está **nas duas listas** com quantidade, unidade e descrição compatíveis.",
        "todos": "Todos os códigos das duas listas. A coluna **Onde está** indica se o código está nas duas listas, "
                 "só na lista padrão ou só na lista do projeto.",
    }
    for aba, visao in zip(abas, visoes):
        with aba:
            st.caption(explica[visao])
            df = preparar(itens, visao, duplicados, inconsistencias)
            if visao == "inconsistencias" and not df.empty:
                sev = st.pills("Severidade", ["ALTA", "MÉDIA", "BAIXA", "INFO"], selection_mode="multi",
                               default=["ALTA", "MÉDIA", "BAIXA", "INFO"], key=f"sev_{chave}")
                df = df[df["Severidade"].isin(sev or [])]
            if visao == "divergencias" and not df.empty:
                tipos = st.pills("Tipo", ["Quantidade", "Unidade", "Descrição"], selection_mode="multi",
                                 default=["Quantidade", "Unidade", "Descrição"], key=f"tipo_{chave}")
                df = df[df["Tipo de Divergência"].apply(lambda t: any(x in t for x in (tipos or [])))]
            _tabela(df, f"{visao}_{chave}", termo)

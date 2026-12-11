"""Tela: Nova Conferência."""
from __future__ import annotations

import json

import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter

from core.config import ESPECIALIDADES, FORMATOS_EXCEL, sugerir_segmento
from core.leitor_excel import CAMPOS_ROTULO, ler_lista, listar_abas
from core.motor_conferencia import ParametrosConferencia, conferir

from .componentes import ROT_LISTA, ROT_SEG, banco, cabecalho, esp_rotulo, etapa, seletor_segmento
from .navegacao import PAGINAS
from .painel_resultado import painel

CAMPOS_MAPA = ["codigo", "descricao", "unidade", "quantidade", "status", "observacao"]


@st.cache_data(show_spinner=False, max_entries=30)
def abas_arquivo(dados: bytes) -> list[dict]:
    return listar_abas(dados)


@st.cache_data(show_spinner=False, max_entries=30)
def ler_cache(dados: bytes, aba: str, mapa_json: str, unidades_json: str, simb: float):
    mapa = json.loads(mapa_json) if mapa_json else None
    return ler_lista(dados, aba, json.loads(unidades_json), mapa, simb)


def letra(j):
    return "—" if j is None else get_column_letter(j + 1)


def seletor_aba(dados: bytes, chave: str, preferir: str | None = None) -> str | None:
    abas = abas_arquivo(dados)
    if not abas:
        st.error("Arquivo sem abas.")
        return None
    validas = [a for a in abas if a["codigos"] > 0] or abas
    padrao = next((i for i, a in enumerate(validas) if a["visivel"] and a["aba"].upper() != "CONSOLIDADO"), 0)
    if preferir:
        padrao = next((i for i, a in enumerate(validas) if preferir in a["aba"].upper()), padrao)
    if len(validas) == 1:
        a = validas[0]
        st.caption(f"Aba **{a['aba']}** · {a['codigos']} códigos identificados")
        return a["aba"]
    return st.selectbox(
        "Aba da lista", [a["aba"] for a in validas], index=padrao, key=f"aba_{chave}",
        format_func=lambda n: next(f"{a['aba']}  ·  {a['codigos']} códigos"
                                   f"{'  ·  ' + a['especialidade_sugerida'] if a['especialidade_sugerida'] else ''}"
                                   f"{'  (oculta)' if not a['visivel'] else ''}" for a in validas if a["aba"] == n))


def leitura_com_mapeamento(dados: bytes, aba: str, chave: str):
    db = banco()
    par = db.parametros()
    unid = json.dumps(db.unidades(), sort_keys=True)
    simb = float(par.get("qtd_simbolica_max", 0.001))
    manual = st.session_state.get(f"mapa_{chave}_{aba}")
    try:
        res = ler_cache(dados, aba, json.dumps(manual) if manual else "", unid, simb)
    except ValueError as e:
        st.error(str(e))
        res = None
    if res is None:
        return None
    m = res.mapeamento
    with st.expander(f"Colunas identificadas — Código **{letra(m.codigo)}** · Descrição **{letra(m.descricao)}** · "
                     f"Unidade **{letra(m.unidade)}** · Quantidade **{letra(m.quantidade)}**"
                     f"{' · cabeçalho na linha ' + str(m.linha_cabecalho + 1) if m.linha_cabecalho is not None else ' · sem cabeçalho (identificado pelo conteúdo)'}",
                     icon=":material/view_column:"):
        st.caption("O sistema identifica as colunas pelo cabeçalho (CÓDIGO, QTDE, TOTAL, UNID, UND…) ou, na falta dele, "
                   "pelo conteúdo. Ajuste aqui se necessário.")
        opcoes = [None] + list(range(0, 20))
        cols = st.columns(len(CAMPOS_MAPA))
        novo = {}
        for c, campo in zip(cols, CAMPOS_MAPA):
            atual = getattr(m, campo)
            novo[campo] = c.selectbox(CAMPOS_ROTULO[campo], opcoes, index=opcoes.index(atual) if atual in opcoes else 0,
                                      format_func=letra, key=f"sel_{chave}_{aba}_{campo}")
        b1, b2 = st.columns([1, 4])
        if b1.button("Aplicar mapeamento", key=f"apl_{chave}_{aba}"):
            st.session_state[f"mapa_{chave}_{aba}"] = {**novo, "linha_cabecalho": m.linha_cabecalho}
            st.rerun()
        if manual and b2.button("Voltar à detecção automática", key=f"auto_{chave}_{aba}"):
            st.session_state.pop(f"mapa_{chave}_{aba}", None)
            st.rerun()
        prev = res.itens[["linha", "tipo", "kit_codigo", "codigo_original", "descricao", "unidade_original", "qtd_original"]].head(15)
        st.dataframe(prev.rename(columns={"linha": "Linha", "tipo": "Tipo", "kit_codigo": "Kit", "codigo_original": "Código",
                                          "descricao": "Descrição", "unidade_original": "Unid.", "qtd_original": "Qtd"}),
                     hide_index=True, width="stretch")
    return res


def render() -> None:
    db = banco()
    cabecalho("Nova Conferência", secao="Conferência", subtitulo="Importe a lista de materiais do projeto e compare com a versão do padrão de Engenharia.")

    if "conf_resultado" in st.session_state:
        cid = st.session_state["conf_resultado"]
        c = db.conferencia(cid)
        if c:
            topo = st.columns([5, 1.2])
            topo[0].success(f"Conferência nº {cid} registrada — projeto **{c['projeto']}** · **{c.get('segmento') or '-'}** · {esp_rotulo(c['especialidade'])} · "
                            f"padrão rev. **{c['revisao_padrao']}**", icon=":material/check_circle:")
            if topo[1].button("Nova conferência", icon=":material/add:", width="stretch", type="primary"):
                st.session_state.pop("conf_resultado")
                st.session_state["upl_ver"] = st.session_state.get("upl_ver", 0) + 1
                st.rerun()
            painel(c, c["itens"], c["duplicados"], c["inconsistencias"], c["resumo"], f"nc{cid}")
            return

    par = db.parametros()
    etapa(1, ROT_SEG, "unidade do projeto — define quais listas padrão serão usadas")
    seg = seletor_segmento("conf_seg", rotulo=ROT_SEG, ocultar_rotulo=True)

    etapa(2, "Lista de materiais do projeto", "arquivo Excel exportado da Engenharia")
    arq = st.file_uploader("Arquivo Excel da lista (.xlsx / .xlsm)", type=FORMATOS_EXCEL,
                           key=f"upl_{st.session_state.get('upl_ver', 0)}")
    if not arq:
        st.info("Envie a lista de materiais do projeto. O sistema aceita variações de layout: cabeçalho em qualquer linha, "
                "colunas em ordens diferentes e listas com kits.", icon=":material/upload_file:")
        return
    dados = arq.getvalue()
    aba = seletor_aba(dados, "conf")
    if not aba:
        return
    res = leitura_com_mapeamento(dados, aba, "conf")
    if res is None:
        return
    itens = res.itens_validos
    meta = res.metadados
    n_alta = sum(1 for a in res.alertas if a["severidade"] == "ALTA")
    st.caption(f"**{len(itens)}** linhas de itens · **{itens['codigo'].nunique()}** códigos distintos · "
               f"**{(res.itens['tipo'] == 'KIT').sum()}** kits · **{len(res.alertas)}** alerta(s) de preenchimento"
               f"{f' ({n_alta} de severidade alta)' if n_alta else ''}")

    seg_arq = sugerir_segmento(arq.name, aba, meta.get("projeto", ""), meta.get("cliente", ""), meta.get("veiculo", ""))
    if seg_arq and seg_arq != seg:
        st.warning(f"O arquivo parece ser de uma unidade **{seg_arq}**, mas a especialidade selecionada é **{seg}**. "
                   "Confira a seleção no passo 1.", icon=":material/help:")

    etapa(3, "Identificação", "preenchida automaticamente a partir do cabeçalho da lista")
    c1, c2, c3, c4 = st.columns([1.3, 1, 1.6, 1.4])
    siglas = list(ESPECIALIDADES)
    sug = res.especialidade_sugerida if res.especialidade_sugerida in siglas else siglas[0]
    esp = c1.selectbox(ROT_LISTA, siglas, index=siglas.index(sug), format_func=esp_rotulo, key=f"esp_{aba}")
    numero = c2.text_input("Nº do projeto (SP/OP) *", value=meta.get("sp", ""), key=f"num_{aba}")
    nome = c3.text_input("Nome / descrição do projeto", value=meta.get("projeto", "") or meta.get("cliente", ""), key=f"nom_{aba}")
    cliente = c4.text_input("Cliente", value=meta.get("cliente", ""), key=f"cli_{aba}")
    c5, c6, c7 = st.columns([1, 1.3, 3])
    rev_lista = c5.text_input("Revisão da lista", value=meta.get("revisao", ""), key=f"rev_{aba}")
    usuario = c6.text_input("Responsável", value=par.get("usuario_padrao", ""), key=f"usr_{aba}")
    obs = c7.text_input("Observações", key=f"obs_{aba}")

    etapa(4, "Padrão de referência", f"{seg} · {esp} — versão vigente selecionada por padrão")
    padroes = db.listar_padroes(esp, seg)
    if padroes.empty:
        st.warning(f"Não há padrão **{esp}** cadastrado para a especialidade **{seg}**. "
                   "Cadastre-o em **Listas Padrão** antes de conferir.", icon=":material/warning:")
        if "padroes" in PAGINAS:
            st.page_link(PAGINAS["padroes"], label="Ir para Listas Padrão", icon=":material/library_books:")
        return
    ids = list(padroes["id"])
    vig = next((i for i, v in enumerate(padroes["vigente"]) if v), 0)
    rot = {r.id: f"Rev. {r.revisao}{'  (vigente)' if r.vigente else '  (histórica)'} · {r.titulo or ''} · {r.total_codigos} códigos · {r.criado_em[:10]}"
           for r in padroes.itertuples()}
    d1, d2 = st.columns([2.2, 2])
    pid = d1.selectbox("Versão do padrão", ids, index=vig, format_func=lambda i: rot[i], key=f"pad_{seg}_{esp}")
    with d2.expander("Critérios de comparação", icon=":material/tune:"):
        e1, e2, e3 = st.columns(3)
        tol_pct = e1.number_input("Tolerância qtd (%)", 0.0, 100.0, float(par.get("tolerancia_qtd_pct", 0)), 1.0)
        tol_abs = e2.number_input("Tolerância qtd (absoluta)", 0.0, 1e6, float(par.get("tolerancia_qtd_abs", 0)), 0.5)
        lim = e3.slider("Similaridade mín. descrição", 0.5, 1.0, float(par.get("limiar_descricao", 0.85)), 0.01)

    if res.especialidade_sugerida and res.especialidade_sugerida != esp:
        st.warning(f"Os códigos da lista sugerem tipo de lista **{res.especialidade_sugerida}**, mas foi selecionado **{esp}**.",
                   icon=":material/help:")
    if itens.empty:
        st.error("Nenhum item com código foi identificado. Verifique o mapeamento de colunas.")
        return
    if st.button("Executar conferência", type="primary", icon=":material/fact_check:", disabled=not numero.strip()):
        with st.spinner("Conferindo..."):
            parametros = ParametrosConferencia(tol_pct, tol_abs, lim, db.unidades())
            resultado = conferir(db.itens_padrao(pid), res.itens, res.alertas, parametros, db.mapa_insumos())
            proj = db.obter_ou_criar_projeto(numero, nome, cliente, meta.get("veiculo", ""))
            lid = db.salvar_lista(proj, esp, res.itens, segmento=seg, revisao=rev_lista, arquivo=arq.name, aba=aba,
                                  hash_arquivo=res.hash_arquivo, metadados=meta, mapeamento=res.mapeamento.como_dict())
            cid = db.salvar_conferencia(proj, lid, pid, esp, resultado, parametros=parametros.como_dict(),
                                        usuario=usuario, observacoes=obs)
        st.session_state["conf_resultado"] = cid
        st.rerun()
    if not numero.strip():
        st.caption("Informe o nº do projeto para habilitar a conferência.")

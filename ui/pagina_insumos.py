"""Tela: Base de insumos (itens de consumo que não constam nas listas padrão)."""
from __future__ import annotations

import io

import pandas as pd
import streamlit as st

from core.config import FORMATOS_EXCEL, ST_INSUMO, STATUS_CORES
from core.insumos import ROTULOS, ler_insumos, listar_abas, status_ativo
from core.normalizacao import normalizar_codigo
from core.visoes import ROTULOS_INCONSISTENCIA

from .componentes import LARANJA, banco, cabecalho, linha_kpis

GIROS = ["", "ALTO", "MÉDIO", "BAIXO", "SEM GIRO"]
TIT = {"codigo": "Código", "descricao": "Descrição", "giro": "Giro", "status": "Status", "observacao": "Observação",
       "ativo": "Ativo", "origem": "Origem", "atualizado_em": "Atualizado em", "usuario": "Por", "arquivo": "Arquivo"}


@st.cache_data(show_spinner=False, max_entries=10)
def _ler(dados: bytes, aba: str):
    return ler_insumos(dados, aba)


@st.cache_data(show_spinner=False, max_entries=10)
def _abas(dados: bytes) -> list[str]:
    return listar_abas(dados)


def _excel(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="Insumos")
        ws = w.sheets["Insumos"]
        for col, larg in zip("ABCDEFGHIJ", [20, 70, 12, 14, 40, 8, 11, 19, 14, 30]):
            ws.column_dimensions[col].width = larg
    return buf.getvalue()


def _aba_base(db, base: pd.DataFrame) -> None:
    if base.empty:
        st.info("A base de insumos está vazia. Use **Importar planilha** ou **Cadastrar item**.", icon=":material/info:")
        return
    f1, f2, f3 = st.columns([2.5, 1.6, 1.2])
    termo = f1.text_input("Buscar código ou descrição", placeholder="Ex.: ABRAÇADEIRA ou HD.ABRAC", icon=":material/search:",
                          key="ins_busca")
    giros = sorted(g for g in base["giro"].fillna("").unique() if g)
    sel_giro = f2.multiselect("Giro", giros, placeholder="Todos", key="ins_giro")
    situacao = f3.selectbox("Situação", ["Ativos", "Inativos", "Todos"], key="ins_sit")
    vis = base.copy()
    if termo:
        t = termo.strip().upper()
        vis = vis[vis["codigo"].str.contains(normalizar_codigo(t), regex=False) |
                  vis["descricao"].fillna("").str.upper().str.contains(t, regex=False)]
    if sel_giro:
        vis = vis[vis["giro"].isin(sel_giro)]
    if situacao != "Todos":
        vis = vis[vis["ativo"] == (situacao == "Ativos")]
    tab = vis[list(TIT)].rename(columns=TIT)
    tab["Ativo"] = tab["Ativo"].map({True: "Sim", False: "Não"})
    st.caption(f"{len(tab)} insumo(s) · selecione linhas para excluir")
    sel = st.dataframe(tab, hide_index=True, width="stretch", height=min(480, 38 + 35 * max(len(tab), 1)),
                       on_select="rerun", selection_mode="multi-row", key="ins_tab",
                       column_config={"Descrição": st.column_config.TextColumn(width="large")})
    linhas = sel.selection.rows if sel and sel.selection else []
    b1, b2, _ = st.columns([1.3, 1.3, 3])
    b1.download_button("Exportar base (Excel)", _excel(tab), "Base_de_insumos.xlsx", icon=":material/download:",
                       width="stretch")
    with b2.popover(f"Excluir selecionados ({len(linhas)})", icon=":material/delete:", disabled=not linhas,
                    width="stretch"):
        cods = list(tab.iloc[linhas]["Código"]) if linhas else []
        st.write(f"Excluir {len(cods)} insumo(s) da base? Conferências já registradas não mudam.")
        st.caption(", ".join(cods[:20]) + (" …" if len(cods) > 20 else ""))
        if st.button("Confirmar exclusão", type="primary", key="ins_del"):
            db.excluir_insumos(cods)
            st.toast(f"{len(cods)} insumo(s) excluído(s).", icon=":material/delete:")
            st.rerun()


def _aba_importar(db, base: pd.DataFrame) -> None:
    st.caption("Envie a planilha de insumos. O sistema localiza as colunas **Código**, **Descrição**, **Classificação de giro**, "
               "**Status** e **Justificativa** em qualquer posição. Itens com status negativo (ex.: *NÃO DE ACORDO*, *INATIVO*) "
               "são importados como **inativos** e não contam como insumo na conferência.")
    ver = st.session_state.get("ins_ver", 0)
    arq = st.file_uploader("Planilha de insumos", type=FORMATOS_EXCEL, key=f"ins_upl_{ver}")
    if not arq:
        return
    dados = arq.getvalue()
    abas = _abas(dados)
    aba = abas[0] if len(abas) == 1 else st.selectbox("Aba", abas, key="ins_aba")
    try:
        itens, alertas, mapa = _ler(dados, aba)
    except ValueError as e:
        st.error(str(e))
        return
    st.caption("Colunas identificadas — " + " · ".join(
        f"{ROTULOS[c]} **{chr(65 + j)}**" for c, j in mapa.items()))
    atuais = base.set_index("codigo") if not base.empty else pd.DataFrame()
    novos = [c for c in itens["codigo"] if c not in atuais.index]
    existentes = [c for c in itens["codigo"] if c in atuais.index]
    fora = [c for c in (atuais.index if not base.empty else []) if c not in set(itens["codigo"])]
    inativos = int((~itens["status"].map(status_ativo)).sum())
    linha_kpis([
        ("Insumos na planilha", len(itens), LARANJA, f"{inativos} com status inativo" if inativos else "todos ativos"),
        ("Novos", len(novos), "#2E7D32", "ainda não estão na base"),
        ("Já cadastrados", len(existentes), LARANJA, "serão atualizados se mudaram"),
        ("Na base, fora da planilha", len(fora), "#C62828" if fora else "#8A8A8A", "removidos só no modo substituir"),
        ("Avisos", len(alertas), "#EF6C00" if alertas else "#2E7D32", "preenchimento da planilha"),
    ])
    st.write("")
    modo = st.radio("Como importar", ["atualizar", "substituir"], horizontal=True, key="ins_modo", format_func={
        "atualizar": "Adicionar e atualizar (mantém os insumos que não estão na planilha)",
        "substituir": "Substituir a base inteira (a base fica igual à planilha)"}.get)
    if modo == "substituir" and fora:
        st.warning(f"{len(fora)} insumo(s) cadastrados não estão na planilha e serão **removidos** da base.",
                   icon=":material/warning:")
    p1, p2 = st.tabs([f"Pré-visualização ({len(itens)})", f"Avisos ({len(alertas)})"])
    with p1:
        prev = itens.assign(situacao=["Novo" if c in set(novos) else "Já cadastrado" for c in itens["codigo"]])
        st.dataframe(prev[["linha", "situacao", "codigo", "descricao", "giro", "status", "observacao"]].rename(columns={
            "linha": "Linha", "situacao": "Situação", **TIT}), hide_index=True, width="stretch", height=360)
    with p2:
        if alertas:
            al = pd.DataFrame(alertas)
            al["tipo"] = al["tipo"].map(lambda t: ROTULOS_INCONSISTENCIA.get(t, t))
            st.dataframe(al[["severidade", "linha", "codigo", "tipo", "mensagem"]].rename(columns={
                "severidade": "Severidade", "linha": "Linha", "codigo": "Código", "tipo": "Tipo", "mensagem": "Descrição"}),
                hide_index=True, width="stretch")
        else:
            st.success("Nenhum problema de preenchimento encontrado.")
    usuario = st.text_input("Responsável", value=db.parametros().get("usuario_padrao", ""), key="ins_usr")
    if st.button("Importar insumos", type="primary", icon=":material/upload:", disabled=itens.empty):
        r = db.importar_insumos(itens, modo=modo, arquivo=arq.name, aba=aba, usuario=usuario)
        st.session_state["ins_ver"] = ver + 1
        st.session_state["ins_msg"] = (f"Importação concluída: {r['novos']} novo(s), {r['atualizados']} atualizado(s), "
                                       f"{r['inalterados']} sem alteração, {r['removidos']} removido(s).")
        st.rerun()


def _aba_cadastrar(db, base: pd.DataFrame) -> None:
    st.caption("Cadastre um insumo individualmente. Informando um código que já existe, os dados dele são **atualizados**.")
    c0, _ = st.columns([2, 3])
    cod_busca = c0.text_input("Código *", placeholder="Ex.: HD.ABRAC.0003", key="ins_cod")
    cod = normalizar_codigo(cod_busca) if cod_busca else ""
    atual = base.set_index("codigo").loc[cod].to_dict() if cod and not base.empty and cod in set(base["codigo"]) else None
    if cod:
        if atual:
            st.info(f"**{cod}** já está na base — salvar vai atualizar o cadastro.", icon=":material/edit:")
        elif cod != cod_busca.strip().upper():
            st.caption(f"Código normalizado: **{cod}**")
    with st.form(f"ins_form_{cod}", clear_on_submit=False, border=True):
        desc = st.text_input("Descrição", value=(atual or {}).get("descricao") or "")
        c1, c2 = st.columns([1, 3])
        g_atual = (atual or {}).get("giro") or ""
        giros = GIROS if g_atual in GIROS else [*GIROS, g_atual]
        giro = c1.selectbox("Classificação de giro", giros, index=giros.index(g_atual),
                            format_func=lambda g: g or "(não informado)")
        obs = c2.text_input("Observação / justificativa", value=(atual or {}).get("observacao") or "")
        c3, c4 = st.columns([1, 3])
        ativo = c3.checkbox("Ativo", value=bool((atual or {}).get("ativo", True)),
                            help="Inativo = fica na base, mas não é tratado como insumo na conferência.")
        usuario = c4.text_input("Responsável", value=db.parametros().get("usuario_padrao", ""))
        ok = st.form_submit_button("Salvar insumo", type="primary", icon=":material/save:")
    if ok:
        if not cod:
            st.error("Informe o código.")
            return
        db.salvar_insumo(cod_busca, desc, giro, obs, ativo, usuario)
        st.session_state["ins_msg"] = f"Insumo {cod} {'atualizado' if atual else 'cadastrado'}."
        st.rerun()


def render() -> None:
    db = banco()
    cabecalho("Insumos", secao="Cadastros", subtitulo="Base de insumos: itens que não constam nas listas padrão. Na conferência, "
              "esses itens aparecem na aba Insumos, separados dos Não previstos.")
    aviso = st.container()          # posição fixa: a mensagem não desloca as abas (evita voltar à 1ª aba)
    if msg := st.session_state.pop("ins_msg", None):
        aviso.success(msg, icon=":material/check_circle:")
    base = db.listar_insumos()
    ativos = base[base["ativo"]] if not base.empty else base
    imp = db.importacoes_insumos()
    linha_kpis([
        ("Insumos ativos", len(ativos), STATUS_CORES[ST_INSUMO], f"{len(base) - len(ativos)} inativo(s)"),
        ("Giro alto", int((ativos["giro"] == "ALTO").sum()) if not ativos.empty else 0, LARANJA, ""),
        ("Giro médio / baixo", int(ativos["giro"].isin(["MÉDIO", "BAIXO"]).sum()) if not ativos.empty else 0, LARANJA, ""),
        ("Sem giro", int((ativos["giro"] == "SEM GIRO").sum()) if not ativos.empty else 0, LARANJA, ""),
        ("Última importação", pd.to_datetime(imp.iloc[0]["data"]).strftime("%d/%m/%Y") if not imp.empty else "—", LARANJA,
         (imp.iloc[0]["arquivo"] or "")[:28] if not imp.empty else "nenhuma"),
    ])
    st.write("")
    t1, t2, t3, t4 = st.tabs(["Base de insumos", "Importar planilha", "Cadastrar item", f"Importações ({len(imp)})"])
    with t1:
        _aba_base(db, base)
    with t2:
        _aba_importar(db, base)
    with t3:
        _aba_cadastrar(db, base)
    with t4:
        if imp.empty:
            st.caption("Nenhuma importação realizada.")
        else:
            st.dataframe(imp.drop(columns=["id"]).rename(columns={
                "data": "Data", "arquivo": "Arquivo", "aba": "Aba", "modo": "Modo", "novos": "Novos",
                "atualizados": "Atualizados", "inalterados": "Sem alteração", "removidos": "Removidos", "usuario": "Por"}),
                hide_index=True, width="stretch")

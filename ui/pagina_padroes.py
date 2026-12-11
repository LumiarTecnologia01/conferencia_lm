"""Tela: Gestão das listas padrão (LME, LMM, LMH) de cada especialidade, com histórico de revisões."""
from __future__ import annotations

import io
import re

import pandas as pd
import streamlit as st

from core import exportacao as ex
from core.config import ESPECIALIDADES, FORMATOS_EXCEL, SEGMENTOS, sugerir_segmento, ST_AUSENTE, ST_CONFORME, ST_DIVERGENTE, ST_NAO_PREVISTO
from core.leitor_excel import consolidar
from core.motor_conferencia import ParametrosConferencia, conferir
from core.visoes import ROTULOS_INCONSISTENCIA

from .componentes import (LARANJA, ROT_LISTA, ROT_SEG, banco, cabecalho, esp_rotulo, linha_kpis, quadro_padroes,
                          seletor_lista, seletor_segmento)
from .pagina_conferencia import leitura_com_mapeamento, seletor_aba

TIT_ITENS = {"linha": "Linha", "tipo": "Tipo", "kit_codigo": "Kit", "codigo": "Código", "descricao": "Descrição",
             "unidade_original": "Unid.", "qtd": "Qtd no kit", "kit_qtd": "Qtd kit", "qtd_total": "Qtd total",
             "observacao": "Observação"}


def _proxima_revisao(existentes: list[str]) -> str:
    nums = [int(m.group(1)) for r in existentes if (m := re.fullmatch(r"R(\d+)", str(r).upper()))]
    return f"R{max(nums) + 1}" if nums else "R0"


def _aba_versoes(db, seg: str) -> None:
    esp = seletor_lista("pv_esp")
    df = db.listar_padroes(esp, seg)
    if df.empty:
        st.info(f"Nenhum padrão {esp} cadastrado para **{seg}**. Use a aba **Importar nova revisão**.")
        return
    tab = df[["id", "revisao", "vigente", "titulo", "total_codigos", "total_kits", "total_itens", "criado_em", "criado_por",
              "arquivo", "conferencias"]].copy()
    tab["vigente"] = tab["vigente"].map(lambda v: "Vigente" if v else "Histórica")
    st.dataframe(tab.rename(columns={"id": "ID", "revisao": "Revisão", "vigente": "Situação", "titulo": "Título",
                                     "total_codigos": "Códigos", "total_kits": "Kits", "total_itens": "Linhas",
                                     "criado_em": "Cadastrado em", "criado_por": "Por", "arquivo": "Arquivo",
                                     "conferencias": "Conferências"}),
                 hide_index=True, width="stretch")
    pid = st.selectbox("Detalhar versão", list(df["id"]), key=f"pv_sel_{seg}_{esp}",
                       format_func=lambda i: f"Rev. {df.set_index('id').loc[i, 'revisao']} — {df.set_index('id').loc[i, 'titulo'] or ''}")
    p = db.padrao(pid)
    itens = db.itens_padrao(pid)
    cons = consolidar(itens)
    a1, a2, a3, a4 = st.columns([1, 1, 1, 3])
    if not bool(df.set_index("id").loc[pid, "vigente"]):
        if a1.button("Definir como vigente", icon=":material/verified:", key="pv_vig"):
            db.definir_vigente(pid)
            st.toast(f"Revisão {p['revisao']} definida como vigente.")
            st.rerun()
    a2.download_button("Exportar Excel", ex.gerar_excel_padrao(p, itens, cons),
                       f"Padrao_{_arq(p['segmento'])}_{p['especialidade']}_{p['revisao']}.xlsx", icon=":material/download:", key="pv_exp")
    uso = db.padrao_em_uso(pid)
    with a3.popover("Excluir", icon=":material/delete:", disabled=bool(uso),
                    help="Versões usadas em conferências não podem ser excluídas." if uso else None):
        st.write(f"Excluir definitivamente o padrão {p['segmento']} · {p['especialidade']} rev. {p['revisao']}?")
        if st.button("Confirmar exclusão", type="primary", key="pv_del"):
            db.excluir_padrao(pid)
            st.rerun()
    if uso:
        a4.caption(f"Utilizado em {uso} conferência(s) — versão preservada para rastreabilidade.")
    if p.get("descricao"):
        st.markdown(f"**Notas da revisão:** {p['descricao']}")
    meta = p.get("metadados") or {}
    if meta:
        rot = {"cliente": "Cliente", "veiculo": "Veículo", "elaborador": "Elaborado por", "revisao": "Revisão",
               "projeto": "Projeto", "sp": "SP", "codigo_projeto": "Código do projeto", "especialidade": ROT_LISTA}
        st.caption(" · ".join(f"**{rot.get(k, k)}:** {v}" for k, v in meta.items()))
    t1, t2, t3 = st.tabs([f"Estrutura por kit ({(itens['tipo'] == 'KIT').sum()} kits)",
                          f"Consolidado por código ({len(cons)})", f"Alertas da importação ({len(p['alertas'])})"])
    with t1:
        vis = itens[[c for c in TIT_ITENS if c in itens.columns]].rename(columns=TIT_ITENS)
        st.dataframe(vis, hide_index=True, width="stretch", height=480,
                     column_config={"Descrição": st.column_config.TextColumn(width="large")})
    with t2:
        st.caption("Quantidade total = Σ (quantidade no kit × quantidade do kit). É este valor que é comparado com a lista do projeto.")
        st.dataframe(cons[["codigo", "descricao", "unidade_original", "qtd", "ocorrencias", "kits"]].rename(
            columns={"codigo": "Código", "descricao": "Descrição", "unidade_original": "Unid.", "qtd": "Qtd total",
                     "ocorrencias": "Ocorrências", "kits": "Kits"}), hide_index=True, width="stretch", height=480)
    with t3:
        _tabela_alertas(p["alertas"])


def _tabela_alertas(alertas: list[dict]) -> None:
    if not alertas:
        st.success("Nenhum problema de preenchimento encontrado.")
        return
    df = pd.DataFrame(alertas)
    df["tipo"] = df["tipo"].map(lambda t: ROTULOS_INCONSISTENCIA.get(t, t))
    st.dataframe(df[["severidade", "linha", "codigo", "tipo", "mensagem"]].rename(
        columns={"severidade": "Severidade", "linha": "Linha", "codigo": "Código", "tipo": "Tipo", "mensagem": "Descrição"}),
        hide_index=True, width="stretch")


def _arq(texto: str) -> str:
    return re.sub(r"[^\w]+", "_", texto or "")


def _aba_importar(db, seg_tela: str) -> None:
    st.caption("Cada importação cria uma **nova revisão**. As revisões anteriores permanecem armazenadas e continuam "
               "vinculadas às conferências em que foram usadas.")
    ver = st.session_state.get("pi_ver", 0)
    arq = st.file_uploader("Arquivo Excel do padrão", type=FORMATOS_EXCEL, key=f"pi_upl_{ver}")
    if not arq:
        return
    dados = arq.getvalue()
    aba = seletor_aba(dados, "pad", preferir="PADR")
    if not aba:
        return
    res = leitura_com_mapeamento(dados, aba, "pad")
    if res is None:
        return
    itens = res.itens
    cons = consolidar(itens)
    linha_kpis([
        ("Linhas de itens", int((itens["tipo"] == "ITEM").sum()), LARANJA, ""),
        ("Códigos distintos", len(cons), LARANJA, "comparados com os projetos"),
        ("Kits", int((itens["tipo"] == "KIT").sum()), LARANJA, ""),
        ("Alertas", len(res.alertas), "#EF6C00" if res.alertas else "#2E7D32",
         f"{sum(a['severidade'] == 'ALTA' for a in res.alertas)} de severidade alta"),
    ])
    st.write("")
    meta = res.metadados
    siglas = list(ESPECIALIDADES)
    sug = res.especialidade_sugerida if res.especialidade_sugerida in siglas else siglas[0]
    seg_arq = sugerir_segmento(arq.name, aba, meta.get("projeto", ""), meta.get("cliente", ""))
    s1, s2 = st.columns([1.2, 1.4])
    seg = s1.selectbox(f"{ROT_SEG} *", SEGMENTOS, index=SEGMENTOS.index(seg_tela), key=f"pi_seg_{aba}_{seg_tela}",
                       help="Unidade a que este padrão pertence. Cada especialidade tem seus próprios padrões LME, LMM e LMH.")
    esp = s2.selectbox(f"{ROT_LISTA} *", siglas, index=siglas.index(sug), format_func=esp_rotulo, key=f"pi_esp_{aba}")
    if seg_arq and seg_arq != seg:
        st.warning(f"O arquivo parece ser de uma unidade **{seg_arq}**, mas o padrão será salvo em **{seg}**. "
                   "Confira antes de salvar.", icon=":material/help:")
    c2, c3, c4 = st.columns([0.8, 2.4, 1.2])
    existentes = list(db.listar_padroes(esp, seg)["revisao"])
    sug_rev = meta.get("revisao", "")
    if not sug_rev or sug_rev in existentes:
        sug_rev = _proxima_revisao(existentes)
    rev = c2.text_input("Revisão *", value=sug_rev, key=f"pi_rev_{aba}_{seg}_{esp}")
    titulo = c3.text_input("Título", value=f"Padrão {seg} {esp} — {meta.get('projeto') or meta.get('cliente') or arq.name}"[:120],
                           key=f"pi_tit_{aba}_{seg}_{esp}")
    usuario = c4.text_input("Responsável", value=db.parametros().get("usuario_padrao", ""), key=f"pi_usr_{aba}")
    notas = st.text_area("Notas da revisão (o que mudou)", key=f"pi_not_{aba}", height=70)
    vig = st.checkbox("Tornar esta revisão a vigente", value=True, key=f"pi_vig_{aba}")
    dup_rev = rev.strip() in existentes
    if dup_rev:
        st.error(f"A revisão {rev} já existe para {seg} · {esp}. Revisões são imutáveis — informe uma nova revisão.")
    with st.expander("Pré-visualização da estrutura e alertas", expanded=True, icon=":material/preview:"):
        p1, p2 = st.tabs(["Estrutura", f"Alertas ({len(res.alertas)})"])
        with p1:
            st.dataframe(itens[[c for c in TIT_ITENS if c in itens.columns]].rename(columns=TIT_ITENS),
                         hide_index=True, width="stretch", height=360)
        with p2:
            _tabela_alertas(res.alertas)
    if st.button("Salvar nova revisão do padrão", type="primary", icon=":material/save:",
                 disabled=dup_rev or not rev.strip() or cons.empty):
        try:
            pid = db.salvar_padrao(esp, rev, itens, titulo=titulo, descricao=notas, arquivo=arq.name, aba=aba,
                                   hash_arquivo=res.hash_arquivo, metadados=meta, alertas=res.alertas,
                                   usuario=usuario, tornar_vigente=vig, segmento=seg)
        except ValueError as e:
            st.error(str(e))
            return
        st.session_state["pi_ver"] = ver + 1
        st.session_state["segmento_atual"] = seg
        st.toast(f"Padrão {seg} · {esp} rev. {rev} salvo (id {pid}).", icon=":material/check_circle:")
        st.rerun()


def _aba_comparar(db, seg: str) -> None:
    st.caption("Compara duas revisões do mesmo padrão: itens **incluídos**, **excluídos**, **alterados** "
               "(quantidade, unidade ou descrição) e **mantidos** — mesma legenda usada nas listas da Engenharia.")
    esp = seletor_lista("pc_esp")
    df = db.listar_padroes(esp, seg)
    if len(df) < 2:
        st.info(f"São necessárias pelo menos duas revisões cadastradas do padrão {seg} · {esp}.")
        return
    rot = {r.id: f"Rev. {r.revisao} — {r.criado_em[:10]}" for r in df.itertuples()}
    ids = list(df["id"])
    c1, c2 = st.columns(2)
    a = c1.selectbox("Revisão anterior", ids, index=1, format_func=rot.get, key=f"pc_a_{seg}_{esp}")
    b = c2.selectbox("Revisão nova", ids, index=0, format_func=rot.get, key=f"pc_b_{seg}_{esp}")
    if a == b:
        st.warning("Selecione revisões diferentes.")
        return
    par = ParametrosConferencia.de_dict(db.parametros(), db.unidades())
    res = conferir(db.itens_padrao(a), db.itens_padrao(b), [], par)
    mapa = {ST_NAO_PREVISTO: "INCLUÍDO", ST_AUSENTE: "EXCLUÍDO", ST_DIVERGENTE: "ALTERADO", ST_CONFORME: "MANTIDO"}
    it = res.itens.copy()
    it["Alteração"] = it["status"].map(mapa)
    cont = it["Alteração"].value_counts()
    linha_kpis([("Incluídos", int(cont.get("INCLUÍDO", 0)), "#2E7D32", ""),
                ("Alterados", int(cont.get("ALTERADO", 0)), "#F9A825", ""),
                ("Excluídos", int(cont.get("EXCLUÍDO", 0)), "#C62828", ""),
                ("Mantidos", int(cont.get("MANTIDO", 0)), "#607D8B", "")])
    st.write("")
    filtro = st.pills("Mostrar", ["INCLUÍDO", "ALTERADO", "EXCLUÍDO", "MANTIDO"], selection_mode="multi",
                      default=["INCLUÍDO", "ALTERADO", "EXCLUÍDO"], key="pc_f")
    vis = it[it["Alteração"].isin(filtro or [])][["Alteração", "codigo", "descricao_padrao", "descricao_projeto",
                                                  "unidade_padrao", "unidade_projeto", "qtd_padrao", "qtd_projeto", "observacoes"]]
    vis = vis.rename(columns={"codigo": "Código", "descricao_padrao": "Descrição (anterior)", "descricao_projeto": "Descrição (nova)",
                              "unidade_padrao": "Un. anterior", "unidade_projeto": "Un. nova", "qtd_padrao": "Qtd anterior",
                              "qtd_projeto": "Qtd nova", "observacoes": "Detalhe"})
    st.dataframe(vis, hide_index=True, width="stretch", height=460)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        vis.to_excel(w, index=False, sheet_name="Comparação")
    st.download_button("Exportar comparação (Excel)", buf.getvalue(),
                       f"Comparacao_{_arq(seg)}_{esp}_{rot[a].split()[1]}_x_{rot[b].split()[1]}.xlsx", icon=":material/download:")


def render() -> None:
    db = banco()
    cabecalho("Listas Padrão", secao="Cadastros", subtitulo="Padrões LME, LMM e LMH de cada especialidade, com controle de revisões. "
              "Nenhuma revisão é sobrescrita.")
    seg = seletor_segmento("pd_seg")
    quadro_padroes(db.listar_padroes(), destaque=seg)
    st.write("")
    t1, t2, t3 = st.tabs([f"Versões cadastradas · {seg}", "Importar nova revisão", "Comparar revisões"])
    with t1:
        _aba_versoes(db, seg)
    with t2:
        _aba_importar(db, seg)
    with t3:
        _aba_comparar(db, seg)

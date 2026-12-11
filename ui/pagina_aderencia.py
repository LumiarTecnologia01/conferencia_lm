"""Tela: Aderência multiprojeto (evolução da aba Consolidado)."""
from __future__ import annotations

import json

import plotly.graph_objects as go
import streamlit as st

from core import exportacao as ex
from core.aderencia import candidatos_inclusao, matriz_aderencia, resumo_aderencia
from core.config import (AD_ALTA, AD_BAIXA, AD_CONFORME, AD_MODERADA, AD_NAO_ENCONTRADO, ADERENCIA_CORES,
                         ESPECIALIDADES, FORMATOS_EXCEL)
from core.leitor_excel import consolidar

from .componentes import (GRADE, LARANJA, LAYOUT, ROT_LISTA, _titulo, banco, cabecalho, esp_rotulo, linha_kpis,
                          seletor_segmento)
from .pagina_conferencia import abas_arquivo, ler_cache

ORDEM = [AD_CONFORME, AD_BAIXA, AD_MODERADA, AD_ALTA, AD_NAO_ENCONTRADO]


def _grafico(resumo: dict) -> go.Figure:
    vals = [resumo.get(k, 0) for k in ORDEM]
    fig = go.Figure(go.Bar(x=vals, y=ORDEM, orientation="h", text=vals, textposition="outside", cliponaxis=False,
                           marker=dict(color=[ADERENCIA_CORES[k] for k in ORDEM], cornerradius=4),
                           hovertemplate="<b>%{y}</b><br>%{x} código(s)<extra></extra>"))
    fig.update_layout(**LAYOUT, height=250, title=_titulo("Códigos do padrão por nível de aderência"))
    fig.update_yaxes(autorange="reversed")
    fig.update_xaxes(showgrid=True, gridcolor=GRADE)
    return fig


def render() -> None:
    db = banco()
    cabecalho("Aderência Multiprojeto", secao="Conferência", subtitulo=
              "Mede quantos projetos utilizam cada item do padrão — mesma lógica da aba Consolidado, generalizada para N projetos.")
    seg = seletor_segmento("ad_seg")
    c1, c2 = st.columns([1.3, 2])
    esp = c1.selectbox(ROT_LISTA, list(ESPECIALIDADES), format_func=esp_rotulo, key="ad_esp")
    padroes = db.listar_padroes(esp, seg)
    if padroes.empty:
        st.warning(f"Cadastre um padrão {esp} da especialidade {seg} para usar esta análise.")
        return
    rot = {r.id: f"Rev. {r.revisao}{' (vigente)' if r.vigente else ''} · {r.titulo or ''}" for r in padroes.itertuples()}
    ids = list(padroes["id"])
    pid = c2.selectbox("Padrão de referência", ids, index=next((i for i, v in enumerate(padroes["vigente"]) if v), 0),
                       format_func=rot.get, key=f"ad_pad_{seg}_{esp}")
    origem = st.segmented_control("Origem das listas", ["Conferências registradas", "Arquivo Excel (várias abas)"],
                                  default="Conferências registradas", key="ad_origem")
    unid = json.dumps(db.unidades(), sort_keys=True)
    projetos: dict[str, set[str]] = {}
    descricoes: dict[str, str] = {}
    if origem == "Conferências registradas":
        conf = db.listar_conferencias(especialidade=esp, segmento=seg)
        if conf.empty:
            st.info(f"Nenhuma conferência {seg} · {esp} registrada.")
            return
        conf = conf.drop_duplicates(subset=["projeto"], keep="first")  # mais recente por projeto
        op = {r.id: f"{r.projeto} · rev. {r.revisao_lista or '-'} · {r.data[:10]}" for r in conf.itertuples()}
        sel = st.multiselect("Projetos (conferência mais recente de cada projeto)", list(op), default=list(op)[:10],
                             format_func=op.get, key=f"ad_proj_{seg}_{esp}")
        for cid in sel:
            c = db.conferencia(cid)
            it = c["itens"]
            presentes = it[it["status"] != "AUSENTE NO PROJETO"]
            projetos[c["projeto"]] = set(presentes["codigo"])
            descricoes.update({r.codigo: r.descricao_projeto for r in presentes.itertuples() if r.descricao_projeto})
    else:
        arq = st.file_uploader("Arquivo com as listas dos projetos (uma aba por projeto)", type=FORMATOS_EXCEL, key="ad_upl")
        if not arq:
            return
        dados = arq.getvalue()
        abas = [a for a in abas_arquivo(dados) if a["codigos"] > 0]
        sugeridas = [a["aba"] for a in abas if a["especialidade_sugerida"] == esp and a["visivel"]]
        sel = st.multiselect("Abas (projetos)", [a["aba"] for a in abas], default=sugeridas)
        for aba in sel:
            r = ler_cache(dados, aba, "", unid, 0.001)
            nome = r.metadados.get("sp") or aba
            if nome in projetos:
                nome = f"{nome} ({aba})"
            cons = consolidar(r.itens)
            projetos[nome] = set(cons["codigo"])
            descricoes.update(dict(zip(cons["codigo"], cons["descricao"])))
    if len(projetos) < 1:
        st.info("Selecione ao menos um projeto.")
        return
    pad_cons = consolidar(db.itens_padrao(pid))
    descricoes.update(dict(zip(pad_cons["codigo"], pad_cons["descricao"])))
    matriz = matriz_aderencia(list(pad_cons["codigo"]), projetos, descricoes)
    resumo = resumo_aderencia(matriz)
    minimo = st.slider("Itens fora do padrão: mostrar os presentes em pelo menos (% dos projetos)", 20, 100, 60, 10)
    cand = candidatos_inclusao(list(pad_cons["codigo"]), projetos, descricoes, minimo)

    linha_kpis([("Aderência média", f"{resumo['aderencia_media']:.1f}%", LARANJA, f"{len(projetos)} projeto(s)")] +
               [(k, resumo[k], ADERENCIA_CORES[k], "") for k in ORDEM])
    st.write("")
    g1, g2 = st.columns([1.6, 1])
    g1.plotly_chart(_grafico(resumo), width="stretch", config={"displayModeBar": False})
    with g2:
        st.markdown("**Critério de classificação**")
        st.markdown("| % de projetos | Status |\n|---|---|\n| 0% | Não Encontrado |\n| até 40% | Divergência Alta |\n"
                    "| até 60% | Divergência Moderada |\n| abaixo de 100% | Divergência Baixa |\n| 100% | Conforme |")
        st.caption("Para 5 projetos equivale a 0 / 1–2 / 3 / 4 / 5, como na planilha original.")
    info = {"segmento": seg, "especialidade": esp, "revisao_padrao": padroes.set_index("id").loc[pid, "revisao"], "projetos": list(projetos),
            "empresa": db.parametros().get("empresa", "Engenharia")}
    d1, d2, _ = st.columns([1, 1, 3])
    d1.download_button("Baixar Excel", ex.gerar_excel_aderencia(info, matriz, cand, resumo),
                       f"Aderencia_{seg}_{esp}_{info['revisao_padrao']}.xlsx".replace(" ", "_"), icon=":material/table_view:", type="primary")
    d2.download_button("Baixar PDF", ex.gerar_pdf_aderencia(info, matriz, cand, resumo),
                       f"Aderencia_{seg}_{esp}_{info['revisao_padrao']}.pdf".replace(" ", "_"), icon=":material/picture_as_pdf:")
    t1, t2 = st.tabs([f"Matriz de aderência ({len(matriz)})", f"Itens recorrentes fora do padrão ({len(cand)})"])
    with t1:
        filtro = st.pills("Status", ORDEM, selection_mode="multi", default=ORDEM, key="ad_f")
        vis = matriz[matriz["status"].isin(filtro or [])]
        st.dataframe(vis.rename(columns={"codigo": "Código", "descricao": "Descrição", "contagem": "Contagem",
                                         "percentual": "%", "status": "Status"}),
                     hide_index=True, width="stretch", height=480,
                     column_config={"%": st.column_config.ProgressColumn(format="%.0f%%", min_value=0, max_value=100)})
    with t2:
        st.caption("Itens que os projetos usam com frequência, mas que não constam no padrão — candidatos à revisão do padrão.")
        st.dataframe(cand.rename(columns={"codigo": "Código", "descricao": "Descrição", "contagem": "Contagem", "percentual": "%"}),
                     hide_index=True, width="stretch", height=420)

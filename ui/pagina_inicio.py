"""Tela: Início (Dashboard)."""
from __future__ import annotations

from datetime import datetime, timedelta

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from core.config import ESPECIALIDADES, SEGMENTOS, ST_AUSENTE, ST_CONFORME, ST_DIVERGENTE, ST_INSUMO, ST_NAO_PREVISTO, ROTULO_STATUS, STATUS_CORES

from .componentes import (CORES_ESPECIALIDADE, GRADE, LARANJA, LAYOUT, MARCADORES_ESPECIALIDADE, SERIE_NEUTRA, _titulo,
                          banco, cabecalho, cor_indice, linha_kpis, seletor_lista, seletor_segmento)
from .navegacao import PAGINAS


def _vazio() -> None:
    st.info("Ainda não há conferências registradas.", icon=":material/info:")
    st.markdown("""
**Como começar**

1. **Listas Padrão** → para cada especialidade (Clínico, Oftalmológico, Castra Móvel, Odontológico, Farmácia),
   importe os padrões LME, LMM e LMH com a revisão de cada um.
2. **Nova Conferência** → escolha a especialidade, envie a lista de materiais do projeto e execute a conferência.
3. Revise divergências, ausentes, não previstos e inconsistências; exporte em **Excel** ou **PDF**.
4. Use **Histórico** para consultar conferências anteriores e **Aderência Multiprojeto** para avaliar o padrão.
""")
    c1, c2 = st.columns(2)
    if "padroes" in PAGINAS:
        c1.page_link(PAGINAS["padroes"], label="Cadastrar listas padrão", icon=":material/library_books:")
    if "conferencia" in PAGINAS:
        c2.page_link(PAGINAS["conferencia"], label="Fazer uma conferência", icon=":material/fact_check:")


def render() -> None:
    db = banco()
    cabecalho("Painel de Conformidade", secao="Visão geral", subtitulo="Visão geral das conferências de listas de materiais × padrões de Engenharia.")
    ind = db.indicadores()
    df: pd.DataFrame = ind["conferencias"]
    if df.empty:
        _vazio()
        return
    f1, f2 = st.columns([3, 1.4])
    seg = seletor_segmento("dash_seg", todas=True, sugerido="Todas", onde=f1)
    esps = seletor_lista("dash_esp", todas=True, onde=f2, curto=True)
    df["segmento"] = df["segmento"].fillna("-")
    todas_seg = df
    if seg:
        df = df[df["segmento"] == seg]
    if esps:
        df = df[df["especialidade"] == esps]
        todas_seg = todas_seg[todas_seg["especialidade"] == esps]
    if df.empty:
        st.info("Sem conferências para este filtro.")
        return
    df = df.copy()
    df["data_dt"] = pd.to_datetime(df["data"])
    recentes = df[df["data_dt"] >= datetime.now() - timedelta(days=30)]
    chave_proj = ["projeto", "segmento", "especialidade"]
    ult = df.drop_duplicates(subset=chave_proj, keep="first")  # situação atual de cada projeto
    media = float(ult["indice_conformidade"].mean())
    linha_kpis([
        ("Conformidade média", f"{media:.1f}%", cor_indice(media), "última conferência de cada projeto"),
        ("Conferências", len(df), LARANJA, f"{len(recentes)} nos últimos 30 dias"),
        ("Projetos", df["projeto"].nunique(), LARANJA, ""),
        ("Itens analisados", int(ult["itens_padrao"].sum()), LARANJA, "itens de padrão verificados"),
        ("Divergências", int(ult["divergentes"].sum()), STATUS_CORES[ST_DIVERGENTE], ""),
        ("Itens não encontrados", int(ult["ausentes"].sum()), STATUS_CORES[ST_AUSENTE], "ausentes nos projetos"),
    ])
    st.write("")

    g1, g2 = st.columns(2)
    # conformidade por especialidade (situação atual)
    por_esp = ult.groupby("especialidade")["indice_conformidade"].mean().reindex(list(ESPECIALIDADES)).dropna()
    fig = go.Figure(go.Bar(x=por_esp.index, y=por_esp.values, text=[f"{v:.1f}%" for v in por_esp.values],
                           textposition="outside", cliponaxis=False,
                           marker=dict(color=SERIE_NEUTRA, cornerradius=4),
                           hovertemplate="<b>%{x}</b><br>%{y:.1f}% de conformidade<extra></extra>"))
    fig.update_layout(**LAYOUT, height=300, title=_titulo("Conformidade média por tipo de lista"), bargap=0.5)
    fig.update_yaxes(range=[0, 110], showgrid=True, gridcolor=GRADE, ticksuffix="%")
    g1.plotly_chart(fig, width="stretch", config={"displayModeBar": False})

    # composição dos status por especialidade
    comp = ult.groupby("especialidade")[["conformes", "divergentes", "ausentes", "nao_previstos", "insumos"]].sum().reindex(
        list(ESPECIALIDADES)).dropna(how="all")
    fig2 = go.Figure()
    for col, st_nome in [("conformes", ST_CONFORME), ("divergentes", ST_DIVERGENTE), ("ausentes", ST_AUSENTE),
                         ("nao_previstos", ST_NAO_PREVISTO), ("insumos", ST_INSUMO)]:
        fig2.add_bar(name=ROTULO_STATUS[st_nome], x=comp.index, y=comp[col], marker=dict(color=STATUS_CORES[st_nome],
                     line=dict(color="white", width=2)),
                     hovertemplate=f"<b>%{{x}}</b><br>{ROTULO_STATUS[st_nome]}: %{{y}}<extra></extra>")
    fig2.update_layout(**LAYOUT, barmode="stack", height=300, bargap=0.5,
                       title=_titulo("Itens por status (situação atual dos projetos)"),
                       legend=dict(orientation="h", y=-0.15, x=0))
    fig2.update_yaxes(showgrid=True, gridcolor=GRADE)
    g2.plotly_chart(fig2, width="stretch", config={"displayModeBar": False})

    # quadro especialidade × tipo de lista
    if seg is None:
        u = todas_seg.drop_duplicates(subset=chave_proj, keep="first")
        piv = u.pivot_table(index="segmento", columns="especialidade", values="indice_conformidade", aggfunc="mean")
        piv = piv.reindex(index=[s for s in [*SEGMENTOS, "-"] if s in piv.index],
                          columns=[e for e in ESPECIALIDADES if e in piv.columns])
        qtd = u.groupby("segmento")["projeto"].nunique()
        piv.insert(0, "Projetos", qtd.reindex(piv.index).fillna(0).astype(int))
        st.markdown("#### Conformidade média por especialidade")
        st.dataframe(piv.reset_index().rename(columns={"segmento": "Especialidade"}), hide_index=True, width="stretch",
                     column_config={e: st.column_config.ProgressColumn(f"{e} · {ESPECIALIDADES[e].split()[-1]}", format="%.1f%%",
                                                                       min_value=0, max_value=100) for e in ESPECIALIDADES})

    # evolução diária (média por dia e especialidade)
    df["dia"] = df["data_dt"].dt.normalize()
    if df["dia"].nunique() > 1:
        fig3 = go.Figure()
        for esp in ESPECIALIDADES:
            cor = CORES_ESPECIALIDADE[esp]
            d = df[df["especialidade"] == esp].groupby("dia").agg(indice=("indice_conformidade", "mean"),
                                                                  n=("id", "count")).reset_index()
            if d.empty:
                continue
            fig3.add_scatter(x=d["dia"], y=d["indice"], mode="lines+markers+text", name=esp,
                             text=[""] * (len(d) - 1) + [f"{esp} {d['indice'].iloc[-1]:.0f}%"],
                             textposition="middle right", textfont=dict(color="#3D3D3D", size=11), cliponaxis=False, line=dict(width=2, color=cor),
                             marker=dict(size=9, symbol=MARCADORES_ESPECIALIDADE[esp], line=dict(color="white", width=2)), customdata=d[["n"]],
                             hovertemplate=f"<b>{esp}</b> · %{{x|%d/%m/%Y}}<br>%{{y:.1f}}% (%{{customdata[0]}} conferência(s))<extra></extra>")
        fig3.update_layout(**LAYOUT, height=280, title=_titulo("Evolução do índice de conformidade (média diária)"), legend=dict(orientation="h", y=-0.2, x=0))
        fig3.update_yaxes(range=[0, 105], ticksuffix="%", showgrid=True, gridcolor=GRADE)
        fig3.update_xaxes(tickformat="%d/%m/%Y")
        st.plotly_chart(fig3, width="stretch", config={"displayModeBar": False})

    r1, r2 = st.columns(2)
    filtro_esp = esps
    for col, status, titulo in [(r1, ST_AUSENTE, "Itens do padrão mais vezes ausentes"),
                                (r2, ST_NAO_PREVISTO, "Itens fora do padrão mais recorrentes")]:
        rk = db.ranking_codigos(status, filtro_esp, 10, segmento=seg)
        col.markdown(f"#### {titulo}")
        if rk.empty:
            col.caption("Sem ocorrências.")
        else:
            col.dataframe(rk.rename(columns={"codigo": "Código", "descricao": "Descrição", "conferencias": "Conferências"}),
                          hide_index=True, width="stretch")

    st.markdown("#### Últimas conferências")
    ult10 = df.head(10)[["id", "data", "projeto", "segmento", "especialidade", "revisao_padrao", "indice_conformidade", "divergentes",
                         "ausentes", "nao_previstos", "insumos", "inconsistencias"]]
    st.dataframe(ult10.rename(columns={"id": "Nº", "data": "Data", "projeto": "Projeto", "segmento": "Especialidade", "especialidade": "Lista",
                                       "revisao_padrao": "Rev. padrão", "indice_conformidade": "Conformidade",
                                       "divergentes": "Divergentes", "ausentes": "Ausentes", "nao_previstos": "Não previstos", "insumos": "Insumos",
                                       "inconsistencias": "Inconsist."}),
                 hide_index=True, width="stretch",
                 column_config={"Conformidade": st.column_config.ProgressColumn(format="%.1f%%", min_value=0, max_value=100)})

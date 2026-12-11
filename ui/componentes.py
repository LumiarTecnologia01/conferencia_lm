"""Componentes visuais reutilizáveis (Streamlit) — identidade visual laranja/grafite."""
from __future__ import annotations

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from core.config import (APP_NOME, DB_PATH, ESPECIALIDADES, ROTULO_STATUS, SEGMENTOS, ST_AUSENTE, ST_CONFORME, ST_DIVERGENTE,
                         ST_INSUMO, ST_NAO_PREVISTO, STATUS_CORES)
from core.database import BancoDados

# Paleta da marca (extraída do logo)
LARANJA = "#E0881F"
LARANJA_ESC = "#D4760F"
LARANJA_CLARO = "#F1C46A"
GRAFITE = "#292929"
CINZA_TXT = "#6B6259"
BORDA = "#E6DED3"
CREME = "#FAF8F5"

CSS = f"""
<style>
  :root {{
    --lar: {LARANJA}; --lar-esc: {LARANJA_ESC}; --lar-cl: {LARANJA_CLARO};
    --graf: {GRAFITE}; --txt2: {CINZA_TXT}; --borda: {BORDA}; --creme: {CREME};
  }}
  /* faixa superior com o degradê do logo */
  [data-testid="stDecoration"] {{ background: linear-gradient(90deg, var(--lar-esc), var(--lar) 45%, var(--lar-cl)); height: 4px; }}
  header[data-testid="stHeader"] {{ background: transparent; }}
  .block-container {{ padding-top: 2.2rem; padding-bottom: 3rem; max-width: 1480px; }}
  h1, h2, h3, h4, h5 {{ color: var(--graf); letter-spacing: -0.01em; }}

  /* cabeçalho de página */
  .clm-cab {{ display:flex; align-items:flex-end; justify-content:space-between; gap:1rem;
              padding-bottom: .9rem; margin-bottom: 1.3rem; border-bottom: 1px solid var(--borda); position: relative; }}
  .clm-cab::after {{ content:""; position:absolute; left:0; bottom:-1px; width: 72px; height: 3px;
                     background: var(--lar); border-radius: 3px; }}
  .clm-eyebrow {{ font-size: .72rem; font-weight: 700; letter-spacing: .12em; text-transform: uppercase; color: var(--lar-esc); }}
  .clm-titulo {{ font-size: 1.85rem; font-weight: 750; color: var(--graf); line-height: 1.15; margin: .15rem 0 .25rem 0; }}
  .clm-sub {{ color: var(--txt2); font-size: .95rem; margin: 0; }}

  /* indicadores */
  .clm-kpi {{ background:#FFFFFF; border:1px solid var(--borda); border-radius: 12px; padding: .85rem 1rem .8rem 1rem;
              height:100%; box-shadow: 0 1px 2px rgba(41,41,41,.04), 0 4px 14px rgba(41,41,41,.04); position:relative; overflow:hidden; }}
  .clm-kpi::before {{ content:""; position:absolute; left:0; top:0; right:0; height:3px; background: var(--cor); }}
  .clm-kpi .l {{ font-size:.72rem; color: var(--txt2); text-transform: uppercase; letter-spacing:.06em; font-weight:600;
                 display:flex; align-items:center; gap:.4rem; }}
  .clm-kpi .l i {{ width:8px; height:8px; border-radius:50%; background: var(--cor); display:inline-block; flex:none; }}
  .clm-kpi .v {{ font-size: 1.75rem; font-weight: 750; color: var(--graf); line-height: 1.15; margin-top:.25rem;
                 font-variant-numeric: tabular-nums; }}
  .clm-kpi .d {{ font-size: .76rem; color: var(--txt2); margin-top: .2rem; }}

  /* etapas numeradas (Nova Conferência) */
  .clm-etapa {{ display:flex; align-items:center; gap:.7rem; margin: .3rem 0 .6rem 0; }}
  .clm-etapa .n {{ width: 28px; height: 28px; border-radius: 50%; background: var(--lar); color:#fff; font-weight:700;
                   display:flex; align-items:center; justify-content:center; font-size:.9rem; flex:none;
                   box-shadow: 0 0 0 4px rgba(224,136,31,.15); }}
  .clm-etapa .t {{ font-weight: 700; font-size: 1.05rem; color: var(--graf); }}
  .clm-etapa .s {{ color: var(--txt2); font-size: .85rem; margin-left:.2rem; }}

  /* cartões */
  .clm-card {{ background:#FFFFFF; border:1px solid var(--borda); border-radius: 12px; padding: 1rem 1.1rem;
               box-shadow: 0 1px 2px rgba(41,41,41,.04); height:100%; }}
  .clm-card .t {{ font-weight: 750; color: var(--graf); font-size: 1.15rem; }}
  .clm-card .s {{ color: var(--txt2); font-size: .84rem; }}
  .clm-badge {{ display:inline-block; padding:.12rem .55rem; border-radius:999px; font-size:.72rem; font-weight:650;
                background:#F6EFE6; color:#7A5530; border:1px solid #EADCCB; }}
  .clm-badge.ok {{ background:#FCEBD5; color:#9A5508; border-color:#F3CFA2; }}
  .clm-badge.no {{ background:#F1F1F1; color:#5F5F5F; border-color:#E3E3E3; }}

  /* barra lateral */
  [data-testid="stSidebar"] {{ border-right: 1px solid var(--borda); }}
  [data-testid="stSidebarNavLink"][aria-current="page"] {{ background: #FCEBD5 !important; }}
  [data-testid="stSidebarNavLink"][aria-current="page"] span {{ color: #9A5508 !important; font-weight: 700; }}
  [data-testid="stSidebarNavLink"]:hover {{ background: #FBF3E8 !important; }}
  [data-testid="stSidebarNavSeparator"] {{ border-color: var(--borda); }}
  [data-testid="stLogo"] {{ height: 2.6rem; max-width: 100%; }}
  .clm-side-rodape {{ font-size:.75rem; color: var(--txt2); line-height:1.4; }}
  .clm-side-rodape b {{ color: var(--graf); }}

  /* abas, expanders, tabelas */
  div[data-testid="stTabs"] button p {{ font-weight: 650; }}
  div[data-testid="stTabs"] [data-baseweb="tab-highlight"] {{ background-color: var(--lar) !important; height: 3px; }}
  div[data-testid="stExpander"] details {{ background:#FFFFFF; border-radius: 12px; }}
  div[data-testid="stDataFrame"] {{ border-radius: 10px; }}
  div[data-testid="stFileUploaderDropzone"] {{ background:#FFFFFF; border: 1.5px dashed #E3C9A6; }}
  div[data-testid="stVerticalBlockBorderWrapper"] > div > div[data-testid="stVerticalBlock"] {{ }}
  .stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"] {{ font-weight: 650; box-shadow: 0 2px 6px rgba(212,118,15,.25); }}
  /* quadro especialidade × tipo de lista */
  .clm-matriz {{ width:100%; border-collapse: separate; border-spacing:0; background:#FFF; border:1px solid var(--borda);
                 border-radius:12px; overflow:hidden; font-size:.88rem; }}
  .clm-matriz th {{ background:#FBF1E3; color:var(--graf); font-weight:700; text-align:left; padding:.55rem .8rem;
                    border-bottom:1px solid var(--borda); }}
  .clm-matriz th small {{ display:block; font-weight:500; color:var(--txt2); font-size:.74rem; }}
  .clm-matriz td {{ padding:.5rem .8rem; border-bottom:1px solid #F1ECE5; vertical-align:middle; }}
  .clm-matriz tr:last-child td {{ border-bottom:none; }}
  .clm-matriz td.seg {{ font-weight:700; color:var(--graf); white-space:nowrap; }}
  .clm-matriz td .s {{ color:var(--txt2); font-size:.74rem; margin-left:.35rem; }}
  .clm-matriz tr.ativo td {{ background:#FFF8EE; }}
  .clm-matriz tr.ativo td.seg {{ box-shadow: inset 3px 0 0 var(--lar); }}
</style>
"""


@st.cache_resource
def banco() -> BancoDados:
    return BancoDados(DB_PATH)


def aplicar_estilo() -> None:
    st.markdown(CSS, unsafe_allow_html=True)


def cabecalho(titulo: str, subtitulo: str = "", secao: str = "") -> None:
    sec = f'<div class="clm-eyebrow">{secao}</div>' if secao else ""
    st.markdown(f'<div class="clm-cab"><div>{sec}<div class="clm-titulo">{titulo}</div>'
                f'<p class="clm-sub">{subtitulo}</p></div></div>', unsafe_allow_html=True)


def etapa(numero: int, titulo: str, descricao: str = "") -> None:
    d = f'<span class="s">{descricao}</span>' if descricao else ""
    st.markdown(f'<div class="clm-etapa"><div class="n">{numero}</div><div class="t">{titulo}</div>{d}</div>',
                unsafe_allow_html=True)


def kpi(rotulo: str, valor, cor: str = GRAFITE, detalhe: str = "") -> str:
    d = f'<div class="d">{detalhe}</div>' if detalhe else ""
    return (f'<div class="clm-kpi" style="--cor:{cor}"><div class="l"><i></i>{rotulo}</div>'
            f'<div class="v">{valor}</div>{d}</div>')


def linha_kpis(cartoes: list[tuple]) -> None:
    cols = st.columns(len(cartoes))
    for c, args in zip(cols, cartoes):
        c.markdown(kpi(*args), unsafe_allow_html=True)


def cor_indice(v: float) -> str:
    return "#2E7D32" if v >= 90 else "#EF6C00" if v >= 70 else "#C62828"


def fmt_num(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "-"
    return f"{v:,.0f}".replace(",", ".") if float(v).is_integer() else f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def esp_rotulo(sigla: str) -> str:
    return f"{sigla} — {ESPECIALIDADES.get(sigla, '')}"


# Nomenclatura da interface: "Especialidade" = Clínico, Oftalmológico…; "Tipo de lista" = LME / LMM / LMH
ROT_SEG = "Especialidade"
ROT_LISTA = "Tipo de lista"
_SEG_ATUAL = "segmento_atual"


def _lembrar(chave: str) -> None:
    v = st.session_state.get(chave)
    if v and v in SEGMENTOS:
        st.session_state[_SEG_ATUAL] = v


def seletor_segmento(chave: str, todas: bool = False, sugerido: str | None = None, rotulo: str = ROT_SEG,
                     onde=None, ocultar_rotulo: bool = False) -> str | None:
    """Botões com as especialidades (Clínico, Oftalmológico…). A última escolha é lembrada entre as telas.

    Retorna o nome da especialidade, ou None quando 'Todas' está selecionado."""
    onde = onde or st
    opcoes = (["Todas"] if todas else []) + list(SEGMENTOS)
    inicial = sugerido if sugerido in opcoes else st.session_state.get(_SEG_ATUAL)
    if inicial not in opcoes:
        inicial = opcoes[0]
    v = onde.segmented_control(rotulo, opcoes, default=inicial, key=chave, on_change=_lembrar, args=(chave,),
                               label_visibility="collapsed" if ocultar_rotulo else "visible")
    if v is None:          # clique no botão já selecionado desmarca: mantém a escolha anterior
        v = inicial
    return None if v == "Todas" else v


def seletor_lista(chave: str, todas: bool = False, sugerido: str | None = None, onde=None, curto: bool = False) -> str | None:
    onde = onde or st
    opcoes = (["Todas"] if todas else []) + list(ESPECIALIDADES)
    inicial = sugerido if sugerido in opcoes else opcoes[0]
    v = onde.segmented_control(ROT_LISTA, opcoes, default=inicial, key=chave,
                               format_func=lambda x: x if x == "Todas" or curto else f"{x} · {ESPECIALIDADES[x].split()[-1]}")
    v = v or inicial
    return None if v == "Todas" else v


def quadro_padroes(padroes: pd.DataFrame, destaque: str | None = None) -> None:
    """Quadro com a revisão vigente de cada especialidade × tipo de lista."""
    cab = "".join(f"<th>{sig}<small>{nome.replace('Lista de Materiais ', '')}</small></th>" for sig, nome in ESPECIALIDADES.items())
    linhas = []
    for seg in SEGMENTOS:
        cels = []
        for sig in ESPECIALIDADES:
            df = padroes[(padroes["segmento"] == seg) & (padroes["especialidade"] == sig)]
            vig = df[df["vigente"]]
            if vig.empty:
                cels.append('<td><span class="clm-badge no">sem padrão</span></td>')
            else:
                v = vig.iloc[0]
                cels.append(f'<td><span class="clm-badge ok">rev. {v.revisao}</span>'
                            f'<span class="s">{v.total_codigos} códigos · {len(df)} versão(ões)</span></td>')
        cls = ' class="ativo"' if seg == destaque else ""
        linhas.append(f'<tr{cls}><td class="seg">{seg}</td>{"".join(cels)}</tr>')
    st.markdown(f'<table class="clm-matriz"><thead><tr><th>{ROT_SEG}</th>{cab}</tr></thead>'
                f'<tbody>{"".join(linhas)}</tbody></table>', unsafe_allow_html=True)


# ----------------------------------------------------------------- gráficos
# Nos gráficos o laranja significa apenas "Divergente"; séries neutras usam grafite.
SERIE_NEUTRA = "#4A4A4A"
CORES_ESPECIALIDADE = {"LME": "#257DE0", "LMM": "#00A888", "LMH": "#4A4A4A"}   # validadas (CVD) + marcadores distintos
MARCADORES_ESPECIALIDADE = {"LME": "circle", "LMM": "square", "LMH": "diamond"}

LAYOUT = dict(margin=dict(l=10, r=16, t=40, b=10), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
              font=dict(family="Segoe UI, Inter, sans-serif", size=12, color="#3D3D3D"),
              hoverlabel=dict(bgcolor="white", bordercolor=BORDA, font=dict(color=GRAFITE)))
GRADE = "#ECE6DE"


def _titulo(texto: str) -> dict:
    return dict(text=texto, font=dict(size=14, color=GRAFITE), x=0, xanchor="left")


def grafico_status(resumo: dict, altura: int = 260) -> go.Figure:
    rot = [ST_CONFORME, ST_DIVERGENTE, ST_AUSENTE, ST_NAO_PREVISTO, ST_INSUMO]
    vals = [resumo.get("conformes", 0), resumo.get("divergentes", 0), resumo.get("ausentes", 0), resumo.get("nao_previstos", 0),
            resumo.get("insumos", 0)]
    fig = go.Figure(go.Bar(
        x=vals, y=[ROTULO_STATUS[r] for r in rot], orientation="h",
        marker=dict(color=[STATUS_CORES[r] for r in rot], line=dict(width=0), cornerradius=4),
        text=vals, textposition="outside", cliponaxis=False,
        hovertemplate="<b>%{y}</b><br>%{x} item(ns)<extra></extra>"))
    fig.update_layout(**LAYOUT, height=altura, title=_titulo("Itens por status"), bargap=0.38)
    fig.update_xaxes(showgrid=True, gridcolor=GRADE, zeroline=True, zerolinecolor="#C9C1B6")
    fig.update_yaxes(autorange="reversed")
    return fig


def grafico_divergencias(resumo: dict, altura: int = 260) -> go.Figure:
    rot = ["Quantidade", "Unidade", "Descrição"]
    vals = [resumo.get("div_quantidade", 0), resumo.get("div_unidade", 0), resumo.get("div_descricao", 0)]
    fig = go.Figure(go.Bar(x=rot, y=vals, marker=dict(color=STATUS_CORES[ST_DIVERGENTE], cornerradius=4),
                           text=vals, textposition="outside", cliponaxis=False,
                           hovertemplate="<b>Divergência de %{x}</b><br>%{y} item(ns)<extra></extra>"))
    fig.update_layout(**LAYOUT, height=altura, title=_titulo("Divergências por tipo"), bargap=0.5)
    fig.update_yaxes(showgrid=True, gridcolor=GRADE, rangemode="tozero")
    return fig


def rodape_sidebar() -> None:
    with st.sidebar:
        st.markdown("---")
        st.caption(f"{APP_NOME}\n\nBanco de dados local:\n`{DB_PATH}`")

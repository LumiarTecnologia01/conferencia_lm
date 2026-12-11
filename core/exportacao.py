"""Relatórios em Excel (OpenPyXL) e PDF (ReportLab)."""
from __future__ import annotations

import io
from pathlib import Path
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.graphics.charts.barcharts import HorizontalBarChart
from reportlab.graphics.shapes import Drawing, String
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

from .config import (ADERENCIA_CORES, APP_NOME, ESPECIALIDADES, ST_AUSENTE, ST_CONFORME, ST_DIVERGENTE,
                     ST_INSUMO, ST_NAO_PREVISTO, ROTULO_STATUS, STATUS_CORES)
from .visoes import COLUNAS_PADRAO, COLUNAS_PROJETO, LARGURAS, TITULOS, preparar

AZUL = "292929"          # grafite (texto do logo) — cabeçalhos de tabela
AZUL_CLARO = "FBF1E3"    # creme alaranjado — rótulos
LARANJA = "D4760F"       # laranja da marca (aprofundado p/ contraste)
LARANJA_LOGO = "E0881F"
LOGO = Path(__file__).resolve().parent.parent / "assets" / "logo@2x.png"
CINZA = "F5F7FA"
BORDA = "D0D7DE"

_fino = Side(style="thin", color=BORDA)
BORDA_FINA = Border(left=_fino, right=_fino, top=_fino, bottom=_fino)
CAB_FILL = PatternFill("solid", fgColor=AZUL)
CAB_FONT = Font(bold=True, color="FFFFFF", size=10)
ZEBRA = PatternFill("solid", fgColor=CINZA)

STATUS_FILL = {k: PatternFill("solid", fgColor=v.lstrip("#") + "") for k, v in {
    ST_CONFORME: "#E8F5E9", ST_DIVERGENTE: "#FFF3E0", ST_AUSENTE: "#FFEBEE", ST_NAO_PREVISTO: "#F3E5F5",
    ST_INSUMO: "#EEEEEE"}.items()}
SEV_FILL = {"ALTA": PatternFill("solid", fgColor="FFEBEE"), "MÉDIA": PatternFill("solid", fgColor="FFF3E0"),
            "BAIXA": PatternFill("solid", fgColor="E3F2FD"), "INFO": PatternFill("solid", fgColor="F5F5F5")}


def _fmt_num(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, float):
        return f"{v:,.4f}".rstrip("0").rstrip(".").replace(",", "X").replace(".", ",").replace("X", ".")
    return str(v)


# =========================================================================== EXCEL
def _tabela_excel(ws, df: pd.DataFrame, chaves: list[str], linha: int = 1, coluna_status: str | None = None,
                  coluna_sev: str | None = None) -> int:
    """Escreve df (com colunas já tituladas) a partir de `linha`. Retorna próxima linha livre."""
    for j, (chave, titulo) in enumerate(zip(chaves, df.columns), 1):
        c = ws.cell(row=linha, column=j, value=titulo)
        c.fill, c.font, c.border = CAB_FILL, CAB_FONT, BORDA_FINA
        if chave in COLUNAS_PROJETO:
            c.fill = PatternFill("solid", fgColor=LARANJA)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = LARGURAS.get(chave, 14)
    ws.row_dimensions[linha].height = 30
    for i, row in enumerate(df.itertuples(index=False), linha + 1):
        for j, v in enumerate(row, 1):
            if isinstance(v, float) and pd.isna(v):
                v = None
            c = ws.cell(row=i, column=j, value=v)
            c.border = BORDA_FINA
            c.alignment = Alignment(vertical="top", wrap_text=isinstance(v, str) and len(v) > 25)
            chave = chaves[j - 1]
            if chave in ("qtd_padrao", "qtd_projeto", "dif_qtd", "qtd_somada"):
                c.number_format = "#,##0.####"
            elif chave == "dif_pct":
                c.number_format = '0.0"%"'
            elif chave == "similaridade_desc":
                c.number_format = "0%"
            if (i - linha) % 2 == 0:
                c.fill = ZEBRA
        if coluna_status:
            st = row[chaves.index(coluna_status)]
            if st in STATUS_FILL:
                ws.cell(row=i, column=chaves.index(coluna_status) + 1).fill = STATUS_FILL[st]
        if coluna_sev:
            sv = row[chaves.index(coluna_sev)]
            if sv in SEV_FILL:
                ws.cell(row=i, column=chaves.index(coluna_sev) + 1).fill = SEV_FILL[sv]
    fim = linha + len(df)
    if len(df):
        ws.auto_filter.ref = f"A{linha}:{get_column_letter(len(chaves))}{fim}"
    ws.freeze_panes = ws.cell(row=linha + 1, column=2)
    return fim + 2


def _logo_excel(ws, celula: str) -> None:
    if LOGO.exists():
        try:
            from openpyxl.drawing.image import Image as XLImage
            img = XLImage(str(LOGO))
            img.height, img.width = 44, int(44 * img.width / img.height)
            ws.add_image(img, celula)
        except Exception:  # Pillow ausente: segue sem logo
            pass


def _cabecalho_excel(ws, titulo: str, subtitulo: str, n_col: int = 8):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_col)
    c = ws.cell(row=1, column=1, value=titulo)
    c.font = Font(bold=True, size=15, color=AZUL)
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 40
    for j in range(1, n_col + 1):
        ws.cell(row=1, column=j).border = Border(bottom=Side(style="thick", color=LARANJA_LOGO))
    s = ws.cell(row=2, column=1, value=subtitulo)
    s.font = Font(italic=True, size=9, color="555555")
    s.fill = PatternFill("solid", fgColor=AZUL_CLARO)
    s.alignment = Alignment(indent=1)


def _pares_excel(ws, pares: list[tuple[str, object]], linha: int, coluna: int = 1) -> int:
    for k, v in pares:
        a = ws.cell(row=linha, column=coluna, value=k)
        a.font = Font(bold=True, color=AZUL)
        a.fill = PatternFill("solid", fgColor=AZUL_CLARO)
        a.border = BORDA_FINA
        b = ws.cell(row=linha, column=coluna + 1, value=v)
        b.border = BORDA_FINA
        b.alignment = Alignment(wrap_text=True, vertical="top")
        linha += 1
    return linha + 1


def _info_pares(info: dict) -> list[tuple[str, object]]:
    esp = info.get("especialidade", "")
    par = info.get("parametros") or {}
    return [
        ("Projeto", f"{info.get('projeto', '')} {('— ' + info['projeto_nome']) if info.get('projeto_nome') else ''}".strip()),
        ("Cliente", info.get("cliente") or ""),
        ("Especialidade", info.get("segmento") or "-"),
        ("Tipo de lista", f"{esp} — {ESPECIALIDADES.get(esp, '')}"),
        ("Lista conferida", f"{info.get('arquivo', '')} / aba '{info.get('aba', '')}' — revisão {info.get('revisao_lista') or '-'}"),
        ("Padrão utilizado", f"{info.get('segmento') or ''} · {esp} revisão {info.get('revisao_padrao', '')} {('— ' + info['titulo_padrao']) if info.get('titulo_padrao') else ''}"),
        ("Data da conferência", info.get("data", "")),
        ("Responsável", info.get("usuario") or "-"),
        ("Critérios", f"Tolerância qtd: {par.get('tolerancia_qtd_pct', 0)}% / {par.get('tolerancia_qtd_abs', 0)} un. — "
                      f"Similaridade mínima de descrição: {float(par.get('limiar_descricao', 0.85)):.0%}"),
        ("Nº da conferência", info.get("id") or "-"),
    ]


def _indicadores(resumo: dict) -> list[tuple[str, object]]:
    return [
        ("Índice de conformidade", f"{resumo.get('indice_conformidade', 0):.1f}%"),
        ("Cobertura do padrão (itens presentes)", f"{resumo.get('indice_cobertura', 0):.1f}%"),
        ("Itens no padrão", resumo.get("itens_padrao", 0)),
        ("Itens na lista do projeto", resumo.get("itens_projeto", 0)),
        ("Itens analisados", resumo.get("itens_analisados", 0)),
        ("Conformes", resumo.get("conformes", 0)),
        ("Divergentes", resumo.get("divergentes", 0)),
        ("   • de quantidade", resumo.get("div_quantidade", 0)),
        ("   • de unidade", resumo.get("div_unidade", 0)),
        ("   • de descrição", resumo.get("div_descricao", 0)),
        ("Quantidade não verificável", resumo.get("qtd_nao_verificavel", 0)),
        ("Ausentes no projeto", resumo.get("ausentes", 0)),
        ("Não previstos no padrão (exceto insumos)", resumo.get("nao_previstos", 0)),
        ("Insumos (fora do padrão, na base de insumos)", resumo.get("insumos", 0)),
        ("Códigos duplicados", resumo.get("duplicados", 0)),
        ("Inconsistências de preenchimento", resumo.get("inconsistencias", 0)),
        ("   • de severidade alta", resumo.get("inconsistencias_alta", 0)),
    ]


def gerar_excel_conferencia(info: dict, itens: pd.DataFrame, duplicados: pd.DataFrame,
                            inconsistencias: pd.DataFrame, resumo: dict) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumo"
    _cabecalho_excel(ws, "RELATÓRIO DE CONFERÊNCIA — LISTA DE MATERIAIS × PADRÃO",
                     f"{info.get('empresa', 'Engenharia')} · {APP_NOME} · gerado em {datetime.now():%d/%m/%Y %H:%M}", 6)
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 80
    _logo_excel(ws, "D1")
    lin = _pares_excel(ws, _info_pares(info), 4)
    ws.cell(row=lin, column=1, value="INDICADORES").font = Font(bold=True, size=12, color=AZUL)
    lin = _pares_excel(ws, _indicadores(resumo), lin + 1)
    # distribuição para gráfico
    ws.cell(row=lin, column=1, value="DISTRIBUIÇÃO POR STATUS").font = Font(bold=True, size=12, color=AZUL)
    ini = lin + 1
    dist = [("Status", "Itens"), (ST_CONFORME, resumo.get("conformes", 0)), (ST_DIVERGENTE, resumo.get("divergentes", 0)),
            (ST_AUSENTE, resumo.get("ausentes", 0)), (ST_NAO_PREVISTO, resumo.get("nao_previstos", 0)),
            (ST_INSUMO, resumo.get("insumos", 0))]
    for i, (a, b) in enumerate(dist):
        ca, cb = ws.cell(row=ini + i, column=1, value=a), ws.cell(row=ini + i, column=2, value=b)
        ca.border = cb.border = BORDA_FINA
        if i == 0:
            ca.fill = cb.fill = CAB_FILL
            ca.font = cb.font = CAB_FONT
        else:
            ca.fill = STATUS_FILL.get(a, ZEBRA)
        cb.alignment = Alignment(horizontal="left")
    graf = BarChart()
    graf.type = "bar"
    graf.style = 10
    graf.title = "Itens por status"
    graf.legend = None
    graf.height, graf.width = 6.5, 14
    graf.add_data(Reference(ws, min_col=2, min_row=ini, max_row=ini + 5), titles_from_data=True)
    graf.set_categories(Reference(ws, min_col=1, min_row=ini + 1, max_row=ini + 5))
    ws.add_chart(graf, f"D{ini - 14 if ini > 20 else ini}")
    ws.sheet_view.showGridLines = False

    abas = [("Divergências", "divergencias", None, None), ("Ausentes no Projeto", "ausentes", None, None),
            ("Não Previstos", "nao_previstos", None, None), ("Insumos", "insumos", None, None),
            ("Duplicados", "duplicados", None, None),
            ("Inconsistências", "inconsistencias", None, "severidade"), ("Conformes", "conformes", None, None),
            ("Todos os Itens", "todos", "status", None)]
    for nome, visao, col_st, col_sev in abas:
        w = wb.create_sheet(nome)
        df = preparar(itens, visao, duplicados, inconsistencias, titulos=False)
        chaves = list(df.columns)
        _cabecalho_excel(w, f"{nome.upper()} — {info.get('projeto', '')} · {info.get('segmento') or ''} · {info.get('especialidade', '')}",
                         f"Padrão {info.get('especialidade', '')} rev. {info.get('revisao_padrao', '')} · {len(df)} registro(s) · "
                         "cabeçalho GRAFITE \"Padrão:\" = valor da lista padrão · cabeçalho LARANJA \"Projeto:\" = valor da lista conferida",
                         max(len(chaves), 4))
        df.columns = [TITULOS.get(c, c) for c in chaves]
        if df.empty:
            w.cell(row=4, column=1, value="Nenhum registro.").font = Font(italic=True, color="777777")
            for j, chave in enumerate(chaves, 1):
                w.column_dimensions[get_column_letter(j)].width = LARGURAS.get(chave, 14)
            continue
        _tabela_excel(w, df, chaves, 4, col_st, col_sev)
        w.sheet_view.showGridLines = False
        w.page_setup.orientation = "landscape"
        w.page_setup.fitToWidth = 1
        w.print_title_rows = "4:4"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def gerar_excel_padrao(padrao: dict, itens: pd.DataFrame, consolidado: pd.DataFrame) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Estrutura (kits)"
    cols = ["linha", "tipo", "kit_codigo", "codigo", "descricao", "unidade_original", "qtd", "kit_qtd", "qtd_total", "observacao"]
    tit = {"linha": "Linha", "tipo": "Tipo", "kit_codigo": "Kit", "codigo": "Código", "descricao": "Descrição",
           "unidade_original": "Unidade", "qtd": "Qtd no Kit", "kit_qtd": "Qtd Kit", "qtd_total": "Qtd Total",
           "observacao": "Observação"}
    _cabecalho_excel(ws, f"PADRÃO {padrao.get('segmento') or ''} · {padrao['especialidade']} — REVISÃO {padrao['revisao']}",
                     f"{padrao.get('titulo') or ''} · importado em {padrao.get('criado_em', '')} · arquivo {padrao.get('arquivo', '')}", len(cols))
    df = itens[[c for c in cols if c in itens.columns]].copy()
    chaves = list(df.columns)
    df.columns = [tit[c] for c in chaves]
    larg = {"linha": 7, "tipo": 8, "kit_codigo": 16, "codigo": 18, "descricao": 70, "unidade_original": 9,
            "qtd": 10, "kit_qtd": 9, "qtd_total": 10, "observacao": 30}
    LARGURAS_LOC = {**LARGURAS, **larg}
    _tabela_excel_local(ws, df, chaves, LARGURAS_LOC)
    for i, t in enumerate(itens["tipo"], 5):
        if t == "KIT":
            for j in range(1, len(chaves) + 1):
                ws.cell(row=i, column=j).fill = PatternFill("solid", fgColor="D9E2EC")
                ws.cell(row=i, column=j).font = Font(bold=True)
    w2 = wb.create_sheet("Consolidado por código")
    c2 = ["codigo", "descricao", "unidade_original", "qtd", "ocorrencias", "kits"]
    t2 = {"codigo": "Código", "descricao": "Descrição", "unidade_original": "Unidade", "qtd": "Qtd Total",
          "ocorrencias": "Ocorrências", "kits": "Kits"}
    _cabecalho_excel(w2, f"PADRÃO {padrao.get('segmento') or ''} · {padrao['especialidade']} REV. {padrao['revisao']} — QUANTIDADES CONSOLIDADAS",
                     "Quantidade total = Σ (quantidade no kit × quantidade do kit)", len(c2))
    d2 = consolidado[c2].copy()
    d2.columns = [t2[c] for c in c2]
    _tabela_excel_local(w2, d2, c2, {**LARGURAS, "descricao": 70, "unidade_original": 9, "qtd": 11, "kits": 50})
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _tabela_excel_local(ws, df, chaves, larguras):
    _tabela_excel(ws, df, chaves, 4)
    for j, ch in enumerate(chaves, 1):
        ws.column_dimensions[get_column_letter(j)].width = larguras.get(ch, 14)


def gerar_excel_aderencia(info: dict, matriz: pd.DataFrame, candidatos: pd.DataFrame, resumo: dict) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Aderência"
    n = len(matriz.columns)
    _cabecalho_excel(ws, f"ADERÊNCIA AO PADRÃO — {info.get('segmento') or ''} · {info.get('especialidade', '')} rev. {info.get('revisao_padrao', '')}",
                     f"{len(info.get('projetos', []))} projeto(s) · gerado em {datetime.now():%d/%m/%Y %H:%M} · "
                     "0% Não Encontrado | ≤40% Div. Alta | ≤60% Div. Moderada | <100% Div. Baixa | 100% Conforme", n)
    df = matriz.copy()
    chaves = list(df.columns)
    df.columns = [TITULOS.get(c, c.capitalize() if c in ("contagem", "percentual") else c) for c in chaves]
    _tabela_excel(ws, df, chaves, 4)
    ws.column_dimensions["B"].width = 55
    for j in range(3, n - 2):
        ws.column_dimensions[get_column_letter(j)].width = 14
        for i in range(5, 5 + len(df)):
            ws.cell(row=i, column=j).alignment = Alignment(horizontal="center")
    st_col = n
    ws.column_dimensions[get_column_letter(st_col)].width = 22
    for i in range(5, 5 + len(df)):
        c = ws.cell(row=i, column=st_col)
        cor = ADERENCIA_CORES.get(c.value)
        if cor:
            c.fill = PatternFill("solid", fgColor=cor.lstrip("#"))
            c.font = Font(color="FFFFFF", bold=True)
    letra = get_column_letter(n - 1)
    ws.conditional_formatting.add(f"C5:{get_column_letter(n - 3)}{4 + len(df)}",
                                  CellIsRule(operator="equal", formula=['"X"'], fill=PatternFill("solid", fgColor="E8F5E9")))
    _ = letra
    w2 = wb.create_sheet("Resumo")
    _cabecalho_excel(w2, "RESUMO DA ADERÊNCIA", "", 4)
    w2.column_dimensions["A"].width = 40
    w2.column_dimensions["B"].width = 50
    pares = [(k, v) for k, v in resumo.items()]
    pares += [("Projetos analisados", ", ".join(info.get("projetos", [])))]
    _pares_excel(w2, [(k.replace("_", " ").capitalize() if k.islower() else k, v) for k, v in pares], 4)
    if candidatos is not None and not candidatos.empty:
        w3 = wb.create_sheet("Candidatos ao Padrão")
        _cabecalho_excel(w3, "ITENS RECORRENTES FORA DO PADRÃO (candidatos à inclusão)", "", len(candidatos.columns))
        d3 = candidatos.copy()
        ch3 = list(d3.columns)
        d3.columns = [TITULOS.get(c, c.capitalize() if c in ("contagem", "percentual") else c) for c in ch3]
        _tabela_excel(w3, d3, ch3, 4)
        w3.column_dimensions["B"].width = 55
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# =========================================================================== PDF
_estilos = getSampleStyleSheet()
EST_TIT = ParagraphStyle("tit", parent=_estilos["Title"], fontSize=17, textColor=colors.HexColor("#" + AZUL),
                         alignment=0, spaceAfter=2)
EST_SUB = ParagraphStyle("sub", parent=_estilos["Normal"], fontSize=9, textColor=colors.HexColor("#555555"))
EST_H2 = ParagraphStyle("h2", parent=_estilos["Heading2"], fontSize=12.5, textColor=colors.HexColor("#" + LARANJA),
                        spaceBefore=10, spaceAfter=5)
EST_CEL = ParagraphStyle("cel", parent=_estilos["Normal"], fontSize=7.2, leading=8.6)
EST_CEL_B = ParagraphStyle("celb", parent=EST_CEL, fontName="Helvetica-Bold")
EST_CAB = ParagraphStyle("cab", parent=EST_CEL, fontName="Helvetica-Bold", textColor=colors.white, alignment=TA_CENTER)
EST_KPI_V = ParagraphStyle("kv", parent=_estilos["Normal"], fontSize=17, leading=20, alignment=TA_CENTER,
                           fontName="Helvetica-Bold")
EST_KPI_L = ParagraphStyle("kl", parent=_estilos["Normal"], fontSize=7.5, alignment=TA_CENTER,
                           textColor=colors.HexColor("#555555"))

PDF_COLS = {  # proporções de largura
    "resumo_divergencia": 3.0, "presenca": 1.2, "codigo": 1.25, "status": 1.5, "tipo_divergencia": 1.1, "descricao_padrao": 3.2, "descricao_projeto": 3.2,
    "unidade_padrao": 0.7, "unidade_projeto": 0.7, "qtd_padrao": 0.7, "qtd_projeto": 0.7, "dif_qtd": 0.8,
    "dif_pct": 0.6, "similaridade_desc": 0.6, "kits_padrao": 1.6, "observacoes": 2.6, "linhas_projeto": 0.8,
    "status_origem": 0.7, "fornecimento_cliente": 0.6, "codigo_sugerido": 1.2, "verificacao_qtd": 0.9,
    "descricao": 3.5, "ocorrencias": 0.7, "linhas": 1.2, "qtd_somada": 0.7, "unidades_distintas": 0.9,
    "no_padrao": 0.7, "severidade": 0.7, "origem": 0.7, "linha": 0.5, "tipo": 1.4, "mensagem": 5.0,
    "contagem": 0.7, "percentual": 0.7,
}

PDF_VISOES = {
    "divergencias": ["codigo", "resumo_divergencia", "descricao_padrao", "unidade_padrao", "qtd_padrao",
                     "descricao_projeto", "unidade_projeto", "qtd_projeto"],
    "ausentes": ["codigo", "descricao_padrao", "unidade_padrao", "qtd_padrao", "kits_padrao", "observacoes"],
    "insumos": ["codigo", "descricao_projeto", "unidade_projeto", "qtd_projeto", "descricao_insumo", "giro_insumo",
                "observacoes"],
    "nao_previstos": ["codigo", "descricao_projeto", "unidade_projeto", "qtd_projeto", "status_origem",
                      "codigo_sugerido", "observacoes"],
    "duplicados": ["codigo", "descricao", "ocorrencias", "linhas", "qtd_somada", "unidades_distintas", "no_padrao"],
    "inconsistencias": ["severidade", "linha", "codigo", "tipo", "mensagem"],
    "conformes": ["codigo", "descricao_padrao", "unidade_padrao", "qtd_padrao", "qtd_projeto", "verificacao_qtd"],
}


def _rodape(titulo: str):
    def desenhar(canvas, doc):
        canvas.saveState()
        w, h = doc.pagesize
        canvas.setFillColor(colors.HexColor("#" + LARANJA))
        canvas.rect(0, h - 0.32 * cm, w * 0.45, 0.32 * cm, fill=1, stroke=0)
        canvas.setFillColor(colors.HexColor("#" + LARANJA_LOGO))
        canvas.rect(w * 0.45, h - 0.32 * cm, w * 0.35, 0.32 * cm, fill=1, stroke=0)
        canvas.setFillColor(colors.HexColor("#F1C46A"))
        canvas.rect(w * 0.80, h - 0.32 * cm, w * 0.20, 0.32 * cm, fill=1, stroke=0)
        if LOGO.exists():
            alt = 0.95 * cm
            canvas.drawImage(str(LOGO), w - doc.rightMargin - alt * 195 / 51, h - 1.55 * cm, height=alt,
                             width=alt * 195 / 51, mask="auto")
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(colors.HexColor("#666666"))
        canvas.drawString(doc.leftMargin, 0.7 * cm, f"{APP_NOME} — {titulo}")
        canvas.drawRightString(w - doc.rightMargin, 0.7 * cm,
                               f"Emitido em {datetime.now():%d/%m/%Y %H:%M} · Página {doc.page}")
        canvas.setStrokeColor(colors.HexColor("#" + BORDA))
        canvas.line(doc.leftMargin, 1.0 * cm, w - doc.rightMargin, 1.0 * cm)
        canvas.restoreState()
    return desenhar


def _tabela_pdf(df: pd.DataFrame, chaves: list[str], largura_total: float, cor_coluna: dict | None = None) -> Table:
    pesos = [PDF_COLS.get(c, 1.0) for c in chaves]
    soma = sum(pesos)
    larguras = [largura_total * p / soma for p in pesos]
    dados = [[Paragraph(TITULOS.get(c, c.capitalize()), EST_CAB) for c in chaves]]
    for row in df.itertuples(index=False):
        linha = []
        for c, v in zip(chaves, row):
            if c in ("qtd_padrao", "qtd_projeto", "dif_qtd", "qtd_somada"):
                txt = _fmt_num(v)
            elif c == "similaridade_desc":
                txt = "" if v is None or pd.isna(v) else f"{v:.0%}"
            elif c == "linha":
                txt = "" if v is None or pd.isna(v) else str(int(v))
            else:
                txt = "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)
            txt = txt.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            linha.append(Paragraph(txt, EST_CEL_B if c == "codigo" else EST_CEL))
        dados.append(linha)
    t = Table(dados, colWidths=larguras, repeatRows=1)
    estilo = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + AZUL)),
        *[("BACKGROUND", (j, 0), (j, 0), colors.HexColor("#" + LARANJA)) for j, c in enumerate(chaves) if c in COLUNAS_PROJETO],
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#" + BORDA)),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#" + CINZA)]),
        ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
    ]
    if cor_coluna:
        col, mapa = cor_coluna["coluna"], cor_coluna["cores"]
        if col in chaves:
            j = chaves.index(col)
            for i, v in enumerate(df[col], 1):
                if v in mapa:
                    estilo.append(("BACKGROUND", (j, i), (j, i), colors.HexColor(mapa[v])))
    t.setStyle(TableStyle(estilo))
    return t


def _kpis_pdf(cartoes: list[tuple[str, str, str]], largura: float) -> Table:
    celulas = [[Paragraph(f'<font color="{cor}">{valor}</font>', EST_KPI_V) for valor, _, cor in cartoes],
               [Paragraph(rot, EST_KPI_L) for _, rot, _ in cartoes]]
    t = Table(celulas, colWidths=[largura / len(cartoes)] * len(cartoes))
    t.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#" + BORDA)),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.white),
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#" + AZUL_CLARO)),
        ("TOPPADDING", (0, 0), (-1, 0), 8), ("BOTTOMPADDING", (0, 1), (-1, 1), 8),
    ]))
    return t


def _grafico_status(resumo: dict, largura: float) -> Drawing:
    rot = [ST_INSUMO, ST_NAO_PREVISTO, ST_AUSENTE, ST_DIVERGENTE, ST_CONFORME]
    vals = [resumo.get("insumos", 0), resumo.get("nao_previstos", 0), resumo.get("ausentes", 0), resumo.get("divergentes", 0),
            resumo.get("conformes", 0)]
    d = Drawing(largura, 4.2 * cm)
    g = HorizontalBarChart()
    g.x, g.y, g.width, g.height = 4.2 * cm, 0.3 * cm, largura - 6 * cm, 3.6 * cm
    g.data = [vals]
    g.categoryAxis.categoryNames = [ROTULO_STATUS[r] for r in rot]
    g.categoryAxis.labels.fontSize = 7.5
    g.valueAxis.valueMin = 0
    g.valueAxis.labels.fontSize = 7
    g.barWidth = 0.6 * cm
    g.bars[0].fillColor = colors.HexColor("#" + AZUL)
    g.bars.strokeColor = None
    g.valueAxis.gridStrokeColor = colors.HexColor("#E7E7E7")
    for i, r in enumerate(rot):
        g.bars[(0, i)].fillColor = colors.HexColor(STATUS_CORES[r])
    g.barLabelFormat = "%d"
    g.barLabels.fontSize = 7.5
    g.barLabels.nudge = 8
    d.add(g)
    d.add(String(0, 4.0 * cm, "Itens por status", fontSize=8.5, fillColor=colors.HexColor("#555555")))
    return d


def gerar_pdf_conferencia(info: dict, itens: pd.DataFrame, duplicados: pd.DataFrame,
                          inconsistencias: pd.DataFrame, resumo: dict, incluir_conformes: bool = False) -> bytes:
    buf = io.BytesIO()
    titulo = f"Conferência {info.get('projeto', '')} · {info.get('segmento') or ''} · {info.get('especialidade', '')}"
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.2 * cm, rightMargin=1.2 * cm,
                            topMargin=1.9 * cm, bottomMargin=1.3 * cm, title=titulo, author=info.get("empresa", ""))
    L = doc.width
    els = [Paragraph("Relatório de Conferência de Lista de Materiais", EST_TIT),
           Paragraph(f"{info.get('empresa', 'Engenharia')} · Lista do projeto × Padrão de Engenharia", EST_SUB),
           Spacer(1, 8)]
    pares = _info_pares(info)
    meio = (len(pares) + 1) // 2
    blocos = []
    for a, b in zip(pares[:meio], pares[meio:] + [("", "")]):
        blocos.append([Paragraph(f"<b>{a[0]}</b>", EST_CEL), Paragraph(str(a[1]), EST_CEL),
                       Paragraph(f"<b>{b[0]}</b>", EST_CEL), Paragraph(str(b[1]), EST_CEL)])
    tm = Table(blocos, colWidths=[L * 0.13, L * 0.37, L * 0.13, L * 0.37])
    tm.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#" + BORDA)),
                            ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#" + AZUL_CLARO)),
                            ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#" + AZUL_CLARO)),
                            ("VALIGN", (0, 0), (-1, -1), "TOP")]))
    els += [tm, Spacer(1, 10)]
    ic = resumo.get("indice_conformidade", 0)
    cor_ic = "#2E7D32" if ic >= 90 else "#EF6C00" if ic >= 70 else "#C62828"
    els.append(_kpis_pdf([
        (f"{ic:.1f}%", "Índice de conformidade", cor_ic),
        (str(resumo.get("itens_analisados", 0)), "Itens analisados", "#292929"),
        (str(resumo.get("conformes", 0)), "Conformes", STATUS_CORES[ST_CONFORME]),
        (str(resumo.get("divergentes", 0)), "Divergentes", STATUS_CORES[ST_DIVERGENTE]),
        (str(resumo.get("ausentes", 0)), "Ausentes no projeto", STATUS_CORES[ST_AUSENTE]),
        (str(resumo.get("nao_previstos", 0)), "Não previstos", STATUS_CORES[ST_NAO_PREVISTO]),
        (str(resumo.get("insumos", 0)), "Insumos", STATUS_CORES[ST_INSUMO]),
        (str(resumo.get("duplicados", 0)), "Duplicados", "#455A64"),
        (str(resumo.get("inconsistencias", 0)), "Inconsistências", "#455A64"),
    ], L))
    els.append(Spacer(1, 8))
    det = (f"Divergências: <b>{resumo.get('div_quantidade', 0)}</b> de quantidade · <b>{resumo.get('div_unidade', 0)}</b> de unidade · "
           f"<b>{resumo.get('div_descricao', 0)}</b> de descrição &nbsp;|&nbsp; Quantidade não verificável: "
           f"<b>{resumo.get('qtd_nao_verificavel', 0)}</b> &nbsp;|&nbsp; Cobertura do padrão: <b>{resumo.get('indice_cobertura', 0):.1f}%</b> "
           f"&nbsp;|&nbsp; Inconsistências de severidade alta: <b>{resumo.get('inconsistencias_alta', 0)}</b>")
    els.append(Paragraph(det, EST_SUB))
    els.append(_grafico_status(resumo, L))

    secoes = [("1. Divergências", "divergencias"), ("2. Itens ausentes no projeto", "ausentes"),
              ("3. Itens não previstos no padrão (exceto insumos)", "nao_previstos"),
              ("4. Insumos (fora do padrão, cadastrados na base de insumos)", "insumos"),
              ("5. Códigos duplicados na lista", "duplicados"), ("6. Inconsistências de preenchimento", "inconsistencias")]
    if incluir_conformes:
        secoes.append(("7. Itens conformes", "conformes"))
    els.append(PageBreak())
    for titulo_sec, visao in secoes:
        df = preparar(itens, visao, duplicados, inconsistencias, titulos=False)
        chaves = [c for c in PDF_VISOES[visao] if c in df.columns]
        cab = Paragraph(f"{titulo_sec} <font size=9 color='#777777'>({len(df)})</font>", EST_H2)
        if df.empty:
            els.append(KeepTogether([cab, Paragraph("Nenhum registro.", EST_SUB)]))
            continue
        cor = {"coluna": "severidade", "cores": {"ALTA": "#FFCDD2", "MÉDIA": "#FFE0B2", "BAIXA": "#BBDEFB"}} \
            if visao == "inconsistencias" else None
        bloco = [cab]
        if any(c in COLUNAS_PROJETO for c in chaves) and any(c in COLUNAS_PADRAO for c in chaves):
            bloco.append(Paragraph("<font color='#292929'>■</font> cabeçalho grafite <b>Padrão:</b> valor da lista padrão &nbsp;&nbsp; "
                                   f"<font color='#{LARANJA}'>■</font> cabeçalho laranja <b>Projeto:</b> valor da lista do projeto conferida",
                                   EST_SUB))
        els += bloco + [_tabela_pdf(df[chaves], chaves, L, cor)]
    doc.build(els, onFirstPage=_rodape(titulo), onLaterPages=_rodape(titulo))
    return buf.getvalue()


def gerar_pdf_aderencia(info: dict, matriz: pd.DataFrame, candidatos: pd.DataFrame, resumo: dict) -> bytes:
    buf = io.BytesIO()
    titulo = f"Aderência ao padrão {info.get('segmento') or ''} {info.get('especialidade', '')} rev. {info.get('revisao_padrao', '')}"
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.2 * cm, rightMargin=1.2 * cm,
                            topMargin=1.9 * cm, bottomMargin=1.3 * cm, title=titulo)
    L = doc.width
    els = [Paragraph("Análise de Aderência ao Padrão (Multiprojeto)", EST_TIT),
           Paragraph(f"{info.get('empresa', 'Engenharia')} · {titulo} · {len(info.get('projetos', []))} projeto(s): "
                     f"{', '.join(info.get('projetos', []))}", EST_SUB), Spacer(1, 8)]
    from .config import AD_ALTA, AD_BAIXA, AD_CONFORME, AD_MODERADA, AD_NAO_ENCONTRADO
    els.append(_kpis_pdf([
        (f"{resumo.get('aderencia_media', 0):.1f}%", "Aderência média", "#292929"),
        (str(resumo.get(AD_CONFORME, 0)), AD_CONFORME, ADERENCIA_CORES[AD_CONFORME]),
        (str(resumo.get(AD_BAIXA, 0)), AD_BAIXA, ADERENCIA_CORES[AD_BAIXA]),
        (str(resumo.get(AD_MODERADA, 0)), AD_MODERADA, ADERENCIA_CORES[AD_MODERADA]),
        (str(resumo.get(AD_ALTA, 0)), AD_ALTA, ADERENCIA_CORES[AD_ALTA]),
        (str(resumo.get(AD_NAO_ENCONTRADO, 0)), AD_NAO_ENCONTRADO, ADERENCIA_CORES[AD_NAO_ENCONTRADO]),
    ], L))
    els.append(Paragraph("Critério: 0% Não Encontrado · ≤40% Divergência Alta · ≤60% Divergência Moderada · "
                         "&lt;100% Divergência Baixa · 100% Conforme (equivalente à aba Consolidado para 5 projetos).", EST_SUB))
    chaves = list(matriz.columns)
    for c in chaves[2:-3]:
        PDF_COLS.setdefault(c, 0.6)
    cores = {k: v for k, v in {"Conforme": "#C8E6C9", "Divergência Baixa": "#FFF9C4", "Divergência Moderada": "#FFE0B2",
                               "Divergência Alta": "#FFCDD2", "Não Encontrado": "#E0E0E0"}.items()}
    els += [Paragraph("Matriz de aderência", EST_H2), _tabela_pdf(matriz, chaves, L, {"coluna": "status", "cores": cores})]
    if candidatos is not None and not candidatos.empty:
        ch = list(candidatos.columns)
        els += [Paragraph("Itens recorrentes fora do padrão (candidatos à inclusão)", EST_H2), _tabela_pdf(candidatos, ch, L)]
    doc.build(els, onFirstPage=_rodape(titulo), onLaterPages=_rodape(titulo))
    return buf.getvalue()

"""Leitura da planilha-base de insumos (itens de consumo que não constam nas listas padrão).

Aceita variações de layout: cabeçalho em qualquer uma das primeiras linhas e colunas em qualquer ordem.
Colunas reconhecidas: CÓDIGO (obrigatória), DESCRIÇÃO, CLASSIFICAÇÃO DE GIRO, STATUS, JUSTIFICATIVA/OBSERVAÇÃO.
"""
from __future__ import annotations

import io
import unicodedata
from collections import Counter

import openpyxl
import pandas as pd

from . import normalizacao as nz

COLUNAS_INSUMO = ["codigo", "codigo_original", "descricao", "giro", "status", "observacao", "linha"]

SINONIMOS = {
    "codigo": ("CODIGO", "COD", "COD.", "CODIGO DO ITEM", "ITEM", "PART NUMBER", "PN"),
    "descricao": ("DESCRICAO", "DESCRICAO DO ITEM", "DESC", "DESC.", "MATERIAL"),
    "giro": ("CLASSIFICACAO DE GIRO", "GIRO", "CLASSIFICACAO", "CLASSE DE GIRO"),
    "status": ("STATUS", "SITUACAO"),
    "observacao": ("JUSTIFICATIVA", "OBSERVACAO", "OBSERVACOES", "OBS", "OBS."),
}
ROTULOS = {"codigo": "Código", "descricao": "Descrição", "giro": "Classificação de giro", "status": "Status",
           "observacao": "Justificativa / observação"}

# Status que indicam que o item NÃO deve ser tratado como insumo
STATUS_INATIVO = ("NAO", "INATIV", "REPROV", "EXCLU", "CANCEL")


def _norm(v) -> str:
    t = "" if v is None else str(v).strip().upper()
    t = "".join(ch for ch in unicodedata.normalize("NFD", t) if unicodedata.category(ch) != "Mn")
    return " ".join(t.split())


def status_ativo(status) -> bool:
    s = _norm(status)
    return not any(p in s for p in STATUS_INATIVO)


def listar_abas(dados: bytes) -> list[str]:
    wb = openpyxl.load_workbook(io.BytesIO(dados), read_only=True, data_only=True)
    try:
        return [ws.title for ws in wb.worksheets]
    finally:
        wb.close()


def _detectar(linhas: list[tuple]) -> tuple[int | None, dict[str, int]]:
    """Localiza a linha de cabeçalho e o índice de cada coluna. Sem cabeçalho, usa o conteúdo."""
    for i, lin in enumerate(linhas[:30]):
        mapa: dict[str, int] = {}
        for j, v in enumerate(lin):
            n = _norm(v)
            for campo, sins in SINONIMOS.items():
                if campo not in mapa and n in sins:
                    mapa[campo] = j
        if "codigo" in mapa:
            return i, mapa
    # sem cabeçalho: a coluna com mais códigos válidos é o código; a próxima coluna de texto, a descrição
    cont = Counter()
    for lin in linhas[:200]:
        for j, v in enumerate(lin):
            if v is not None and nz.eh_codigo(nz.normalizar_codigo(v)):
                cont[j] += 1
    if not cont:
        return None, {}
    jc = cont.most_common(1)[0][0]
    mapa = {"codigo": jc}
    largura = max((len(l) for l in linhas[:50]), default=0)
    for j in range(jc + 1, largura):
        textos = sum(1 for l in linhas[:50] if j < len(l) and isinstance(l[j], str) and len(l[j].strip()) > 6)
        if textos >= 3:
            mapa["descricao"] = j
            break
    return -1, mapa


def ler_insumos(dados: bytes, aba: str | None = None) -> tuple[pd.DataFrame, list[dict], dict[str, int]]:
    """Retorna (itens, alertas, mapeamento). `itens` tem uma linha por código (duplicados agrupados)."""
    wb = openpyxl.load_workbook(io.BytesIO(dados), read_only=True, data_only=True)
    try:
        ws = wb[aba] if aba else wb.worksheets[0]
        linhas = [tuple(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    cab, mapa = _detectar(linhas)
    if cab is None:
        raise ValueError("Não foi possível identificar a coluna de CÓDIGO na planilha de insumos.")
    alertas: list[dict] = []
    regs = []
    for i, lin in enumerate(linhas[cab + 1:], start=cab + 2):
        def val(campo):
            j = mapa.get(campo)
            return lin[j] if j is not None and j < len(lin) else None
        bruto = val("codigo")
        desc = val("descricao")
        if bruto is None or str(bruto).strip() == "":
            if desc not in (None, ""):
                alertas.append({"linha": i, "codigo": "", "tipo": "SEM_CODIGO", "severidade": "MÉDIA",
                                "mensagem": f"Linha sem código (descrição: {str(desc).strip()[:60]})"})
            continue
        original = str(bruto)
        cod = nz.normalizar_codigo(bruto)
        if original != original.strip() or " " in original.strip():
            alertas.append({"linha": i, "codigo": cod, "tipo": "CODIGO_ESPACOS", "severidade": "BAIXA",
                            "mensagem": f"Código com espaços ('{original}') — normalizado para {cod}"})
        if not nz.eh_codigo(cod):
            alertas.append({"linha": i, "codigo": cod, "tipo": "CODIGO_FORMATO", "severidade": "MÉDIA",
                            "mensagem": f"Código fora do formato usual: {cod}"})
        regs.append({"codigo": cod, "codigo_original": original.strip(),
                     "descricao": " ".join(str(desc).split()) if desc is not None else "",
                     "giro": " ".join(str(val("giro")).split()) if val("giro") is not None else "",
                     "status": " ".join(str(val("status")).split()) if val("status") is not None else "",
                     "observacao": " ".join(str(val("observacao")).split()) if val("observacao") is not None else "",
                     "linha": i})
    df = pd.DataFrame(regs, columns=COLUNAS_INSUMO)
    if not df.empty:
        rep = df[df.duplicated("codigo", keep=False)]
        for cod, g in rep.groupby("codigo"):
            alertas.append({"linha": int(g["linha"].iloc[0]), "codigo": cod, "tipo": "DUPLICADO", "severidade": "BAIXA",
                            "mensagem": f"Código repetido {len(g)}x na planilha (linhas {', '.join(map(str, g['linha']))}) — mantida a primeira"})
        df = df.drop_duplicates("codigo", keep="first").reset_index(drop=True)
    return df, alertas, mapa

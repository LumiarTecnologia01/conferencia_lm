"""Análise de aderência multiprojeto — reproduz a aba "Consolidado".

Regra original (5 projetos):
    contagem = nº de projetos em que o código aparece
    0 → Não Encontrado | 1–2 → Divergência Alta | 3 → Divergência Moderada
    4 → Divergência Baixa | 5 → Conforme

Generalização para N projetos (idêntica para N=5):
    0% → Não Encontrado | ≤40% → Alta | ≤60% → Moderada | <100% → Baixa | 100% → Conforme

Melhorias: códigos normalizados (espaços não quebram a busca), códigos duplicados na
referência são unificados, e são listados os itens recorrentes nos projetos que não
constam no padrão (candidatos à inclusão).
"""
from __future__ import annotations

import pandas as pd

from . import normalizacao as nz
from .config import AD_ALTA, AD_BAIXA, AD_CONFORME, AD_MODERADA, AD_NAO_ENCONTRADO


def classificar(contagem: int, total: int) -> str:
    if total <= 0 or contagem <= 0:
        return AD_NAO_ENCONTRADO
    p = contagem / total
    if p >= 1:
        return AD_CONFORME
    if p <= 0.4 + 1e-9:
        return AD_ALTA
    if p <= 0.6 + 1e-9:
        return AD_MODERADA
    return AD_BAIXA


def matriz_aderencia(
    codigos_referencia: list[str],
    projetos: dict[str, set[str]],
    descricoes: dict[str, str] | None = None,
) -> pd.DataFrame:
    """Monta a matriz código × projeto ("X"/"-"), contagem, % e status."""
    descricoes = descricoes or {}
    nomes = list(projetos.keys())
    conjuntos = {n: {nz.normalizar_codigo(c) for c in cods} for n, cods in projetos.items()}
    vistos, linhas = set(), []
    for bruto in codigos_referencia:
        cod = nz.normalizar_codigo(bruto)
        if not cod or cod in vistos:
            continue
        vistos.add(cod)
        marca = {n: ("X" if cod in conjuntos[n] else "-") for n in nomes}
        cont = sum(1 for v in marca.values() if v == "X")
        linhas.append({"codigo": cod, "descricao": descricoes.get(cod, ""), **marca,
                       "contagem": cont, "percentual": round(cont / len(nomes) * 100, 1) if nomes else 0.0,
                       "status": classificar(cont, len(nomes))})
    return pd.DataFrame(linhas, columns=["codigo", "descricao", *nomes, "contagem", "percentual", "status"])


def candidatos_inclusao(
    codigos_referencia: list[str],
    projetos: dict[str, set[str]],
    descricoes: dict[str, str] | None = None,
    minimo_pct: float = 60.0,
) -> pd.DataFrame:
    """Códigos fora da referência que aparecem em ≥ minimo_pct dos projetos."""
    descricoes = descricoes or {}
    ref = {nz.normalizar_codigo(c) for c in codigos_referencia}
    nomes = list(projetos.keys())
    conjuntos = {n: {nz.normalizar_codigo(c) for c in cods} for n, cods in projetos.items()}
    todos = sorted(set().union(*conjuntos.values()) - ref) if conjuntos else []
    linhas = []
    for cod in todos:
        marca = {n: ("X" if cod in conjuntos[n] else "-") for n in nomes}
        cont = sum(1 for v in marca.values() if v == "X")
        pct = cont / len(nomes) * 100
        if pct >= minimo_pct:
            linhas.append({"codigo": cod, "descricao": descricoes.get(cod, ""), **marca, "contagem": cont,
                           "percentual": round(pct, 1)})
    df = pd.DataFrame(linhas, columns=["codigo", "descricao", *nomes, "contagem", "percentual"])
    return df.sort_values(["contagem", "codigo"], ascending=[False, True]).reset_index(drop=True)


def resumo_aderencia(matriz: pd.DataFrame) -> dict:
    cont = matriz["status"].value_counts().to_dict() if not matriz.empty else {}
    total = len(matriz)
    return {
        "total": total,
        **{k: int(cont.get(k, 0)) for k in (AD_CONFORME, AD_BAIXA, AD_MODERADA, AD_ALTA, AD_NAO_ENCONTRADO)},
        "aderencia_media": round(float(matriz["percentual"].mean()), 1) if total else 0.0,
    }

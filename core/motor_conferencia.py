"""Motor de conferência: lista do projeto × lista padrão.

Chave de identificação: código normalizado (nunca a descrição).
"""
from __future__ import annotations

from dataclasses import dataclass, field

import pandas as pd

from . import normalizacao as nz
from .config import (PARAMETROS_PADRAO, ST_AUSENTE, ST_CONFORME, ST_DIVERGENTE, ST_INSUMO,
                     ST_NAO_PREVISTO, UNIDADES_PADRAO)
from .leitor_excel import consolidar

QTD_OK = "OK"
QTD_DIVERGENTE = "DIVERGENTE"
QTD_NAO_VERIFICAVEL = "NÃO VERIFICÁVEL"

COLUNAS_RESULTADO = [
    "codigo", "status", "div_qtd", "div_unid", "div_desc", "verificacao_qtd",
    "descricao_padrao", "descricao_projeto", "similaridade_desc", "desc_variacao_menor",
    "unidade_padrao", "unidade_projeto", "qtd_padrao", "qtd_projeto", "dif_qtd", "dif_pct",
    "kits_padrao", "ocorrencias_padrao", "linhas_projeto", "ocorrencias_projeto",
    "fornecimento_cliente", "status_origem", "codigo_sugerido", "observacoes",
    "descricao_insumo", "giro_insumo",
]

SEVERIDADE_ORDEM = {"ALTA": 0, "MÉDIA": 1, "BAIXA": 2, "INFO": 3}


@dataclass
class ParametrosConferencia:
    tolerancia_qtd_pct: float = 0.0
    tolerancia_qtd_abs: float = 0.0
    limiar_descricao: float = 0.85
    mapa_unidades: dict = field(default_factory=lambda: dict(UNIDADES_PADRAO))

    @classmethod
    def de_dict(cls, d: dict, mapa_unidades: dict | None = None) -> "ParametrosConferencia":
        base = {**PARAMETROS_PADRAO, **{k: v for k, v in (d or {}).items() if v is not None}}
        return cls(
            tolerancia_qtd_pct=float(base["tolerancia_qtd_pct"]),
            tolerancia_qtd_abs=float(base["tolerancia_qtd_abs"]),
            limiar_descricao=float(base["limiar_descricao"]),
            mapa_unidades=mapa_unidades or dict(UNIDADES_PADRAO),
        )

    def como_dict(self) -> dict:
        return {"tolerancia_qtd_pct": self.tolerancia_qtd_pct, "tolerancia_qtd_abs": self.tolerancia_qtd_abs,
                "limiar_descricao": self.limiar_descricao}


@dataclass
class ResultadoConferencia:
    itens: pd.DataFrame
    duplicados: pd.DataFrame
    inconsistencias: pd.DataFrame
    resumo: dict

    def por_status(self, status: str) -> pd.DataFrame:
        return self.itens[self.itens["status"] == status]


def _dentro_tolerancia(qp: float, qj: float, p: ParametrosConferencia) -> bool:
    lim = max(p.tolerancia_qtd_abs, abs(qp) * p.tolerancia_qtd_pct / 100.0)
    return abs(qj - qp) <= lim + 1e-9


def _renormalizar_unidades(df: pd.DataFrame, mapa: dict) -> pd.DataFrame:
    if "unidade_original" in df.columns and not df.empty:
        df = df.copy()
        df["unidade"] = [nz.normalizar_unidade(u, mapa) for u in df["unidade_original"]]
    return df


def conferir(
    padrao_itens: pd.DataFrame,
    projeto_itens: pd.DataFrame,
    alertas_projeto: list[dict] | None = None,
    parametros: ParametrosConferencia | None = None,
    insumos: dict[str, dict] | None = None,
) -> ResultadoConferencia:
    """Compara as linhas de um padrão com as linhas de uma lista de projeto.

    `padrao_itens` / `projeto_itens`: DataFrames no formato de `leitor_excel.COLUNAS_ITENS`.
    `insumos`: base de insumos {código normalizado: {"descricao", "giro", "observacao"}}. Itens do projeto
    fora do padrão cujo código está na base recebem o status INSUMO (em vez de NÃO PREVISTO).
    """
    insumos = insumos or {}
    p = parametros or ParametrosConferencia()
    pad = consolidar(_renormalizar_unidades(padrao_itens, p.mapa_unidades))
    prj = consolidar(_renormalizar_unidades(projeto_itens, p.mapa_unidades))
    pad_idx = pad.set_index("codigo") if not pad.empty else pad
    prj_idx = prj.set_index("codigo") if not prj.empty else prj

    codigos_pad = list(pad["codigo"])
    codigos_prj = list(prj["codigo"])
    set_pad, set_prj = set(codigos_pad), set(codigos_prj)
    ausentes_set = set_pad - set_prj

    linhas = []
    inconsist_motor = []

    # ---- itens do padrão (conformes, divergentes, ausentes)
    for cod in codigos_pad:
        rp = pad_idx.loc[cod]
        r = {c: None for c in COLUNAS_RESULTADO}
        r.update(codigo=cod, descricao_padrao=rp["descricao"], unidade_padrao=rp["unidade_original"] or rp["unidade"],
                 qtd_padrao=rp["qtd"], kits_padrao=rp["kits"], ocorrencias_padrao=int(rp["ocorrencias"]),
                 div_qtd=False, div_unid=False, div_desc=False, desc_variacao_menor=False, fornecimento_cliente=False)
        obs = []
        if cod not in set_prj:
            r["status"] = ST_AUSENTE
            r["fornecimento_cliente"] = bool(rp["fornecimento_cliente"])
            variante = _variante_cliente(cod, set_prj)
            if variante:
                r["codigo_sugerido"] = variante
                obs.append(f"Consta no projeto como {variante} (fornecimento cliente)")
            r["observacoes"] = "; ".join(obs)
            linhas.append(r)
            continue
        rj = prj_idx.loc[cod]
        r.update(descricao_projeto=rj["descricao"], unidade_projeto=rj["unidade_original"] or rj["unidade"],
                 qtd_projeto=rj["qtd"], linhas_projeto=rj["linhas"], ocorrencias_projeto=int(rj["ocorrencias"]),
                 fornecimento_cliente=bool(rj["fornecimento_cliente"] or rp["fornecimento_cliente"]),
                 status_origem=rj["status_origem"])
        # quantidade
        qp, qj = rp["qtd"], rj["qtd"]
        if qp is None or pd.isna(qp) or qj is None or pd.isna(qj) or rj["qtd_incompleta"]:
            r["verificacao_qtd"] = QTD_NAO_VERIFICAVEL
            obs.append("Quantidade não verificável (vazia ou com erro)")
        else:
            r["dif_qtd"] = round(qj - qp, 6)
            r["dif_pct"] = round((qj - qp) / qp * 100, 2) if qp else None
            if _dentro_tolerancia(qp, qj, p):
                r["verificacao_qtd"] = QTD_OK
            else:
                r["verificacao_qtd"] = QTD_DIVERGENTE
                r["div_qtd"] = True
                obs.append(f"Qtd projeto {qj:g} × padrão {qp:g}")
        # unidade
        up, uj = rp["unidade"], rj["unidade"]
        if up and uj and up != uj:
            r["div_unid"] = True
            obs.append(f"Unidade projeto '{rj['unidade_original']}' × padrão '{rp['unidade_original']}'")
        elif not uj:
            obs.append("Unidade não informada no projeto")
        if rj["unidades_distintas"]:
            obs.append(f"Projeto usa unidades diferentes para o código: {rj['unidades_distintas']}")
        # descrição
        sim = nz.similaridade(rp["descricao"], rj["descricao"])
        r["similaridade_desc"] = sim
        if sim < p.limiar_descricao:
            r["div_desc"] = True
            obs.append(f"Descrição divergente (similaridade {sim:.0%})")
        elif sim < 1:
            r["desc_variacao_menor"] = True
        if int(rj["ocorrencias"]) > 1:
            obs.append(f"Código repetido {int(rj['ocorrencias'])}x no projeto (quantidades somadas)")
        r["status"] = ST_DIVERGENTE if (r["div_qtd"] or r["div_unid"] or r["div_desc"]) else ST_CONFORME
        r["observacoes"] = "; ".join(obs)
        linhas.append(r)

    # ---- itens do projeto que não estão no padrão
    for cod in codigos_prj:
        if cod in set_pad:
            continue
        rj = prj_idx.loc[cod]
        r = {c: None for c in COLUNAS_RESULTADO}
        r.update(codigo=cod, status=ST_NAO_PREVISTO, descricao_projeto=rj["descricao"],
                 unidade_projeto=rj["unidade_original"] or rj["unidade"], qtd_projeto=rj["qtd"],
                 linhas_projeto=rj["linhas"], ocorrencias_projeto=int(rj["ocorrencias"]),
                 fornecimento_cliente=bool(rj["fornecimento_cliente"]), status_origem=rj["status_origem"],
                 div_qtd=False, div_unid=False, div_desc=False, desc_variacao_menor=False)
        obs = []
        ins = insumos.get(cod)
        if ins is not None:
            r["status"] = ST_INSUMO
            r["descricao_insumo"] = ins.get("descricao") or ""
            r["giro_insumo"] = ins.get("giro") or ""
            obs.append("Insumo cadastrado na base de insumos")
            if r["descricao_insumo"] and rj["descricao"]:
                sim = nz.similaridade(r["descricao_insumo"], rj["descricao"])
                r["similaridade_desc"] = sim
                if sim < p.limiar_descricao:
                    obs.append(f"Descrição difere da base de insumos (semelhança {sim:.0%}) — confira o código")
            if ins.get("observacao"):
                obs.append(f"Base de insumos: {ins['observacao']}")
            r["observacoes"] = "; ".join(obs)
            linhas.append(r)
            continue
        sugerido = nz.codigo_parecido(cod, ausentes_set) or None
        if sugerido:
            r["codigo_sugerido"] = sugerido
            obs.append(f"Possível erro de digitação: padrão prevê {sugerido}")
            inconsist_motor.append({"origem": "PROJETO", "linha": _primeira_linha(rj["linhas"]), "codigo": cod,
                                    "tipo": "POSSIVEL_ERRO_DIGITACAO", "severidade": "ALTA",
                                    "mensagem": f"Código {cod} não consta no padrão; muito parecido com {sugerido} (ausente no projeto)"})
        base = cod[:-2] if cod.endswith(".C") else None
        if base and base in set_pad:
            obs.append(f"Versão 'fornecimento cliente' do código padrão {base}")
        r["observacoes"] = "; ".join(obs)
        linhas.append(r)

    itens = pd.DataFrame(linhas, columns=COLUNAS_RESULTADO)

    # ---- duplicados no projeto
    dup = prj[prj["ocorrencias"] > 1][["codigo", "descricao", "ocorrencias", "linhas", "qtd", "unidades_distintas", "descricoes_distintas"]].copy()
    dup = dup.rename(columns={"qtd": "qtd_somada"})
    dup["no_padrao"] = dup["codigo"].isin(set_pad)

    # ---- inconsistências
    incs = [{"origem": "PROJETO", **a} for a in (alertas_projeto or [])]
    incs += inconsist_motor
    for _, rj in prj.iterrows():
        if rj["unidades_distintas"]:
            incs.append({"origem": "PROJETO", "linha": _primeira_linha(rj["linhas"]), "codigo": rj["codigo"],
                         "tipo": "UNIDADES_DISTINTAS", "severidade": "MÉDIA",
                         "mensagem": f"Mesmo código com unidades diferentes: {rj['unidades_distintas']}"})
    inc = pd.DataFrame(incs, columns=["origem", "linha", "codigo", "tipo", "severidade", "mensagem"])
    if not inc.empty:
        inc["_o"] = inc["severidade"].map(SEVERIDADE_ORDEM).fillna(9)
        inc = inc.sort_values(["_o", "linha"]).drop(columns="_o").reset_index(drop=True)

    resumo = calcular_resumo(itens, dup, inc, len(set_pad), len(set_prj))
    # ordenação de apresentação
    ordem = {ST_DIVERGENTE: 0, ST_AUSENTE: 1, ST_NAO_PREVISTO: 2, ST_INSUMO: 3, ST_CONFORME: 4}
    itens = itens.assign(_o=itens["status"].map(ordem)).sort_values(["_o", "codigo"]).drop(columns="_o").reset_index(drop=True)
    return ResultadoConferencia(itens=itens, duplicados=dup.reset_index(drop=True), inconsistencias=inc, resumo=resumo)


def calcular_resumo(itens: pd.DataFrame, dup: pd.DataFrame, inc: pd.DataFrame, n_pad: int, n_prj: int) -> dict:
    st = itens["status"].value_counts().to_dict() if not itens.empty else {}
    conformes = int(st.get(ST_CONFORME, 0))
    divergentes = int(st.get(ST_DIVERGENTE, 0))
    sev = inc["severidade"].value_counts().to_dict() if not inc.empty else {}
    return {
        "itens_padrao": int(n_pad),
        "itens_projeto": int(n_prj),
        "itens_analisados": int(len(itens)),
        "conformes": conformes,
        "divergentes": divergentes,
        "div_quantidade": int(itens["div_qtd"].fillna(False).astype(bool).sum()) if not itens.empty else 0,
        "div_unidade": int(itens["div_unid"].fillna(False).astype(bool).sum()) if not itens.empty else 0,
        "div_descricao": int(itens["div_desc"].fillna(False).astype(bool).sum()) if not itens.empty else 0,
        "qtd_nao_verificavel": int((itens["verificacao_qtd"] == QTD_NAO_VERIFICAVEL).sum()) if not itens.empty else 0,
        "ausentes": int(st.get(ST_AUSENTE, 0)),
        "nao_previstos": int(st.get(ST_NAO_PREVISTO, 0)),
        "insumos": int(st.get(ST_INSUMO, 0)),
        "duplicados": int(len(dup)),
        "inconsistencias": int(len(inc)),
        "inconsistencias_alta": int(sev.get("ALTA", 0)),
        "indice_conformidade": round(conformes / n_pad * 100, 1) if n_pad else 0.0,
        "indice_cobertura": round((conformes + divergentes) / n_pad * 100, 1) if n_pad else 0.0,
    }


def _variante_cliente(cod: str, conjunto: set[str]) -> str | None:
    if cod.endswith(".C"):
        return cod[:-2] if cod[:-2] in conjunto else None
    return f"{cod}.C" if f"{cod}.C" in conjunto else None


def _primeira_linha(linhas: str | None) -> int | None:
    if not linhas:
        return None
    try:
        return int(str(linhas).split(",")[0])
    except ValueError:
        return None

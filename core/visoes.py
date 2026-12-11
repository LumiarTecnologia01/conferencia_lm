"""Visões (colunas e títulos) das tabelas de resultado — compartilhadas por telas e relatórios."""
from __future__ import annotations

import pandas as pd

from .config import ST_AUSENTE, ST_CONFORME, ST_DIVERGENTE, ST_INSUMO, ST_NAO_PREVISTO

# Prefixos que deixam claro de qual lista vem cada valor
P_PAD = "Padrão: "
P_PRJ = "Projeto: "

TITULOS = {
    "codigo": "Código",
    "status": "Status",
    "presenca": "Onde está",
    "tipo_divergencia": "Tipo de Divergência",
    "resumo_divergencia": "O que diverge (Padrão → Projeto)",
    "descricao_padrao": P_PAD + "Descrição",
    "descricao_projeto": P_PRJ + "Descrição",
    "unidade_padrao": P_PAD + "Unid.",
    "unidade_projeto": P_PRJ + "Unid.",
    "qtd_padrao": P_PAD + "Qtd",
    "qtd_projeto": P_PRJ + "Qtd",
    "dif_qtd": "Diferença (Projeto − Padrão)",
    "dif_pct": "Dif. %",
    "verificacao_qtd": "Verificação Qtd",
    "similaridade_desc": "Semelhança Descrição",
    "kits_padrao": P_PAD + "Kits",
    "linhas_projeto": P_PRJ + "Linhas",
    "fornecimento_cliente": "Forn. Cliente",
    "status_origem": P_PRJ + "Status na lista",
    "codigo_sugerido": "Código Sugerido",
    "observacoes": "Observações",
    "descricao_insumo": "Base de insumos: Descrição",
    "giro_insumo": "Base de insumos: Giro",
    # duplicados
    "descricao": "Descrição",
    "ocorrencias": "Ocorrências",
    "linhas": "Linhas",
    "qtd_somada": "Qtd Somada",
    "unidades_distintas": "Unidades Distintas",
    "no_padrao": "Consta no Padrão",
    # inconsistências
    "severidade": "Severidade",
    "origem": "Lista de origem",
    "linha": "Linha",
    "tipo": "Tipo",
    "mensagem": "Descrição do Problema",
}

# Grupo de cada coluna (para colorir cabeçalhos no Excel/PDF)
COLUNAS_PADRAO = {"descricao_padrao", "unidade_padrao", "qtd_padrao", "kits_padrao"}
COLUNAS_PROJETO = {"descricao_projeto", "unidade_projeto", "qtd_projeto", "linhas_projeto", "status_origem"}

LARGURAS = {  # largura Excel (caracteres)
    "presenca": 20, "resumo_divergencia": 60, "descricao_insumo": 55, "giro_insumo": 14, "codigo": 17, "status": 24, "tipo_divergencia": 20, "descricao_padrao": 55, "descricao_projeto": 55,
    "unidade_padrao": 10, "unidade_projeto": 10, "qtd_padrao": 11, "qtd_projeto": 11, "dif_qtd": 11,
    "dif_pct": 9, "verificacao_qtd": 15, "similaridade_desc": 11, "kits_padrao": 32, "linhas_projeto": 14,
    "fornecimento_cliente": 11, "status_origem": 12, "codigo_sugerido": 17, "observacoes": 60,
    "descricao": 60, "ocorrencias": 11, "linhas": 18, "qtd_somada": 11, "unidades_distintas": 16,
    "no_padrao": 12, "severidade": 11, "origem": 10, "linha": 8, "tipo": 24, "mensagem": 80,
}

VISOES = {
    "divergencias": ["codigo", "tipo_divergencia", "resumo_divergencia",
                     "descricao_padrao", "unidade_padrao", "qtd_padrao", "kits_padrao",
                     "descricao_projeto", "unidade_projeto", "qtd_projeto", "linhas_projeto",
                     "dif_qtd", "dif_pct", "similaridade_desc", "observacoes"],
    "ausentes": ["codigo", "descricao_padrao", "unidade_padrao", "qtd_padrao", "kits_padrao",
                 "fornecimento_cliente", "observacoes"],
    "nao_previstos": ["codigo", "descricao_projeto", "unidade_projeto", "qtd_projeto", "linhas_projeto",
                      "status_origem", "fornecimento_cliente", "codigo_sugerido", "observacoes"],
    "insumos": ["codigo", "descricao_projeto", "unidade_projeto", "qtd_projeto", "linhas_projeto",
                "descricao_insumo", "giro_insumo", "similaridade_desc", "observacoes"],
    "conformes": ["codigo", "descricao_padrao", "unidade_padrao", "qtd_padrao", "kits_padrao", "qtd_projeto",
                  "linhas_projeto", "verificacao_qtd", "similaridade_desc", "observacoes"],
    "todos": ["codigo", "status", "presenca", "tipo_divergencia", "resumo_divergencia",
              "descricao_padrao", "unidade_padrao", "qtd_padrao", "kits_padrao",
              "descricao_projeto", "unidade_projeto", "qtd_projeto", "linhas_projeto", "status_origem",
              "dif_qtd", "dif_pct", "verificacao_qtd", "similaridade_desc", "fornecimento_cliente",
              "codigo_sugerido", "giro_insumo", "observacoes"],
    "duplicados": ["codigo", "descricao", "ocorrencias", "linhas", "qtd_somada", "unidades_distintas", "no_padrao"],
    "inconsistencias": ["severidade", "origem", "linha", "codigo", "tipo", "mensagem"],
}

ROTULOS_INCONSISTENCIA = {
    "CODIGO_ESPACOS": "Código com espaços",
    "CODIGO_FORMATO": "Código fora do formato",
    "SEM_CODIGO": "Linha sem código",
    "QTD_VAZIA": "Quantidade vazia",
    "QTD_ERRO": "Quantidade com erro",
    "QTD_TEXTO": "Quantidade em texto",
    "QTD_NAO_NUMERICA": "Quantidade inválida",
    "QTD_NEGATIVA": "Quantidade negativa",
    "QTD_ZERO": "Quantidade zero",
    "QTD_SIMBOLICA": "Quantidade simbólica",
    "QTD_UNID_INVERTIDAS": "Qtd/Unid invertidas",
    "UNID_VAZIA": "Unidade vazia",
    "UNID_DESCONHECIDA": "Unidade não cadastrada",
    "UNIDADES_DISTINTAS": "Unidades distintas",
    "DESC_VAZIA": "Descrição vazia",
    "DUPLICADO": "Código duplicado",
    "MARCADO_EXCLUIDO": "Marcado como excluído",
    "POSSIVEL_ERRO_DIGITACAO": "Possível erro de digitação",
}

FILTRO_STATUS = {
    "divergencias": ST_DIVERGENTE,
    "ausentes": ST_AUSENTE,
    "nao_previstos": ST_NAO_PREVISTO,
    "conformes": ST_CONFORME,
    "insumos": ST_INSUMO,
}


def tipo_divergencia(linha) -> str:
    tipos = []
    if bool(linha.get("div_qtd")):
        tipos.append("Quantidade")
    if bool(linha.get("div_unid")):
        tipos.append("Unidade")
    if bool(linha.get("div_desc")):
        tipos.append("Descrição")
    return " + ".join(tipos)


PRESENCA = {
    ST_CONFORME: "Nas duas listas",
    ST_DIVERGENTE: "Nas duas listas",
    ST_AUSENTE: "Só na lista padrão",
    ST_NAO_PREVISTO: "Só na lista do projeto",
    ST_INSUMO: "Só na lista do projeto (insumo)",
}

ORIGEM_INCONSISTENCIA = {"PROJETO": "Lista do projeto", "PADRAO": "Lista padrão", "PADRÃO": "Lista padrão"}


def _num(v) -> str:
    try:
        f = float(v)
    except (TypeError, ValueError):
        return "?"
    if pd.isna(f):
        return "?"
    return f"{f:g}".replace(".", ",")


def _texto(v) -> str:
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)


def resumo_divergencia(linha) -> str:
    """Frase explicando a divergência, sempre no sentido Padrão → Projeto."""
    if linha.get("status") != ST_DIVERGENTE:
        return ""
    partes = []
    up, uj = _texto(linha.get("unidade_padrao")), _texto(linha.get("unidade_projeto"))
    if bool(linha.get("div_qtd")):
        txt = f"Quantidade: padrão {_num(linha.get('qtd_padrao'))} {up} → projeto {_num(linha.get('qtd_projeto'))} {uj}".rstrip()
        try:
            d = float(linha.get("dif_qtd"))
            if not pd.isna(d) and d != 0:
                txt += f" ({_num(abs(d))} a {'mais' if d > 0 else 'menos'} no projeto)"
        except (TypeError, ValueError):
            pass
        partes.append(txt)
    if bool(linha.get("div_unid")):
        partes.append(f"Unidade: padrão {up or '(vazia)'} → projeto {uj or '(vazia)'}")
    if bool(linha.get("div_desc")):
        sim = linha.get("similaridade_desc")
        try:
            pct = f" (semelhança {float(sim):.0%})" if sim is not None and not pd.isna(float(sim)) else ""
        except (TypeError, ValueError):
            pct = ""
        partes.append(f"Descrição diferente{pct} — compare as colunas Padrão/Projeto")
    return " | ".join(partes)


def preparar(itens: pd.DataFrame, visao: str, duplicados: pd.DataFrame | None = None,
             inconsistencias: pd.DataFrame | None = None, titulos: bool = True) -> pd.DataFrame:
    """Retorna o recorte da visão com colunas legíveis."""
    if visao == "duplicados":
        df = (duplicados if duplicados is not None else pd.DataFrame()).copy()
    elif visao == "inconsistencias":
        df = (inconsistencias if inconsistencias is not None else pd.DataFrame()).copy()
        if not df.empty:
            df["tipo"] = df["tipo"].map(lambda t: ROTULOS_INCONSISTENCIA.get(t, t))
            if "origem" in df.columns:
                df["origem"] = df["origem"].map(lambda o: ORIGEM_INCONSISTENCIA.get(str(o).upper(), o))
    else:
        df = itens.copy()
        if visao in FILTRO_STATUS:
            df = df[df["status"] == FILTRO_STATUS[visao]]
        if not df.empty:
            df["tipo_divergencia"] = df.apply(tipo_divergencia, axis=1)
            df["resumo_divergencia"] = df.apply(resumo_divergencia, axis=1)
            df["presenca"] = df["status"].map(PRESENCA)
        else:
            df["tipo_divergencia"] = []
            df["resumo_divergencia"] = []
            df["presenca"] = []
    cols = [c for c in VISOES[visao] if c in df.columns]
    df = df[cols].copy() if not df.empty else pd.DataFrame(columns=cols)
    for c in ("fornecimento_cliente", "no_padrao"):
        if c in df.columns:
            df[c] = df[c].map(lambda v: "Sim" if bool(v) else "")
    for c in ("similaridade_desc", "qtd_padrao", "qtd_projeto", "dif_qtd", "dif_pct", "qtd_somada"):
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")      # vazio aparece em branco, não "None"
    if titulos:
        df = df.rename(columns=TITULOS)
    return df.reset_index(drop=True)

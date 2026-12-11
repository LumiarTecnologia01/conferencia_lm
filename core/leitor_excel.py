"""Leitura de listas de materiais em Excel com estruturas variáveis.

Trata os formatos encontrados na planilha de referência:
* cabeçalho em qualquer linha (ou ausente) e com nomes variados (QTDE/TOTAL/QDE, UNID/UND/Un...);
* colunas em ordens diferentes (QTD antes ou depois de UNID; início na coluna A ou B);
* listas hierárquicas (kit 100./200. + componentes) e listas planas;
* metadados no topo (cliente, projeto, SP/OP, revisão, elaborador).
"""
from __future__ import annotations

import hashlib
import io
import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, BinaryIO

import openpyxl
import pandas as pd

from . import normalizacao as nz
from .config import PARAMETROS_PADRAO, UNIDADES_PADRAO

MAX_COLUNAS = 30
MAX_LINHAS_CABECALHO = 40

SINONIMOS = {
    "codigo": ["CODIGO", "COD", "COD.", "CODIGO MATERIAL", "COD MATERIAL", "CODIGO DO MATERIAL", "PN", "PART NUMBER", "ITEM CODIGO"],
    "descricao": ["DESCRICAO", "DESC", "DESC.", "DESCRICAO DO MATERIAL", "MATERIAL", "DESCRICAO MATERIAL", "ESPECIFICACAO"],
    "unidade": ["UNID", "UNID.", "UND", "UN", "UN.", "UNIDADE", "UM", "U.M.", "U.M", "UNI"],
    "quantidade": ["QTDE", "QTD", "QTD.", "QTDE.", "QUANTIDADE", "QDE", "QT", "QUANT", "QUANT.", "TOTAL", "QTD TOTAL", "QTDE TOTAL"],
    "status": ["STATUS", "SITUACAO"],
    "observacao": ["OBSERVACAO", "OBSERVACOES", "OBS", "OBS."],
    "fase": ["POSICAO/FASE", "FASE", "POSICAO"],
}

CAMPOS_ROTULO = {
    "Campo": "",
    "codigo": "Código",
    "descricao": "Descrição",
    "unidade": "Unidade",
    "quantidade": "Quantidade",
    "status": "Status",
    "observacao": "Observação",
    "fase": "Posição/Fase",
}

COR_EXCLUIDO = {"FFFF0000"}

# Prefixos característicos de cada especialidade (sugestão automática)
PREFIXOS_ESPECIALIDADE = {
    "LME": ("EE.", "AC.", "IF.", "ED.", "DV.", "MO.EQUP"),
    "LMH": ("HD.", "PN."),
    "LMM": ("FR.", "MD.", "PL.", "QM.", "TP.", "MB.", "RB.", "PF.", "SV.GF", "AR."),
}


# --------------------------------------------------------------------------- tipos
@dataclass
class Mapeamento:
    codigo: int | None = None
    descricao: int | None = None
    unidade: int | None = None
    quantidade: int | None = None
    status: int | None = None
    observacao: int | None = None
    fase: int | None = None
    linha_cabecalho: int | None = None  # índice 0-based na grade
    origem: dict = field(default_factory=dict)  # campo -> 'cabeçalho' | 'conteúdo' | 'manual'

    def como_dict(self) -> dict:
        return {k: getattr(self, k) for k in ("codigo", "descricao", "unidade", "quantidade", "status", "observacao", "fase", "linha_cabecalho")}


@dataclass
class ResultadoLeitura:
    aba: str
    itens: pd.DataFrame
    mapeamento: Mapeamento
    metadados: dict
    alertas: list[dict]
    especialidade_sugerida: str | None
    hash_arquivo: str = ""

    @property
    def itens_validos(self) -> pd.DataFrame:
        return self.itens[self.itens["tipo"] == "ITEM"]


# --------------------------------------------------------------------------- util
def _abrir(arquivo: str | Path | bytes | BinaryIO, somente_valores: bool = True):
    if isinstance(arquivo, (bytes, bytearray)):
        arquivo = io.BytesIO(arquivo)
    elif hasattr(arquivo, "getvalue") and not isinstance(arquivo, io.BytesIO):
        arquivo = io.BytesIO(arquivo.getvalue())
    if hasattr(arquivo, "seek"):
        arquivo.seek(0)
    return openpyxl.load_workbook(arquivo, data_only=somente_valores)


def hash_conteudo(arquivo) -> str:
    if isinstance(arquivo, (str, Path)):
        dados = Path(arquivo).read_bytes()
    elif isinstance(arquivo, (bytes, bytearray)):
        dados = bytes(arquivo)
    else:
        dados = arquivo.getvalue()
    return hashlib.sha256(dados).hexdigest()


def _rotulo(valor: Any) -> str:
    s = nz.remover_acentos(nz.texto(valor).upper())
    s = re.sub(r"[:]+$", "", s).strip()
    return re.sub(r"\s+", " ", s)


def _cor(celula) -> str | None:
    try:
        f = celula.fill
        if f is not None and f.fill_type and f.fgColor is not None and f.fgColor.type == "rgb":
            return f.fgColor.rgb
    except Exception:  # pragma: no cover - estilos corrompidos
        return None
    return None


def _grade(ws) -> tuple[list[list[Any]], list[list[str | None]]]:
    """Extrai valores e cores da aba (limitado a MAX_COLUNAS; ignora range inflado)."""
    valores, cores = [], []
    ultima_util = 0
    for i, linha in enumerate(ws.iter_rows(max_col=MAX_COLUNAS)):
        v = [c.value for c in linha]
        valores.append(v)
        cores.append([_cor(c) for c in linha])
        if any(x is not None and nz.texto(x) != "" for x in v):
            ultima_util = i
    return valores[: ultima_util + 1], cores[: ultima_util + 1]


def listar_abas(arquivo) -> list[dict]:
    """Lista as abas com estatísticas rápidas para auxiliar a escolha do usuário."""
    wb = _abrir(arquivo)
    resultado = []
    for ws in wb.worksheets:
        n_cod, prefixos = 0, Counter()
        for linha in ws.iter_rows(max_col=8, values_only=True):
            for v in linha[:3]:
                if nz.eh_codigo(v) and not nz.eh_codigo_kit(v):
                    n_cod += 1
                    prefixos[_especialidade_por_codigo(nz.normalizar_codigo(v))] += 1
                    break
        prefixos.pop(None, None)
        resultado.append({
            "aba": ws.title,
            "visivel": ws.sheet_state == "visible",
            "codigos": n_cod,
            "especialidade_sugerida": prefixos.most_common(1)[0][0] if prefixos else None,
        })
    return resultado


def _especialidade_por_codigo(cod: str) -> str | None:
    for esp, pref in PREFIXOS_ESPECIALIDADE.items():
        if cod.startswith(pref):
            return esp
    return None


# --------------------------------------------------------------------------- detecção
def _campo_do_rotulo(rot: str) -> str | None:
    if not rot or len(rot) > 40:
        return None
    for campo, sins in SINONIMOS.items():
        if rot in sins:
            return campo
    # contém (ex.: "QTDE TOTAL", "DESCRIÇÃO DO ITEM")
    for campo in ("descricao", "quantidade", "observacao", "unidade", "codigo", "status", "fase"):
        for s in SINONIMOS[campo]:
            if len(s) >= 4 and rot.startswith(s):
                return campo
    return None


def detectar_cabecalho(grade: list[list[Any]]) -> tuple[int | None, dict[str, int]]:
    melhor, melhor_map = None, {}
    for i, linha in enumerate(grade[:MAX_LINHAS_CABECALHO]):
        mapa: dict[str, int] = {}
        for j, v in enumerate(linha):
            campo = _campo_do_rotulo(_rotulo(v))
            if campo and campo not in mapa:
                mapa[campo] = j
        if "codigo" in mapa and len(mapa) >= 2 and len(mapa) > len(melhor_map):
            melhor, melhor_map = i, mapa
    return melhor, melhor_map


def _inferir_por_conteudo(grade, inicio: int, mapa_un: dict, fixos: dict[str, int]) -> dict[str, int]:
    """Infere colunas a partir do conteúdo das linhas de dados."""
    linhas = grade[inicio:]
    n_col = max((len(l) for l in linhas), default=0)
    cont_cod = Counter()
    for l in linhas:
        for j, v in enumerate(l):
            if nz.eh_codigo(v):
                cont_cod[j] += 1
    col_cod = fixos.get("codigo")
    if col_cod is None:
        if not cont_cod:
            return {}
        col_cod = cont_cod.most_common(1)[0][0]
    dados = [l for l in linhas if len(l) > col_cod and nz.eh_codigo(l[col_cod]) and not nz.eh_codigo_kit(l[col_cod])]
    if not dados:
        dados = [l for l in linhas if len(l) > col_cod and nz.eh_codigo(l[col_cod])]
    usados = set(fixos.values()) | {col_cod}
    estat = {}
    for j in range(n_col):
        if j in usados:
            continue
        vals = [l[j] if j < len(l) else None for l in dados]
        nao_vazios = [v for v in vals if nz.texto(v)]
        if not nao_vazios:
            continue
        num = sum(1 for v in nao_vazios if nz.converter_numero(v)[0] is not None or nz.converter_numero(v)[1] == "erro_formula")
        uni = sum(1 for v in nao_vazios if nz.eh_unidade(v, mapa_un))
        comp = sum(len(nz.texto(v)) for v in nao_vazios) / len(nao_vazios)
        estat[j] = {"num": num / len(dados), "uni": uni / len(dados), "comp": comp, "preench": len(nao_vazios) / len(dados)}
    res = {"codigo": col_cod}
    if "descricao" not in fixos:
        cand = [(e["comp"] * e["preench"], j) for j, e in estat.items() if e["num"] < 0.5 and e["uni"] < 0.5]
        if cand:
            res["descricao"] = max(cand)[1]
    if "unidade" not in fixos:
        cand = [(e["uni"], j) for j, e in estat.items() if e["uni"] >= 0.3 and j != res.get("descricao")]
        if cand:
            res["unidade"] = max(cand)[1]
    if "quantidade" not in fixos:
        cand = [(e["num"], -j) for j, e in estat.items() if e["num"] >= 0.3 and j not in (res.get("descricao"), res.get("unidade"), fixos.get("unidade"))]
        if cand:
            res["quantidade"] = -max(cand)[1]
    return res


def detectar_mapeamento(grade, mapa_un: dict) -> Mapeamento:
    lin_cab, mapa_cab = detectar_cabecalho(grade)
    m = Mapeamento(linha_cabecalho=lin_cab)
    inicio = (lin_cab + 1) if lin_cab is not None else 0
    # valida coluna de código do cabeçalho pelo conteúdo
    if "codigo" in mapa_cab:
        col = mapa_cab["codigo"]
        abaixo = [l[col] for l in grade[inicio:] if len(l) > col and nz.texto(l[col])]
        if abaixo and sum(nz.eh_codigo(v) for v in abaixo) / len(abaixo) < 0.3:
            mapa_cab.pop("codigo")
    for campo, j in mapa_cab.items():
        setattr(m, campo, j)
        m.origem[campo] = "cabeçalho"
    if lin_cab is None:
        # sem cabeçalho: começa na primeira linha que contém código
        for i, l in enumerate(grade):
            if any(nz.eh_codigo(v) for v in l[:4]):
                inicio = i
                break
    inferido = _inferir_por_conteudo(grade, inicio, mapa_un, {k: v for k, v in mapa_cab.items()})
    for campo in ("codigo", "descricao", "unidade", "quantidade"):
        if getattr(m, campo) is None and campo in inferido:
            setattr(m, campo, inferido[campo])
            m.origem[campo] = "conteúdo"
    return m


# --------------------------------------------------------------------------- metadados
RX_SP = re.compile(r"\bSP\s*[-–]?\s*(\d{3,4}(?:\s*[-–]\s*\d{2})?)", re.I)
RX_OP = re.compile(r"\b(\d{3}\.[A-Z]{4}\.\d{4})\b")
RX_NUM_SP = re.compile(r"^\s*(\d{3}-\d{2})\s*$")
RX_REV = re.compile(r"^\s*(?:REV(?:IS[AÃ]O)?\.?\s*:?\s*)?R?\s*0*(\d{1,2})\s*$", re.I)


def extrair_metadados(grade, ate_linha: int) -> dict:
    meta: dict[str, Any] = {}
    textos = []
    for linha in grade[: max(ate_linha, 1)]:
        cel = [(j, nz.texto(v)) for j, v in enumerate(linha) if nz.texto(v)]
        for idx, (j, t) in enumerate(cel):
            textos.append(t)
            rot = _rotulo(t)
            prox = cel[idx + 1][1] if idx + 1 < len(cel) else ""
            # rótulo com valor na mesma célula (ex.: "ELABORADO POR: WILLIAN SANTIAGO")
            if ":" in t and t.split(":", 1)[1].strip():
                rot, prox = _rotulo(t.split(":", 1)[0]), t.split(":", 1)[1].strip()
            if re.fullmatch(r"R\d{1,2}", t.strip(), re.I):
                meta.setdefault("revisao", t)
            if rot.startswith("CLIENTE"):
                meta.setdefault("cliente", prox)
            elif rot.startswith(("VEICULO",)):
                meta.setdefault("veiculo", prox)
            elif rot.startswith(("ELABORA", "ELABORADO")):
                meta.setdefault("elaborador", prox or t.split(":", 1)[-1].strip())
            elif rot.startswith(("REVISAO", "REV")) and rot != "REVISADO":
                if prox:
                    meta.setdefault("revisao", prox)
            elif rot in ("PROJETO", "OP") or rot.startswith("N PROJETO") or rot.startswith("NO PROJETO") or rot.startswith("Nº PROJETO"):
                meta.setdefault("projeto", prox)
            if re.match(r"^REV\.?\s*\d+$", t, re.I):
                meta.setdefault("revisao", t)
    junto = " | ".join(textos)
    sp = RX_SP.search(junto)
    if sp:
        meta["sp"] = "SP-" + re.sub(r"\s*[-–]\s*", "-", sp.group(1))
    else:
        for t in textos:
            m = RX_NUM_SP.match(t)
            if m:
                meta["sp"] = "SP-" + m.group(1)
                break
    op = RX_OP.findall(junto)
    if op:
        meta["codigo_projeto"] = op[0]
    if "revisao" in meta:
        meta["revisao"] = normalizar_revisao(meta["revisao"])
    for esp in ("LME", "LMM", "LMH"):
        if re.search(rf"\b{esp}\b", junto):
            meta["especialidade"] = esp
    if "especialidade" not in meta:
        if "ELEL" in junto:
            meta["especialidade"] = "LME"
        elif "HIDR" in junto:
            meta["especialidade"] = "LMH"
    return {k: v for k, v in meta.items() if v not in (None, "")}


def normalizar_revisao(valor: Any) -> str:
    s = nz.texto(valor)
    if not s:
        return ""
    if isinstance(valor, (int, float)):
        return f"R{int(valor)}"
    m = RX_REV.match(s)
    if m:
        return f"R{int(m.group(1))}"
    return s.upper()


# --------------------------------------------------------------------------- leitura
def _cel(linha, j):
    if j is None or j >= len(linha):
        return None
    return linha[j]


def ler_lista(
    arquivo,
    aba: str | None = None,
    mapa_unidades: dict[str, str] | None = None,
    mapeamento_manual: dict[str, int | None] | None = None,
    qtd_simbolica_max: float | None = None,
) -> ResultadoLeitura:
    """Lê uma lista (padrão ou projeto) e devolve itens linha a linha + alertas."""
    mapa_un = mapa_unidades or UNIDADES_PADRAO
    lim_simb = float(qtd_simbolica_max if qtd_simbolica_max is not None else PARAMETROS_PADRAO["qtd_simbolica_max"])
    wb = _abrir(arquivo)
    ws = wb[aba] if aba else wb.worksheets[0]
    grade, cores = _grade(ws)
    m = detectar_mapeamento(grade, mapa_un)
    if mapeamento_manual:
        for campo, j in mapeamento_manual.items():
            if campo == "linha_cabecalho":
                m.linha_cabecalho = j
            else:
                setattr(m, campo, j)
                m.origem[campo] = "manual"
    if m.codigo is None:
        raise ValueError(f"Não foi possível identificar a coluna de CÓDIGO na aba '{ws.title}'.")

    # primeira linha de dados
    if m.linha_cabecalho is not None:
        inicio = m.linha_cabecalho + 1
    else:
        inicio = next((i for i, l in enumerate(grade) if nz.eh_codigo(_cel(l, m.codigo))), 0)
    metadados = extrair_metadados(grade, inicio if m.linha_cabecalho is None else m.linha_cabecalho)

    registros, alertas = [], []
    kit = {"codigo": "", "descricao": "", "qtd": 1.0}

    def alerta(linha_xl, codigo, tipo, sev, msg):
        alertas.append({"linha": linha_xl, "codigo": codigo, "tipo": tipo, "severidade": sev, "mensagem": msg})

    for i in range(inicio, len(grade)):
        linha = grade[i]
        linha_xl = i + 1
        cod_bruto = _cel(linha, m.codigo)
        desc = nz.texto(_cel(linha, m.descricao))
        un_bruta = _cel(linha, m.unidade)
        qtd_bruta = _cel(linha, m.quantidade)
        status = nz.texto(_cel(linha, m.status))
        obs = nz.texto(_cel(linha, m.observacao))
        fase = nz.texto(_cel(linha, m.fase))
        cod_txt = nz.texto(cod_bruto)
        if not any(nz.texto(v) for v in linha):
            continue
        if _rotulo(cod_txt) == "LEGENDA" or _rotulo(desc) == "LEGENDA":
            break
        cod = nz.normalizar_codigo(cod_bruto)

        # ---- kit / grupo
        if cod and nz.eh_codigo_kit(cod):
            mult, _ = nz.converter_numero(qtd_bruta)
            if mult is None:
                mult, _ = nz.converter_numero(un_bruta)  # LMH: KIT | 1 invertidos
            kit = {"codigo": cod, "descricao": desc, "qtd": mult if mult and mult > 0 else 1.0}
            registros.append(_registro(linha_xl, "KIT", kit, cod_txt, cod, desc, un_bruta, "", qtd_bruta, mult, None, status, obs, fase, None))
            continue

        # ---- linhas sem código válido
        if not cod or not nz.eh_codigo(cod):
            qn, _ = nz.converter_numero(qtd_bruta)
            if cod_txt and len(cod_txt) <= 40 and qn is not None:
                alerta(linha_xl, cod_txt, "CODIGO_FORMATO", "ALTA", f"Código fora do padrão: '{cod_txt}'")
                registros.append(_registro(linha_xl, "SEM_CODIGO", kit, cod_txt, cod, desc, un_bruta, "", qtd_bruta, qn, None, status, obs, fase, None))
            elif not cod_txt and desc and qn is not None:
                alerta(linha_xl, "", "SEM_CODIGO", "ALTA", f"Linha com quantidade ({qtd_bruta}) e sem código: '{desc[:60]}'")
                registros.append(_registro(linha_xl, "SEM_CODIGO", kit, "", "", desc, un_bruta, "", qtd_bruta, qn, None, status, obs, fase, None))
            # demais: títulos de seção ("Veículo / Estruturação", "SISTEMA HIDRÁULICO")
            continue

        # ---- item
        # quantidade e unidade invertidas
        if (nz.converter_numero(qtd_bruta)[0] is None and nz.eh_unidade(qtd_bruta, mapa_un)
                and nz.converter_numero(un_bruta)[0] is not None and not nz.eh_unidade(un_bruta, mapa_un)):
            alerta(linha_xl, cod, "QTD_UNID_INVERTIDAS", "MÉDIA", f"Quantidade e unidade invertidas (UNID='{un_bruta}', QTD='{qtd_bruta}') — corrigido na leitura")
            un_bruta, qtd_bruta = qtd_bruta, un_bruta

        qtd, problema = nz.converter_numero(qtd_bruta)
        un = nz.normalizar_unidade(un_bruta, mapa_un)
        cor = cores[i][m.codigo] if m.codigo < len(cores[i]) else None

        if nz.codigo_tem_espacos(cod_bruto):
            alerta(linha_xl, cod, "CODIGO_ESPACOS", "BAIXA", f"Código com espaços extras: '{cod_bruto}' (normalizado para '{cod}')")
        if not nz.codigo_formato_valido(cod):
            alerta(linha_xl, cod, "CODIGO_FORMATO", "MÉDIA", f"Código fora do formato usual XX.XXXX.0000: '{cod}'")
        if problema == "vazio":
            alerta(linha_xl, cod, "QTD_VAZIA", "ALTA", "Quantidade não informada")
        elif problema == "erro_formula":
            alerta(linha_xl, cod, "QTD_ERRO", "ALTA", f"Quantidade com erro de fórmula ({nz.texto(qtd_bruta)}) — provável vínculo externo quebrado")
        elif problema == "nao_numerico":
            alerta(linha_xl, cod, "QTD_NAO_NUMERICA", "ALTA", f"Quantidade não numérica: '{qtd_bruta}'")
        elif problema == "texto":
            alerta(linha_xl, cod, "QTD_TEXTO", "BAIXA", f"Quantidade digitada como texto: '{qtd_bruta}'")
        if qtd is not None:
            if qtd < 0:
                alerta(linha_xl, cod, "QTD_NEGATIVA", "ALTA", f"Quantidade negativa: {qtd:g}")
            elif qtd == 0:
                alerta(linha_xl, cod, "QTD_ZERO", "MÉDIA", "Quantidade igual a zero")
            elif qtd <= lim_simb:
                alerta(linha_xl, cod, "QTD_SIMBOLICA", "MÉDIA", f"Quantidade simbólica ({qtd:g}) — item não quantificado")
        if not nz.texto(un_bruta):
            alerta(linha_xl, cod, "UNID_VAZIA", "MÉDIA", "Unidade não informada")
        elif not nz.eh_unidade(un_bruta, mapa_un):
            alerta(linha_xl, cod, "UNID_DESCONHECIDA", "BAIXA", f"Unidade não cadastrada na tabela de equivalência: '{nz.texto(un_bruta)}'")
        if not desc:
            alerta(linha_xl, cod, "DESC_VAZIA", "MÉDIA", "Descrição não informada")
        if cor in COR_EXCLUIDO:
            alerta(linha_xl, cod, "MARCADO_EXCLUIDO", "INFO", "Item destacado em vermelho (legenda: ITENS EXCLUÍDOS) — verificar")

        registros.append(_registro(linha_xl, "ITEM", kit, cod_txt, cod, desc, un_bruta, un, qtd_bruta, qtd, problema, status, obs, fase, cor))

    df = pd.DataFrame(registros, columns=COLUNAS_ITENS)
    # duplicado dentro do mesmo kit
    itens = df[df["tipo"] == "ITEM"]
    if not itens.empty:
        dup = itens[itens.duplicated(["kit_codigo", "codigo"], keep=False)]
        for (k, c), g in dup.groupby(["kit_codigo", "codigo"]):
            onde = f"no kit {k}" if k else "na lista"
            alertas.append({"linha": int(g["linha"].iloc[1]), "codigo": c, "tipo": "DUPLICADO",
                            "severidade": "MÉDIA",
                            "mensagem": f"Código repetido {len(g)}x {onde} (linhas {', '.join(map(str, g['linha']))})"})

    esp = metadados.get("especialidade")
    pref = Counter(_especialidade_por_codigo(c) for c in itens["codigo"]) if not itens.empty else Counter()
    pref.pop(None, None)
    esp_cod = pref.most_common(1)[0][0] if pref else None
    return ResultadoLeitura(
        aba=ws.title, itens=df, mapeamento=m, metadados=metadados, alertas=alertas,
        especialidade_sugerida=esp_cod or esp,
        hash_arquivo=hash_conteudo(arquivo),
    )


COLUNAS_ITENS = [
    "linha", "tipo", "kit_codigo", "kit_descricao", "kit_qtd", "codigo_original", "codigo",
    "descricao", "unidade_original", "unidade", "qtd_original", "qtd", "qtd_problema", "qtd_total",
    "status_origem", "observacao", "fase", "cor", "fornecimento_cliente",
]


def _registro(linha, tipo, kit, cod_txt, cod, desc, un_bruta, un, qtd_bruta, qtd, problema, status, obs, fase, cor):
    em_kit = tipo != "KIT" and kit["codigo"]
    qtd_total = None
    if qtd is not None:
        qtd_total = qtd * (kit["qtd"] if em_kit else 1.0)
    cliente = cod.endswith(".C") or _rotulo(status) == "CLIENTE" or _rotulo(fase) == "CLIENTE"
    return {
        "linha": linha, "tipo": tipo,
        "kit_codigo": kit["codigo"] if em_kit else "",
        "kit_descricao": kit["descricao"] if em_kit else "",
        "kit_qtd": kit["qtd"] if em_kit else None,
        "codigo_original": cod_txt, "codigo": cod, "descricao": desc,
        "unidade_original": nz.texto(un_bruta), "unidade": un,
        "qtd_original": nz.texto(qtd_bruta), "qtd": qtd, "qtd_problema": problema, "qtd_total": qtd_total,
        "status_origem": status, "observacao": obs, "fase": fase, "cor": cor,
        "fornecimento_cliente": bool(cliente) and tipo == "ITEM",
    }


# --------------------------------------------------------------------------- consolidação
def consolidar(itens: pd.DataFrame) -> pd.DataFrame:
    """Agrupa por código: soma quantidades (kits × componentes) e reúne kits/linhas.

    Retorna uma linha por código com: descricao, unidade, qtd (soma), ocorrencias,
    kits, linhas, unidades_distintas, qtd_incompleta, fornecimento_cliente, status_origem.
    """
    base = itens[itens["tipo"] == "ITEM"].copy()
    colunas = ["codigo", "descricao", "unidade", "unidade_original", "qtd", "ocorrencias", "kits", "linhas",
               "unidades_distintas", "descricoes_distintas", "qtd_incompleta", "fornecimento_cliente", "status_origem"]
    if base.empty:
        return pd.DataFrame(columns=colunas)
    linhas = []
    for cod, g in base.groupby("codigo", sort=False):
        qtds = g["qtd_total"]
        unidades = [u for u in g["unidade"] if u]
        un = Counter(unidades).most_common(1)[0][0] if unidades else ""
        un_orig = next((u for u, n in zip(g["unidade_original"], g["unidade"]) if n == un and u), "")
        descs = [d for d in g["descricao"] if d]
        kits = [k for k in dict.fromkeys(g["kit_codigo"]) if k]
        linhas.append({
            "codigo": cod,
            "descricao": descs[0] if descs else "",
            "unidade": un,
            "unidade_original": un_orig,
            "qtd": float(qtds.sum()) if qtds.notna().any() else None,
            "ocorrencias": len(g),
            "kits": ", ".join(kits),
            "linhas": ", ".join(str(int(x)) for x in g["linha"]),
            "unidades_distintas": ", ".join(sorted(set(unidades))) if len(set(unidades)) > 1 else "",
            "descricoes_distintas": len({nz.normalizar_descricao(d) for d in descs}),
            "qtd_incompleta": bool(qtds.isna().any()),
            "fornecimento_cliente": bool(g["fornecimento_cliente"].any()),
            "status_origem": ", ".join(s for s in dict.fromkeys(g["status_origem"]) if s),
        })
    return pd.DataFrame(linhas, columns=colunas)

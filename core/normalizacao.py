"""Normalização de códigos, unidades, descrições e números.

Regras extraídas da planilha de referência:
* o código é a chave de identificação; diferenças de espaços (inclusive NBSP) e
  de caixa não podem gerar "não encontrado";
* quantidades chegam como número, texto com vírgula ("0,1") ou erro de fórmula
  ("#VALUE!");
* unidades aparecem com grafias distintas (PC/PÇ/UN, M/MT/mt).
"""
from __future__ import annotations

import math
import re
import unicodedata
from difflib import SequenceMatcher
from typing import Any

# Formato típico: XX.XXXX.0000 com sufixo opcional (.C, .AL, .ZB ...)
# Ex.: EE.CABO.0072 | FR.DIVS.1090.C | 200.ELEL.6046 | PF.7504F.4,2X25.ZB
RX_CODIGO_PADRAO = re.compile(r"^[A-Z]{2,3}\.[A-Z0-9]{2,6}\.\d{4}(\.[A-Z0-9]{1,3})?$")
RX_CODIGO_KIT = re.compile(r"^\d{3}\.[A-Z]{3,5}\.\d{3,5}$")
RX_CODIGO_GENERICO = re.compile(r"^[A-Z0-9]{2,5}\.[A-Z0-9,]{2,10}(\.[A-Z0-9,]{1,10}){0,3}$")
RX_ESPACOS = re.compile(r"[\s ​﻿]+")
ERROS_EXCEL = {"#VALUE!", "#REF!", "#N/A", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}


def texto(valor: Any) -> str:
    """Converte qualquer valor de célula em texto limpo (sem espaços nas pontas)."""
    if valor is None:
        return ""
    if isinstance(valor, float) and math.isnan(valor):
        return ""
    s = str(valor).replace(" ", " ").replace("﻿", "").replace("​", "")
    return s.strip()


def normalizar_codigo(valor: Any) -> str:
    """Chave de comparação: maiúsculas e sem nenhum espaço."""
    s = texto(valor)
    if not s:
        return ""
    s = RX_ESPACOS.sub("", s).upper()
    # traços/pontos tipográficos comuns
    s = s.replace("–", "-").replace("—", "-").replace("·", ".")
    return s


def codigo_tem_espacos(valor: Any) -> bool:
    if valor is None:
        return False
    s = str(valor)
    return s != s.strip() or bool(re.search(r"\S[\s ]+\S", s)) or " " in s


def eh_codigo(valor: Any) -> bool:
    """Indica se o valor tem cara de código de material/kit."""
    c = normalizar_codigo(valor)
    if not c or len(c) < 6 or len(c) > 40:
        return False
    return bool(RX_CODIGO_GENERICO.match(c))


def eh_codigo_kit(valor: Any) -> bool:
    """Códigos de kit/conjunto começam com 3 dígitos: 100.UNML.2170, 200.ELEL.6046."""
    return bool(RX_CODIGO_KIT.match(normalizar_codigo(valor)))


def codigo_formato_valido(codigo_norm: str) -> bool:
    """Valida o formato usual XX.XXXX.0000 (aceita sufixo e códigos de fixadores)."""
    if not codigo_norm:
        return False
    if RX_CODIGO_PADRAO.match(codigo_norm) or RX_CODIGO_KIT.match(codigo_norm):
        return True
    # Fixadores: PF.7504F.4,2X25.ZB | AR.125.M06.ZB | RB.7337A.535.AL
    if re.match(r"^(PF|AR|RB|PC|PO|PRF|PG|PR|PCA|ARR)\.", codigo_norm):
        return True
    return False


def remover_acentos(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def normalizar_descricao(valor: Any) -> str:
    s = remover_acentos(texto(valor).upper())
    s = s.replace("º", "O").replace("ª", "A").replace("²", "2").replace("³", "3")
    s = re.sub(r"[^A-Z0-9/,.\-X ]+", " ", s)
    s = re.sub(r"(?<!\d)\.|\.(?!\d)", " ", s)       # ponto de abreviação (FLEX.) — mantém 1.5
    s = re.sub(r"\s*([/,\-])\s*", r"\1", s)
    s = RX_ESPACOS.sub(" ", s).strip()
    return s


def similaridade(a: Any, b: Any) -> float:
    """Similaridade 0..1 entre descrições normalizadas (token + sequência)."""
    na, nb = normalizar_descricao(a), normalizar_descricao(b)
    if not na and not nb:
        return 1.0
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    seq = SequenceMatcher(None, na, nb).ratio()
    ta, tb = set(na.split()), set(nb.split())
    jac = len(ta & tb) / len(ta | tb) if ta | tb else 0.0
    return round(max(seq, (seq + jac) / 2), 4)


def normalizar_unidade(valor: Any, mapa: dict[str, str] | None = None) -> str:
    s = remover_acentos(texto(valor).upper()).replace(".", "").strip()
    if not s:
        return ""
    if mapa:
        if s in mapa:
            return mapa[s]
        bruto = texto(valor).upper().strip().replace(".", "")
        if bruto in mapa:
            return mapa[bruto]
    return s


def eh_unidade(valor: Any, mapa: dict[str, str]) -> bool:
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        return False
    s = texto(valor).upper().replace(".", "")
    if not s or len(s) > 10:
        return False
    return s in mapa or remover_acentos(s) in mapa


def converter_numero(valor: Any) -> tuple[float | None, str | None]:
    """Converte quantidade. Retorna (número, problema).

    problema ∈ {None, 'vazio', 'erro_formula', 'texto', 'nao_numerico'}
    """
    if valor is None:
        return None, "vazio"
    if isinstance(valor, bool):
        return None, "nao_numerico"
    if isinstance(valor, (int, float)):
        if isinstance(valor, float) and math.isnan(valor):
            return None, "vazio"
        return float(valor), None
    s = texto(valor)
    if not s:
        return None, "vazio"
    if s.upper() in ERROS_EXCEL or s.startswith("#"):
        return None, "erro_formula"
    s2 = s.replace(" ", "")
    # 1.234,5 -> 1234.5 | 0,1 -> 0.1
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", s2):
        s2 = s2.replace(".", "").replace(",", ".")
    else:
        s2 = s2.replace(",", ".")
    try:
        return float(s2), "texto"
    except ValueError:
        return None, "nao_numerico"


def distancia_edicao(a: str, b: str, limite: int = 2) -> int:
    """Levenshtein com corte (retorna limite+1 se exceder)."""
    if abs(len(a) - len(b)) > limite:
        return limite + 1
    anterior = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        atual = [i] + [0] * len(b)
        menor = atual[0]
        for j, cb in enumerate(b, 1):
            atual[j] = min(anterior[j] + 1, atual[j - 1] + 1, anterior[j - 1] + (ca != cb))
            menor = min(menor, atual[j])
        if menor > limite:
            return limite + 1
        anterior = atual
    return anterior[-1]


def _bloco_numerico_equivalente(a: str, b: str) -> bool:
    """EE.INTT.00067 x EE.INTT.0067: mesmos blocos, diferença só em zeros à esquerda."""
    pa, pb = a.split("."), b.split(".")
    if len(pa) != len(pb):
        return False
    dif = [(x, y) for x, y in zip(pa, pb) if x != y]
    return len(dif) == 1 and dif[0][0].isdigit() and dif[0][1].isdigit() and int(dif[0][0]) == int(dif[0][1])


def _so_digito_trocado(a: str, b: str) -> bool:
    """Diferença apenas na troca de um dígito do mesmo tamanho (ex.: 0027 x 0028):
    códigos sequenciais legítimos, não é erro de digitação."""
    if len(a) != len(b):
        return False
    dif = [(x, y) for x, y in zip(a, b) if x != y]
    return len(dif) == 1 and dif[0][0].isdigit() and dif[0][1].isdigit()


_CONFUSOES = str.maketrans({"O": "0", "I": "1", "L": "1", "S": "5", "B": "8"})


def codigo_parecido(codigo: str, candidatos) -> str | None:
    """Sugere o código de referência quando `codigo` parece um erro de digitação:
    zeros à esquerda (00067 x 0067), letra trocada por número (O x 0),
    letra faltando/sobrando no prefixo (EE.RLD x EE.RLDD) ou ponto/sufixo a mais.
    Trocas de um dígito no número sequencial NÃO são sinalizadas."""
    if not codigo:
        return None
    for cand in candidatos:
        if cand == codigo:
            continue
        if _bloco_numerico_equivalente(codigo, cand):
            return cand
        if codigo.translate(_CONFUSOES) == cand.translate(_CONFUSOES):
            return cand
        if codigo.replace(".", "") == cand.replace(".", ""):
            return cand
        if distancia_edicao(codigo, cand, 1) <= 1 and not _so_digito_trocado(codigo, cand):
            # inserção/remoção de caractere ou troca de letra
            return cand
    return None

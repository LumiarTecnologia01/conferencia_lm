"""Configurações gerais, caminhos e constantes de negócio."""
from __future__ import annotations

import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
# Local: data/ · Railway: volume em RAILWAY_VOLUME_MOUNT_PATH (ou CONFERENCIA_DATA_DIR)
_data_env = os.environ.get("CONFERENCIA_DATA_DIR") or os.environ.get("RAILWAY_VOLUME_MOUNT_PATH")
DATA_DIR = Path(_data_env) if _data_env else (BASE_DIR / "data")
DB_PATH = Path(os.environ.get("CONFERENCIA_DB", DATA_DIR / "conferencia.db"))
UPLOAD_DIR = DATA_DIR / "arquivos"

APP_NOME = "Conferência de Listas de Materiais"
APP_SIGLA = "CLM"
APP_VERSAO = "1.3.0"

ESPECIALIDADES: dict[str, str] = {
    "LME": "Lista de Materiais Elétrica",
    "LMM": "Lista de Materiais Mecânica",
    "LMH": "Lista de Materiais Hidráulica",
}

# Especialidades das unidades móveis (cada uma tem seus próprios padrões LME/LMM/LMH)
SEGMENTOS: list[str] = ["Clínico", "Oftalmológico", "Castra Móvel", "Odontológico", "Farmácia"]
SEGMENTO_LEGADO = "Clínico"   # padrões/conferências cadastrados antes da separação por especialidade

# Palavras que indicam a especialidade no nome do arquivo ou no cabeçalho da lista (sugestão automática)
PALAVRAS_SEGMENTO: dict[str, tuple[str, ...]] = {
    "Oftalmológico": ("OFTALM",),
    "Castra Móvel": ("CASTRA",),
    "Odontológico": ("ODONTO",),
    "Farmácia": ("FARMAC", "FARMÁC"),
    "Clínico": ("CLINIC", "CLÍNIC"),
}


def _sem_acento(texto: str) -> str:
    import unicodedata
    return "".join(ch for ch in unicodedata.normalize("NFD", texto.upper()) if unicodedata.category(ch) != "Mn")


def sugerir_segmento(*textos: str) -> str | None:
    """Sugere a especialidade pelo nome do arquivo/aba/cabeçalho. Os textos são avaliados na ordem recebida
    (o primeiro que indicar uma especialidade prevalece — normalmente o nome do arquivo)."""
    for texto in textos:
        alvo = _sem_acento(texto or "")
        for seg, palavras in PALAVRAS_SEGMENTO.items():
            if any(_sem_acento(p) in alvo for p in palavras):
                return seg
    return None


# Status por item
ST_CONFORME = "CONFORME"
ST_DIVERGENTE = "DIVERGENTE"
ST_AUSENTE = "AUSENTE NO PROJETO"
ST_NAO_PREVISTO = "NÃO PREVISTO NO PADRÃO"
ST_INSUMO = "INSUMO"   # fora do padrão, mas cadastrado na base de insumos
STATUS_ORDEM = [ST_DIVERGENTE, ST_AUSENTE, ST_NAO_PREVISTO, ST_INSUMO, ST_CONFORME]

ROTULO_STATUS = {
    ST_CONFORME: "Conforme",
    ST_DIVERGENTE: "Divergente",
    ST_AUSENTE: "Ausente no projeto",
    ST_NAO_PREVISTO: "Não previsto no padrão",
    ST_INSUMO: "Insumo",
}

STATUS_CORES = {
    ST_CONFORME: "#2E7D32",
    ST_DIVERGENTE: "#EF6C00",
    ST_AUSENTE: "#C62828",
    ST_NAO_PREVISTO: "#8E5BB8",
    ST_INSUMO: "#8A8A8A",      # neutro: não é problema da lista
}

# Aderência multiprojeto (aba Consolidado)
AD_NAO_ENCONTRADO = "Não Encontrado"
AD_ALTA = "Divergência Alta"
AD_MODERADA = "Divergência Moderada"
AD_BAIXA = "Divergência Baixa"
AD_CONFORME = "Conforme"
ADERENCIA_CORES = {
    AD_CONFORME: "#2E7D32",
    AD_BAIXA: "#F9A825",
    AD_MODERADA: "#EF6C00",
    AD_ALTA: "#C62828",
    AD_NAO_ENCONTRADO: "#616161",
}

# Parâmetros padrão (editáveis em Configurações)
PARAMETROS_PADRAO: dict[str, str] = {
    "tolerancia_qtd_pct": "0",        # % de tolerância na quantidade
    "tolerancia_qtd_abs": "0",        # tolerância absoluta na quantidade
    "limiar_descricao": "0.85",       # similaridade mínima de descrição
    "qtd_simbolica_max": "0.001",     # abaixo disso a qtd é considerada simbólica
    "empresa": "Engenharia",          # nome exibido nos relatórios
    "usuario_padrao": "",
}

# Unidades equivalentes (alias -> unidade canônica)
UNIDADES_PADRAO: dict[str, str] = {
    "PC": "PC", "PÇ": "PC", "PÇS": "PC", "PCS": "PC", "PECA": "PC", "PEÇA": "PC",
    "PECAS": "PC", "PEÇAS": "PC", "UN": "PC", "UND": "PC", "UNID": "PC",
    "UNIDADE": "PC", "UNI": "PC", "U": "PC",
    "M": "M", "MT": "M", "MTS": "M", "MTR": "M", "METRO": "M", "METROS": "M", "ML": "M",
    "M2": "M2", "M²": "M2", "MT2": "M2",
    "M3": "M3", "M³": "M3",
    "KIT": "CJ", "CJ": "CJ", "CONJ": "CJ", "CONJUNTO": "CJ",
    "JG": "JG", "JOGO": "JG",
    "PR": "PR", "PAR": "PR",
    "RL": "RL", "ROLO": "RL",
    "CH": "CH", "CHP": "CH", "CHAPA": "CH",
    "BR": "BR", "BARRA": "BR",
    "LT": "LT", "LTS": "LT", "LATA": "LT",
    "L": "L", "LITRO": "L",
    "GL": "GL", "GALAO": "GL", "GALÃO": "GL",
    "KG": "KG", "G": "G",
    "FR": "FR", "FRASCO": "FR",
    "CX": "CX", "CAIXA": "CX",
    "PCT": "PCT", "PACOTE": "PCT",
    "TB": "TB", "TUBO": "TB",
    "MO": "SV", "SV": "SV", "SERV": "SV", "SERVICO": "SV", "SERVIÇO": "SV", "H": "H",
}

FORMATOS_EXCEL = ["xlsx", "xlsm"]

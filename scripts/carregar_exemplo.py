"""Carrega a planilha de referência "Conferência Listas x Padrão - Clínico.xlsx" no banco.

* Abas ocultas "LME/LMM/LMH Padrão" → padrões (revisão lida do cabeçalho);
* Abas 1–15 → conferências dos 5 projetos em cada especialidade.

Uso:
    python scripts/carregar_exemplo.py [caminho_da_planilha] [--banco caminho.db]
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from core.config import BASE_DIR, DB_PATH  # noqa: E402
from core.database import BancoDados  # noqa: E402
from core.leitor_excel import ler_lista, listar_abas  # noqa: E402
from core.motor_conferencia import ParametrosConferencia, conferir  # noqa: E402

PADRAO_ARQ = BASE_DIR / "exemplos" / "Conferencia_Listas_x_Padrao_Clinico.xlsx"
ABAS_PADRAO = {"LME Padrão": "LME", "LMM Padrão": "LMM", "LMH Padrão": "LMH"}


def carregar(arquivo: Path, banco: Path, usuario: str = "carga inicial", segmento: str = "Clínico") -> None:
    db = BancoDados(banco)
    dados = arquivo.read_bytes()
    par = ParametrosConferencia.de_dict(db.parametros(), db.unidades())
    padroes = {}
    for aba, esp in ABAS_PADRAO.items():
        r = ler_lista(dados, aba, db.unidades())
        rev = r.metadados.get("revisao") or "R0"
        existente = db.listar_padroes(esp, segmento)
        if rev in set(existente["revisao"]):
            padroes[esp] = int(existente[existente["revisao"] == rev]["id"].iloc[0])
            print(f"Padrão {esp} rev. {rev} já cadastrado (id {padroes[esp]}).")
            continue
        padroes[esp] = db.salvar_padrao(esp, rev, r.itens, segmento=segmento, titulo=f"Padrão {segmento} {esp} — {r.metadados.get('codigo_projeto', '')}",
                                        descricao="Carga inicial a partir da planilha de conferência (aba oculta).",
                                        arquivo=arquivo.name, aba=aba, hash_arquivo=r.hash_arquivo,
                                        metadados=r.metadados, alertas=r.alertas, usuario=usuario)
        print(f"Padrão {esp} rev. {rev}: {r.itens_validos['codigo'].nunique()} códigos, {len(r.alertas)} alertas")
    if not db.listar_conferencias().empty:
        print("Já existem conferências no banco; projetos de exemplo não foram recarregados.")
        return
    for info in listar_abas(dados):
        if not info["visivel"] or not info["aba"].isdigit():
            continue
        r = ler_lista(dados, info["aba"], db.unidades())
        esp = r.especialidade_sugerida
        if esp not in padroes:
            continue
        numero = r.metadados.get("sp") or f"ABA-{info['aba']}"
        numero = numero if numero.count("-") >= 2 else numero + "-26"   # SP-462 -> SP-462-26
        proj = db.obter_ou_criar_projeto(numero, r.metadados.get("projeto", ""), r.metadados.get("cliente", ""),
                                         r.metadados.get("veiculo", ""))
        lid = db.salvar_lista(proj, esp, r.itens, segmento=segmento, revisao=r.metadados.get("revisao", ""), arquivo=arquivo.name,
                              aba=info["aba"], hash_arquivo=r.hash_arquivo, metadados=r.metadados,
                              mapeamento=r.mapeamento.como_dict())
        res = conferir(db.itens_padrao(padroes[esp]), r.itens, r.alertas, par, db.mapa_insumos())
        cid = db.salvar_conferencia(proj, lid, padroes[esp], esp, res, parametros=par.como_dict(), usuario=usuario,
                                    observacoes=f"Aba {info['aba']} da planilha de referência")
        print(f"Conferência {cid}: aba {info['aba']:>2} · {esp} · {numero:<11} · conformidade {res.resumo['indice_conformidade']}%")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("arquivo", nargs="?", default=str(PADRAO_ARQ))
    ap.add_argument("--banco", default=str(DB_PATH))
    a = ap.parse_args()
    carregar(Path(a.arquivo), Path(a.banco))

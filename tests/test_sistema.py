"""Testes automatizados por módulo. Executar:  python -m pytest -q"""
from __future__ import annotations

import io
import sys
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from core import normalizacao as nz  # noqa: E402
from core.aderencia import candidatos_inclusao, classificar, matriz_aderencia  # noqa: E402
from core.config import (AD_ALTA, AD_BAIXA, AD_CONFORME, AD_MODERADA, AD_NAO_ENCONTRADO, ST_AUSENTE,  # noqa: E402
                         ST_CONFORME, ST_DIVERGENTE, ST_NAO_PREVISTO, UNIDADES_PADRAO)
from core.database import BancoDados  # noqa: E402
from core.exportacao import gerar_excel_conferencia, gerar_pdf_conferencia  # noqa: E402
from core.leitor_excel import consolidar, ler_lista, listar_abas  # noqa: E402
from core.motor_conferencia import ParametrosConferencia, conferir  # noqa: E402

REF = Path(__file__).resolve().parent.parent / "exemplos" / "Conferencia_Listas_x_Padrao_Clinico.xlsx"


def planilha(linhas: list[list]) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    for l in linhas:
        ws.append(l)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ------------------------------------------------------------------ normalização
class TestNormalizacao:
    def test_codigo_espacos_e_caixa(self):
        assert nz.normalizar_codigo(" hd.adpt.1028 ") == "HD.ADPT.1028"
        assert nz.normalizar_codigo("EE.CABO.0050 ") == "EE.CABO.0050"
        assert nz.normalizar_codigo("EE. CABO .0050") == "EE.CABO.0050"

    def test_kit(self):
        assert nz.eh_codigo_kit("200.ELEL.6046")
        assert not nz.eh_codigo_kit("EE.CABO.0072")

    def test_numeros(self):
        assert nz.converter_numero("0,1") == (0.1, "texto")
        assert nz.converter_numero(30) == (30.0, None)
        assert nz.converter_numero("#VALUE!") == (None, "erro_formula")
        assert nz.converter_numero(None) == (None, "vazio")
        assert nz.converter_numero("1.234,5")[0] == 1234.5

    def test_unidades_equivalentes(self):
        assert nz.normalizar_unidade("PÇ", UNIDADES_PADRAO) == nz.normalizar_unidade("UN ", UNIDADES_PADRAO) == "PC"
        assert nz.normalizar_unidade("mt", UNIDADES_PADRAO) == "M"

    def test_codigo_parecido(self):
        assert nz.codigo_parecido("EE.INTT.00067", {"EE.INTT.0067"}) == "EE.INTT.0067"
        assert nz.codigo_parecido("EE.RLD.0120", {"EE.RLDD.0120"}) == "EE.RLDD.0120"
        # códigos sequenciais legítimos não são "erro de digitação"
        assert nz.codigo_parecido("EE.CABO.0027", {"EE.CABO.0028"}) is None

    def test_similaridade(self):
        assert nz.similaridade("CABO FLEX. 1.5  MM2", "cabo flex 1.5 mm2") >= 0.95
        assert nz.similaridade("TORNEIRA", "DISJUNTOR BIPOLAR") < 0.5


# ------------------------------------------------------------------ leitura
class TestLeitor:
    def test_lista_sem_cabecalho_ordem_variavel(self):
        dados = planilha([["Projeto:", "X"], [], ["HD.CUBA.0008", "CUBA", "PÇ", 1],
                          ["HD.VALV.0001", "VALVULA", "PC", 2], ["HD.SFAO.0001", "SIFAO", 1, "PÇ"]])
        r = ler_lista(dados)
        it = r.itens_validos.set_index("codigo")
        assert it.loc["HD.VALV.0001", "qtd"] == 2
        # QTD e UNID invertidas na última linha são corrigidas e sinalizadas
        assert it.loc["HD.SFAO.0001", "qtd"] == 1 and it.loc["HD.SFAO.0001", "unidade"] == "PC"
        assert any(a["tipo"] == "QTD_UNID_INVERTIDAS" for a in r.alertas)

    def test_cabecalho_sinonimos(self):
        dados = planilha([["OP", "100.UNML.2172"], ["CÓDIGO", "DESCRIÇÃO", "Un", "Posição/Fase", "total"],
                          ["EE.CABO.0072", "CABO", "M", "ELETRICA", 30]])
        r = ler_lista(dados)
        assert r.mapeamento.quantidade == 4 and r.mapeamento.unidade == 2
        assert r.itens_validos.iloc[0]["qtd"] == 30

    def test_kits_multiplicam_quantidade(self):
        dados = planilha([["CÓDIGO", "DESCRIÇÃO", "QTDE", "UNID"],
                          ["200.RVIS.2815", "KIT LATERAL", 2, "KIT"], ["FR.CHAL.1023", "CHAPA", 1.5, "CH"],
                          ["200.RVIS.2816", "KIT TETO", 1, "KIT"], ["FR.CHAL.1023", "CHAPA", 1, "CH"]])
        cons = consolidar(ler_lista(dados).itens).set_index("codigo")
        assert cons.loc["FR.CHAL.1023", "qtd"] == pytest.approx(4.0)   # 2×1,5 + 1×1
        assert cons.loc["FR.CHAL.1023", "ocorrencias"] == 2

    def test_inconsistencias(self):
        dados = planilha([["CÓDIGO", "DESCRIÇÃO", "UNID", "QTDE"],
                          ["EE.CABO.0050 ", "CABO", "MT", "#VALUE!"], ["EE.INTT.00067", "TOMADA", "", 0],
                          ["", "BOMBA - VERIFICAR", "PÇ", -1], ["EE.CABO.0050", "CABO", "MT", 0.0001]])
        tipos = {a["tipo"] for a in ler_lista(dados).alertas}
        assert {"CODIGO_ESPACOS", "QTD_ERRO", "CODIGO_FORMATO", "UNID_VAZIA", "QTD_ZERO", "SEM_CODIGO",
                "QTD_SIMBOLICA", "DUPLICADO"} <= tipos

    @pytest.mark.skipif(not REF.exists(), reason="planilha de referência ausente")
    def test_planilha_referencia_todas_abas(self):
        for a in listar_abas(REF.read_bytes()):
            if a["aba"] == "Consolidado":
                continue
            r = ler_lista(REF.read_bytes(), a["aba"])
            assert len(r.itens_validos) > 20, a["aba"]
            assert r.mapeamento.codigo is not None
        meta = ler_lista(REF.read_bytes(), "LME Padrão").metadados
        assert meta["revisao"] == "R1" and meta["codigo_projeto"] == "200.ELEL.5952"


# ------------------------------------------------------------------ motor
def _itens(linhas):
    dados = planilha([["CÓDIGO", "DESCRIÇÃO", "UNID", "QTDE"], *linhas])
    return ler_lista(dados)


class TestMotor:
    def setup_method(self):
        self.pad = _itens([["EE.CABO.0027", "CABO FLEX 1.5 MM2 PRETO", "MT", 40],
                           ["EE.CABO.0028", "CABO FLEX 1.5 MM2 VERMELHO", "MT", 40],
                           ["EE.CVDJ.0165", "MINIDISJUNTOR 10A", "PÇ", 1],
                           ["EE.LAMP.1032", "REFLETOR LED 20W", "PC", 1],
                           ["EE.INTT.0067", "TOMADA 2P+T", "PC", 2],
                           ["EE.FUSV.0005", "FUSIVEL LAMINA 10A", "PC", 1]])

    def test_classificacao(self):
        prj = _itens([["EE.CABO.0027 ", "cabo flex 1.5 mm2 preto", "M", 40],     # conforme (espaço, unid eq.)
                      ["EE.CABO.0028", "CABO FLEX 1.5 MM2 VERMELHO", "MT", 25],   # qtd
                      ["EE.CVDJ.0165", "MINIDISJUNTOR 10A", "M", 1],              # unidade
                      ["EE.LAMP.1032", "TORNEIRA CLINICA", "PC", 1],              # descrição
                      ["EE.INTT.00067", "TOMADA 2P+T", "PC", 2],                  # não previsto + erro digitação
                      ["EE.XXXX.9999", "ITEM EXTRA", "PC", 1],                    # não previsto
                      ["EE.XXXX.9999", "ITEM EXTRA", "PC", 1]])                   # duplicado
        res = conferir(self.pad.itens, prj.itens, prj.alertas)
        st = res.itens.set_index("codigo")
        assert st.loc["EE.CABO.0027", "status"] == ST_CONFORME
        assert st.loc["EE.CABO.0028", "status"] == ST_DIVERGENTE and st.loc["EE.CABO.0028", "div_qtd"]
        assert st.loc["EE.CVDJ.0165", "div_unid"]
        assert st.loc["EE.LAMP.1032", "div_desc"]
        assert st.loc["EE.FUSV.0005", "status"] == ST_AUSENTE
        assert st.loc["EE.INTT.0067", "status"] == ST_AUSENTE
        assert st.loc["EE.INTT.00067", "status"] == ST_NAO_PREVISTO
        assert st.loc["EE.INTT.00067", "codigo_sugerido"] == "EE.INTT.0067"
        assert st.loc["EE.XXXX.9999", "qtd_projeto"] == 2          # duplicados somados
        assert list(res.duplicados["codigo"]) == ["EE.XXXX.9999"]
        assert "POSSIVEL_ERRO_DIGITACAO" in set(res.inconsistencias["tipo"])
        r = res.resumo
        assert (r["conformes"], r["divergentes"], r["ausentes"], r["nao_previstos"]) == (1, 3, 2, 2)
        assert r["indice_conformidade"] == round(1 / 6 * 100, 1)

    def test_tolerancia(self):
        prj = _itens([["EE.CABO.0028", "CABO FLEX 1.5 MM2 VERMELHO", "MT", 42]])
        p = ParametrosConferencia(tolerancia_qtd_pct=10)
        st = conferir(self.pad.itens, prj.itens, [], p).itens.set_index("codigo")
        assert st.loc["EE.CABO.0028", "status"] == ST_CONFORME

    def test_qtd_nao_verificavel(self):
        prj = _itens([["EE.CABO.0028", "CABO FLEX 1.5 MM2 VERMELHO", "MT", "#VALUE!"]])
        res = conferir(self.pad.itens, prj.itens, prj.alertas)
        assert res.resumo["qtd_nao_verificavel"] == 1


# ------------------------------------------------------------------ aderência (aba Consolidado)
class TestAderencia:
    @pytest.mark.parametrize("n,esperado", [(0, AD_NAO_ENCONTRADO), (1, AD_ALTA), (2, AD_ALTA), (3, AD_MODERADA),
                                            (4, AD_BAIXA), (5, AD_CONFORME)])
    def test_faixas_da_planilha(self, n, esperado):
        assert classificar(n, 5) == esperado

    @pytest.mark.skipif(not REF.exists(), reason="planilha de referência ausente")
    def test_reproduz_consolidado(self):
        """Reproduz a aba Consolidado; só difere nos códigos com espaço (erro corrigido pelo sistema)."""
        wb = openpyxl.load_workbook(REF, data_only=True)
        ws = wb["Consolidado"]
        dados = REF.read_bytes()
        for cc, sc, abas in [("B", "I", "12345"), ("L", "S", ["6", "7", "8", "9", "10"]),
                             ("V", "AC", ["11", "12", "13", "14", "15"])]:
            ref, esperado, com_espaco = [], {}, set()
            for r in range(4, ws.max_row + 1):
                v = ws[f"{cc}{r}"].value
                if v:
                    ref.append(v)
                    esperado.setdefault(v.strip(), ws[f"{sc}{r}"].value)
                    if v != v.strip():
                        com_espaco.add(v.strip())
            proj = {a: set(consolidar(ler_lista(dados, a).itens)["codigo"]) for a in abas}
            m = matriz_aderencia(ref, proj)
            difs = {row.codigo for row in m.itertuples() if esperado[row.codigo] != row.status}
            assert difs <= com_espaco, difs

    def test_candidatos(self):
        c = candidatos_inclusao(["A.AA.0001"], {"p1": {"A.AA.0001", "B.BB.0001"}, "p2": {"B.BB.0001"}}, minimo_pct=60)
        assert list(c["codigo"]) == ["B.BB.0001"]


# ------------------------------------------------------------------ banco e exportação
class TestBancoExportacao:
    def test_ciclo_completo(self, tmp_path):
        db = BancoDados(tmp_path / "t.db")
        pad = _itens([["EE.CABO.0027", "CABO", "MT", 40], ["EE.CABO.0028", "CABO V", "MT", 40]])
        pid = db.salvar_padrao("LME", "R0", pad.itens, titulo="t")
        assert db.padrao_vigente("LME")["id"] == pid
        with pytest.raises(ValueError):
            db.salvar_padrao("LME", "R0", pad.itens)          # revisão imutável
        pid2 = db.salvar_padrao("LME", "R1", pad.itens)
        assert db.padrao_vigente("LME")["id"] == pid2
        assert len(db.listar_padroes("LME")) == 2              # histórico preservado
        prj = _itens([["EE.CABO.0027", "CABO", "M", 40]])
        proj = db.obter_ou_criar_projeto("sp-100-26", "Teste")
        lid = db.salvar_lista(proj, "LME", prj.itens, revisao="R0")
        res = conferir(db.itens_padrao(pid), db.itens_lista(lid), prj.alertas)
        cid = db.salvar_conferencia(proj, lid, pid, "LME", res, usuario="qa")
        with pytest.raises(ValueError):
            db.excluir_padrao(pid)                              # padrão em uso
        c = db.conferencia(cid)
        assert c["revisao_padrao"] == "R0" and c["projeto"] == "SP-100-26"
        assert c["resumo"]["conformes"] == 1 and c["resumo"]["ausentes"] == 1
        h = db.listar_conferencias(projeto="SP-100")
        assert len(h) == 1
        x = gerar_excel_conferencia({**c, "empresa": "Eng"}, c["itens"], c["duplicados"], c["inconsistencias"], c["resumo"])
        assert openpyxl.load_workbook(io.BytesIO(x)).sheetnames[0] == "Resumo"
        p = gerar_pdf_conferencia({**c}, c["itens"], c["duplicados"], c["inconsistencias"], c["resumo"], True)
        assert p[:4] == b"%PDF"
        db.excluir_conferencia(cid)
        db.excluir_padrao(pid)                                   # agora pode
        assert len(db.listar_padroes("LME")) == 1


# ------------------------------------------------------------------ especialidades (Clínico, Oftalmológico…)
class TestSegmentos:
    def test_padroes_independentes_por_especialidade(self, tmp_path):
        db = BancoDados(tmp_path / "s.db")
        pad = _itens([["EE.CABO.0027", "CABO", "MT", 40]])
        a = db.salvar_padrao("LME", "R0", pad.itens, segmento="Clínico")
        b = db.salvar_padrao("LME", "R0", pad.itens, segmento="Farmácia")   # mesma revisão, outra especialidade
        c = db.salvar_padrao("LMM", "R0", pad.itens, segmento="Farmácia")
        assert db.padrao_vigente("LME", "Clínico")["id"] == a
        assert db.padrao_vigente("LME", "Farmácia")["id"] == b
        assert db.padrao_vigente("LMM", "Farmácia")["id"] == c
        assert db.padrao_vigente("LME", "Odontológico") is None
        d = db.salvar_padrao("LME", "R1", pad.itens, segmento="Farmácia")   # nova vigente só na Farmácia
        assert db.padrao_vigente("LME", "Farmácia")["id"] == d
        assert db.padrao_vigente("LME", "Clínico")["id"] == a
        db.definir_vigente(b)
        assert db.padrao_vigente("LME", "Farmácia")["id"] == b and db.padrao_vigente("LME", "Clínico")["id"] == a
        with pytest.raises(ValueError):
            db.salvar_padrao("LME", "R0", pad.itens, segmento="Farmácia")
        assert len(db.listar_padroes("LME", "Farmácia")) == 2 and len(db.listar_padroes(segmento="Clínico")) == 1
        proj = db.obter_ou_criar_projeto("SP-1-26")
        lid = db.salvar_lista(proj, "LME", pad.itens, segmento="Farmácia")
        cid = db.salvar_conferencia(proj, lid, d, "LME", conferir(db.itens_padrao(d), pad.itens, []))
        assert db.conferencia(cid)["segmento"] == "Farmácia"
        assert len(db.listar_conferencias(segmento="Farmácia")) == 1 and db.listar_conferencias(segmento="Clínico").empty

    def test_migracao_banco_antigo(self, tmp_path):
        import sqlite3
        cam = tmp_path / "antigo.db"
        con = sqlite3.connect(cam)
        con.executescript("""
            CREATE TABLE especialidades (sigla TEXT PRIMARY KEY, nome TEXT NOT NULL);
            INSERT INTO especialidades VALUES ('LME','x');
            CREATE TABLE padroes (id INTEGER PRIMARY KEY AUTOINCREMENT, especialidade TEXT NOT NULL REFERENCES especialidades(sigla),
                revisao TEXT NOT NULL, titulo TEXT, descricao TEXT, arquivo TEXT, aba TEXT, hash_arquivo TEXT, metadados TEXT,
                alertas TEXT, criado_em TEXT NOT NULL, criado_por TEXT, vigente INTEGER NOT NULL DEFAULT 0, total_itens INTEGER,
                total_codigos INTEGER, total_kits INTEGER, UNIQUE (especialidade, revisao));
            INSERT INTO padroes (especialidade, revisao, criado_em, vigente) VALUES ('LME','R0','2026-01-01',1);
            CREATE TABLE projetos (id INTEGER PRIMARY KEY AUTOINCREMENT, numero TEXT NOT NULL UNIQUE, nome TEXT, cliente TEXT,
                veiculo TEXT, criado_em TEXT NOT NULL);
            INSERT INTO projetos (numero, criado_em) VALUES ('SP-1','2026-01-01');
            CREATE TABLE listas_projeto (id INTEGER PRIMARY KEY AUTOINCREMENT, projeto_id INTEGER NOT NULL REFERENCES projetos(id),
                especialidade TEXT NOT NULL, revisao TEXT, arquivo TEXT, aba TEXT, hash_arquivo TEXT, metadados TEXT,
                mapeamento TEXT, importado_em TEXT NOT NULL);
            INSERT INTO listas_projeto (projeto_id, especialidade, importado_em) VALUES (1,'LME','2026-01-01');
            CREATE TABLE conferencias (id INTEGER PRIMARY KEY AUTOINCREMENT, projeto_id INTEGER NOT NULL REFERENCES projetos(id),
                lista_id INTEGER NOT NULL REFERENCES listas_projeto(id), padrao_id INTEGER NOT NULL REFERENCES padroes(id),
                especialidade TEXT NOT NULL, data TEXT NOT NULL, usuario TEXT, parametros TEXT, resumo TEXT, duplicados TEXT,
                indice_conformidade REAL, observacoes TEXT);
            INSERT INTO conferencias (projeto_id, lista_id, padrao_id, especialidade, data, resumo, duplicados)
                VALUES (1,1,1,'LME','2026-01-02','{}','[]');
        """)
        con.commit()
        con.close()
        db = BancoDados(cam)
        assert db.padrao_vigente("LME", "Clínico")["revisao"] == "R0"
        assert db.conferencia(1)["segmento"] == "Clínico"
        assert (tmp_path / "antigo_antes_v2.db").exists()            # cópia de segurança automática
        db.salvar_padrao("LME", "R0", db.itens_padrao(1), segmento="Odontológico")
        BancoDados(cam)                                                # reabrir não migra de novo
        assert len(db.listar_padroes("LME")) == 2

    def test_sugestao_pelo_nome(self):
        from core.config import sugerir_segmento
        assert sugerir_segmento("LME - UNIDADE MOVEL ODONTOLOGICA.xlsx") == "Odontológico"
        assert sugerir_segmento("", "UMSC CASTRAMOVEL") == "Castra Móvel"
        assert sugerir_segmento("Farmácia Popular") == "Farmácia"
        assert sugerir_segmento("UNIDADE MOVEL DE SAUDE CLINICA") == "Clínico"
        assert sugerir_segmento("Oftalmologia SP-400") == "Oftalmológico"
        assert sugerir_segmento("SPRINTER 417") is None
        assert sugerir_segmento("Lista Clinico.xlsx", "BELABRU OFTALMO") == "Clínico"   # nome do arquivo prevalece


class TestOrigemDosValores:
    def test_resumo_divergencia_e_presenca(self):
        from core.visoes import preparar
        pad = _itens([["EE.CABO.9001", "CABO", "MT", 40], ["EE.CABO.9002", "TOMADA", "PC", 1], ["EE.CABO.9003", "PLUGUE", "PC", 2]])
        prj = _itens([["EE.CABO.9001", "CABO", "MT", 35], ["EE.CABO.9002", "TOMADA", "M", 1], ["EE.CABO.9009", "X", "PC", 1]])
        res = conferir(pad.itens, prj.itens, [])
        d = preparar(res.itens, "divergencias", titulos=False).set_index("codigo")["resumo_divergencia"]
        assert d["EE.CABO.9001"] == "Quantidade: padrão 40 MT → projeto 35 MT (5 a menos no projeto)"
        assert d["EE.CABO.9002"].startswith("Unidade: padrão PC → projeto M")
        t = preparar(res.itens, "todos", titulos=False).set_index("codigo")["presenca"]
        assert t["EE.CABO.9001"] == "Nas duas listas"
        assert t["EE.CABO.9003"] == "Só na lista padrão"
        assert t["EE.CABO.9009"] == "Só na lista do projeto"


# ------------------------------------------------------------------ insumos
class TestInsumos:
    def _planilha(self):
        return planilha([["CONTROLE DE INSUMOS"], [],
                         ["CÓDIGO", "DESCRIÇÃO", "ROT. 12 MESES", "CLASSIFICAÇÃO DE GIRO", "STATUS", "JUSTIFICATIVA"],
                         ["HD.ABRAC.0003 ", "ABRAC. METALICA 2\"", 15, "MÉDIO", "DE ACORDO", None],
                         ["EE.TERM.0005", "TERMINAL 25MM", 400, "ALTO", "DE ACORDO", None],
                         ["EE.TERM.0005", "TERMINAL 25MM (repetido)", 1, "ALTO", "DE ACORDO", None],
                         ["PL.NYLON.0003", "ABRACADEIRA NYLON", 7100, "ALTO", "NÃO DE ACORDO", "trocar"],
                         [None, "linha sem código", None, None, None, None]])

    def test_leitura_planilha(self):
        from core.insumos import ler_insumos
        df, alertas, mapa = ler_insumos(self._planilha())
        assert mapa["codigo"] == 0 and mapa["giro"] == 3 and mapa["observacao"] == 5
        assert list(df["codigo"]) == ["HD.ABRAC.0003", "EE.TERM.0005", "PL.NYLON.0003"]
        tipos = {a["tipo"] for a in alertas}
        assert {"CODIGO_ESPACOS", "DUPLICADO", "SEM_CODIGO"} <= tipos

    def test_importacao_e_conferencia(self, tmp_path):
        from core.config import ST_INSUMO
        from core.insumos import ler_insumos
        from core.visoes import preparar
        db = BancoDados(tmp_path / "i.db")
        df, _, _ = ler_insumos(self._planilha())
        assert db.importar_insumos(df)["novos"] == 3
        assert db.importar_insumos(df)["inalterados"] == 3
        assert set(db.mapa_insumos()) == {"HD.ABRAC.0003", "EE.TERM.0005"}     # NÃO DE ACORDO → inativo
        db.salvar_insumo(" qm.cola.0001 ", "COLA", "BAIXO")                      # cadastro individual
        assert "QM.COLA.0001" in db.mapa_insumos()
        r = db.importar_insumos(df.head(1), modo="substituir")
        assert r["removidos"] == 3 and set(db.listar_insumos()["codigo"]) == {"HD.ABRAC.0003"}
        db.salvar_insumo("EE.TERM.0005", "TERMINAL 25MM", "ALTO")
        pad = _itens([["EE.CABO.0027", "CABO", "MT", 40]])
        prj = _itens([["EE.CABO.0027", "CABO", "MT", 40], ["HD.ABRAC.0003", "ABRAC. METALICA 2\"", "PC", 4],
                      ["EE.TERM.0005", "PARAFUSO QUALQUER", "PC", 2], ["EE.CONC.0999", "OUTRO", "PC", 1]])
        res = conferir(pad.itens, prj.itens, [], None, db.mapa_insumos())
        st = res.itens.set_index("codigo")["status"]
        assert st["HD.ABRAC.0003"] == ST_INSUMO and st["EE.TERM.0005"] == ST_INSUMO
        assert st["EE.CONC.0999"] == ST_NAO_PREVISTO
        assert res.resumo["insumos"] == 2 and res.resumo["nao_previstos"] == 1 and res.resumo["indice_conformidade"] == 100
        obs = res.itens.set_index("codigo").loc["EE.TERM.0005", "observacoes"]
        assert "Descrição difere da base de insumos" in obs
        v = preparar(res.itens, "insumos", titulos=False)
        assert list(v["codigo"]) == ["EE.TERM.0005", "HD.ABRAC.0003"]
        proj = db.obter_ou_criar_projeto("SP-9-26")
        lid = db.salvar_lista(proj, "LME", prj.itens)
        cid = db.salvar_conferencia(proj, lid, db.salvar_padrao("LME", "R0", pad.itens), "LME", res)
        c = db.conferencia(cid)
        assert (c["itens"]["status"] == ST_INSUMO).sum() == 2 and c["itens"]["descricao_insumo"].notna().sum() == 2
        x = gerar_excel_conferencia(c, c["itens"], c["duplicados"], c["inconsistencias"], c["resumo"])
        assert "Insumos" in openpyxl.load_workbook(io.BytesIO(x)).sheetnames
        assert gerar_pdf_conferencia(c, c["itens"], c["duplicados"], c["inconsistencias"], c["resumo"])[:4] == b"%PDF"

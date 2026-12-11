"""Persistência em SQLite.

Princípios:
* versões de padrão são imutáveis — uma atualização cria nova versão;
* uma versão usada em conferência não pode ser excluída;
* cada conferência referencia a versão exata do padrão e guarda o resultado completo.
"""
from __future__ import annotations

import io
import json
import shutil
import sqlite3
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator

import pandas as pd

from .config import DB_PATH, ESPECIALIDADES, PARAMETROS_PADRAO, SEGMENTO_LEGADO, UNIDADES_PADRAO

VERSAO_ESQUEMA = 3

ESQUEMA = """
CREATE TABLE IF NOT EXISTS especialidades (
    sigla TEXT PRIMARY KEY,
    nome  TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS padroes (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    segmento        TEXT NOT NULL,
    especialidade   TEXT NOT NULL REFERENCES especialidades(sigla),
    revisao         TEXT NOT NULL,
    titulo          TEXT,
    descricao       TEXT,
    arquivo         TEXT,
    aba             TEXT,
    hash_arquivo    TEXT,
    metadados       TEXT,
    alertas         TEXT,
    criado_em       TEXT NOT NULL,
    criado_por      TEXT,
    vigente         INTEGER NOT NULL DEFAULT 0,
    total_itens     INTEGER,
    total_codigos   INTEGER,
    total_kits      INTEGER,
    UNIQUE (segmento, especialidade, revisao)
);

CREATE TABLE IF NOT EXISTS padrao_itens (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    padrao_id        INTEGER NOT NULL REFERENCES padroes(id) ON DELETE CASCADE,
    linha            INTEGER,
    tipo             TEXT,
    kit_codigo       TEXT,
    kit_descricao    TEXT,
    kit_qtd          REAL,
    codigo_original  TEXT,
    codigo           TEXT,
    descricao        TEXT,
    unidade_original TEXT,
    unidade          TEXT,
    qtd_original     TEXT,
    qtd              REAL,
    qtd_problema     TEXT,
    qtd_total        REAL,
    status_origem    TEXT,
    observacao       TEXT,
    fase             TEXT,
    cor              TEXT,
    fornecimento_cliente INTEGER
);
CREATE INDEX IF NOT EXISTS ix_padrao_itens ON padrao_itens(padrao_id, codigo);

CREATE TABLE IF NOT EXISTS projetos (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    numero     TEXT NOT NULL UNIQUE,
    nome       TEXT,
    cliente    TEXT,
    veiculo    TEXT,
    criado_em  TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS listas_projeto (
    id             INTEGER PRIMARY KEY AUTOINCREMENT,
    projeto_id     INTEGER NOT NULL REFERENCES projetos(id),
    segmento       TEXT,
    especialidade  TEXT NOT NULL REFERENCES especialidades(sigla),
    revisao        TEXT,
    arquivo        TEXT,
    aba            TEXT,
    hash_arquivo   TEXT,
    metadados      TEXT,
    mapeamento     TEXT,
    importado_em   TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS lista_itens (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    lista_id         INTEGER NOT NULL REFERENCES listas_projeto(id) ON DELETE CASCADE,
    linha            INTEGER,
    tipo             TEXT,
    kit_codigo       TEXT,
    kit_descricao    TEXT,
    kit_qtd          REAL,
    codigo_original  TEXT,
    codigo           TEXT,
    descricao        TEXT,
    unidade_original TEXT,
    unidade          TEXT,
    qtd_original     TEXT,
    qtd              REAL,
    qtd_problema     TEXT,
    qtd_total        REAL,
    status_origem    TEXT,
    observacao       TEXT,
    fase             TEXT,
    cor              TEXT,
    fornecimento_cliente INTEGER
);
CREATE INDEX IF NOT EXISTS ix_lista_itens ON lista_itens(lista_id, codigo);

CREATE TABLE IF NOT EXISTS conferencias (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    projeto_id          INTEGER NOT NULL REFERENCES projetos(id),
    lista_id            INTEGER NOT NULL REFERENCES listas_projeto(id),
    padrao_id           INTEGER NOT NULL REFERENCES padroes(id),
    segmento            TEXT,
    especialidade       TEXT NOT NULL,
    data                TEXT NOT NULL,
    usuario             TEXT,
    parametros          TEXT,
    resumo              TEXT,
    duplicados          TEXT,
    indice_conformidade REAL,
    observacoes         TEXT
);
CREATE INDEX IF NOT EXISTS ix_conf_proj ON conferencias(projeto_id);

CREATE TABLE IF NOT EXISTS conferencia_itens (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    conferencia_id      INTEGER NOT NULL REFERENCES conferencias(id) ON DELETE CASCADE,
    codigo              TEXT,
    status              TEXT,
    div_qtd             INTEGER,
    div_unid            INTEGER,
    div_desc            INTEGER,
    verificacao_qtd     TEXT,
    descricao_padrao    TEXT,
    descricao_projeto   TEXT,
    similaridade_desc   REAL,
    desc_variacao_menor INTEGER,
    unidade_padrao      TEXT,
    unidade_projeto     TEXT,
    qtd_padrao          REAL,
    qtd_projeto         REAL,
    dif_qtd             REAL,
    dif_pct             REAL,
    kits_padrao         TEXT,
    ocorrencias_padrao  INTEGER,
    linhas_projeto      TEXT,
    ocorrencias_projeto INTEGER,
    fornecimento_cliente INTEGER,
    status_origem       TEXT,
    codigo_sugerido     TEXT,
    observacoes         TEXT,
    descricao_insumo    TEXT,
    giro_insumo         TEXT
);
CREATE INDEX IF NOT EXISTS ix_conf_itens ON conferencia_itens(conferencia_id, status);

CREATE TABLE IF NOT EXISTS conferencia_inconsistencias (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    conferencia_id  INTEGER NOT NULL REFERENCES conferencias(id) ON DELETE CASCADE,
    origem          TEXT,
    linha           INTEGER,
    codigo          TEXT,
    tipo            TEXT,
    severidade      TEXT,
    mensagem        TEXT
);

CREATE TABLE IF NOT EXISTS insumos (
    codigo          TEXT PRIMARY KEY,          -- normalizado
    codigo_original TEXT,
    descricao       TEXT,
    giro            TEXT,
    status          TEXT,
    observacao      TEXT,
    ativo           INTEGER NOT NULL DEFAULT 1,
    origem          TEXT,                      -- PLANILHA / MANUAL
    arquivo         TEXT,
    criado_em       TEXT NOT NULL,
    atualizado_em   TEXT NOT NULL,
    usuario         TEXT
);

CREATE TABLE IF NOT EXISTS insumos_importacoes (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    data        TEXT NOT NULL,
    arquivo     TEXT,
    aba         TEXT,
    modo        TEXT,
    novos       INTEGER,
    atualizados INTEGER,
    inalterados INTEGER,
    removidos   INTEGER,
    usuario     TEXT
);

CREATE TABLE IF NOT EXISTS unidades_equivalentes (
    alias    TEXT PRIMARY KEY,
    unidade  TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS parametros (
    chave  TEXT PRIMARY KEY,
    valor  TEXT
);
"""

BOOL_ITENS = ["fornecimento_cliente"]
BOOL_CONF = ["div_qtd", "div_unid", "div_desc", "desc_variacao_menor", "fornecimento_cliente"]


def agora() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class BancoDados:
    def __init__(self, caminho: str | Path = DB_PATH):
        self.caminho = Path(caminho)
        self.caminho.parent.mkdir(parents=True, exist_ok=True)
        self.inicializar()

    # ------------------------------------------------------------------ base
    @contextmanager
    def conexao(self) -> Iterator[sqlite3.Connection]:
        con = sqlite3.connect(self.caminho, timeout=30)
        con.row_factory = sqlite3.Row
        con.execute("PRAGMA foreign_keys = ON")
        try:
            yield con
            con.commit()
        except Exception:
            con.rollback()
            raise
        finally:
            con.close()

    def _migrar(self) -> None:
        """Atualiza bancos criados antes da separação por especialidade (Clínico, Oftalmológico…).

        Padrões e conferências existentes são atribuídos a SEGMENTO_LEGADO; nada é apagado."""
        con = sqlite3.connect(self.caminho, timeout=30, isolation_level=None)
        try:
            tabelas = {r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            if "padroes" not in tabelas:
                return
            if "segmento" not in self._colunas(con, "padroes"):
                bkp = self.caminho.with_name(self.caminho.stem + "_antes_v2.db")
                if not bkp.exists():
                    with sqlite3.connect(bkp) as destino:
                        con.backup(destino)
                cols = [c for c in self._colunas(con, "padroes")]
                ddl = ESQUEMA.split("CREATE TABLE IF NOT EXISTS padroes (", 1)[1].split(");", 1)[0]
                con.execute("PRAGMA foreign_keys = OFF")
                con.execute("BEGIN")
                con.execute(f"CREATE TABLE padroes_v2 ({ddl})")
                lista = ", ".join(cols)
                con.execute(f"INSERT INTO padroes_v2 (segmento, {lista}) SELECT ?, {lista} FROM padroes", (SEGMENTO_LEGADO,))
                con.execute("DROP TABLE padroes")
                con.execute("ALTER TABLE padroes_v2 RENAME TO padroes")
                con.execute("COMMIT")
                con.execute("PRAGMA foreign_keys = ON")
            for tabela in ("conferencias", "listas_projeto"):
                if tabela in tabelas and "segmento" not in self._colunas(con, tabela):
                    con.execute(f"ALTER TABLE {tabela} ADD COLUMN segmento TEXT")
            if "conferencia_itens" in tabelas:
                cols = self._colunas(con, "conferencia_itens")
                for col in ("descricao_insumo", "giro_insumo"):
                    if col not in cols:
                        con.execute(f"ALTER TABLE conferencia_itens ADD COLUMN {col} TEXT")
            if "conferencias" in tabelas:
                con.execute("""UPDATE conferencias SET segmento = (SELECT p.segmento FROM padroes p WHERE p.id = conferencias.padrao_id)
                               WHERE segmento IS NULL""")
            if "listas_projeto" in tabelas:
                con.execute("""UPDATE listas_projeto SET segmento = (SELECT c.segmento FROM conferencias c
                               WHERE c.lista_id = listas_projeto.id LIMIT 1) WHERE segmento IS NULL""")
        finally:
            con.close()

    def inicializar(self) -> None:
        self._migrar()
        with self.conexao() as con:
            con.executescript(ESQUEMA)
            con.executemany("INSERT OR IGNORE INTO especialidades VALUES (?, ?)", ESPECIALIDADES.items())
            con.executemany("INSERT OR IGNORE INTO parametros VALUES (?, ?)", PARAMETROS_PADRAO.items())
            if con.execute("SELECT COUNT(*) FROM unidades_equivalentes").fetchone()[0] == 0:
                con.executemany("INSERT INTO unidades_equivalentes VALUES (?, ?)", UNIDADES_PADRAO.items())
            con.execute(f"PRAGMA user_version = {VERSAO_ESQUEMA}")

    def _df(self, sql: str, params: tuple | list = ()) -> pd.DataFrame:
        with self.conexao() as con:
            return pd.read_sql_query(sql, con, params=params)

    @staticmethod
    def _colunas(con, tabela: str) -> list[str]:
        return [r[1] for r in con.execute(f"PRAGMA table_info({tabela})")]

    def _inserir_df(self, con, tabela: str, df: pd.DataFrame, fixos: dict[str, Any]) -> None:
        if df is None or df.empty:
            return
        cols = [c for c in self._colunas(con, tabela) if c != "id"]
        dados = df.copy()
        for k, v in fixos.items():
            dados[k] = v
        dados = dados[[c for c in cols if c in dados.columns]]
        dados = dados.astype(object).where(pd.notna(dados), None)
        for c in dados.columns:
            dados[c] = [int(v) if isinstance(v, bool) else v for v in dados[c]]
        marc = ", ".join("?" * len(dados.columns))
        con.executemany(f"INSERT INTO {tabela} ({', '.join(dados.columns)}) VALUES ({marc})",
                        dados.itertuples(index=False, name=None))

    @staticmethod
    def _bool(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
        for c in cols:
            if c in df.columns:
                df[c] = df[c].fillna(0).astype(int).astype(bool)
        return df

    def backup(self, destino: str | Path) -> Path:
        destino = Path(destino)
        with self.conexao() as con, sqlite3.connect(destino) as bkp:
            con.backup(bkp)
        return destino

    # ------------------------------------------------------------------ parâmetros / unidades
    def parametros(self) -> dict[str, str]:
        with self.conexao() as con:
            return {r["chave"]: r["valor"] for r in con.execute("SELECT chave, valor FROM parametros")}

    def salvar_parametros(self, valores: dict[str, Any]) -> None:
        with self.conexao() as con:
            con.executemany("INSERT OR REPLACE INTO parametros VALUES (?, ?)", [(k, str(v)) for k, v in valores.items()])

    def unidades(self) -> dict[str, str]:
        with self.conexao() as con:
            return {r["alias"]: r["unidade"] for r in con.execute("SELECT alias, unidade FROM unidades_equivalentes")}

    def salvar_unidades(self, mapa: dict[str, str]) -> None:
        with self.conexao() as con:
            con.execute("DELETE FROM unidades_equivalentes")
            con.executemany("INSERT INTO unidades_equivalentes VALUES (?, ?)",
                            [(k.strip().upper(), v.strip().upper()) for k, v in mapa.items() if k and v and k.strip()])

    # ------------------------------------------------------------------ padrões
    def salvar_padrao(self, especialidade: str, revisao: str, itens: pd.DataFrame, *, titulo: str = "",
                      descricao: str = "", arquivo: str = "", aba: str = "", hash_arquivo: str = "",
                      metadados: dict | None = None, alertas: list | None = None, usuario: str = "",
                      tornar_vigente: bool = True, segmento: str = SEGMENTO_LEGADO) -> int:
        revisao = revisao.strip()
        if not revisao:
            raise ValueError("Informe a revisão do padrão.")
        with self.conexao() as con:
            existe = con.execute("SELECT id FROM padroes WHERE segmento=? AND especialidade=? AND revisao=?",
                                 (segmento, especialidade, revisao)).fetchone()
            if existe:
                raise ValueError(f"Já existe o padrão {segmento} · {especialidade} revisão {revisao}. "
                                 "Revisões são imutáveis: cadastre com uma nova revisão.")
            validos = itens[itens["tipo"] == "ITEM"]
            cur = con.execute(
                """INSERT INTO padroes (segmento, especialidade, revisao, titulo, descricao, arquivo, aba, hash_arquivo,
                   metadados, alertas, criado_em, criado_por, vigente, total_itens, total_codigos, total_kits)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,0,?,?,?)""",
                (segmento, especialidade, revisao, titulo, descricao, arquivo, aba, hash_arquivo,
                 json.dumps(metadados or {}, ensure_ascii=False), json.dumps(alertas or [], ensure_ascii=False),
                 agora(), usuario, int(len(validos)), int(validos["codigo"].nunique()),
                 int((itens["tipo"] == "KIT").sum())))
            pid = cur.lastrowid
            self._inserir_df(con, "padrao_itens", itens, {"padrao_id": pid})
            if tornar_vigente:
                con.execute("UPDATE padroes SET vigente = (id = ?) WHERE segmento = ? AND especialidade = ?",
                            (pid, segmento, especialidade))
            return pid

    def listar_padroes(self, especialidade: str | None = None, segmento: str | None = None) -> pd.DataFrame:
        sql = """SELECT p.*, (SELECT COUNT(*) FROM conferencias c WHERE c.padrao_id = p.id) AS conferencias
                 FROM padroes p WHERE 1=1"""
        params: list = []
        if segmento:
            sql += " AND p.segmento = ?"
            params.append(segmento)
        if especialidade:
            sql += " AND p.especialidade = ?"
            params.append(especialidade)
        sql += " ORDER BY p.segmento, p.especialidade, p.criado_em DESC, p.id DESC"
        df = self._df(sql, params)
        df["vigente"] = df["vigente"].astype(bool)
        return df

    def padrao(self, padrao_id: int) -> dict | None:
        with self.conexao() as con:
            r = con.execute("SELECT * FROM padroes WHERE id = ?", (padrao_id,)).fetchone()
        if not r:
            return None
        d = dict(r)
        d["metadados"] = json.loads(d.get("metadados") or "{}")
        d["alertas"] = json.loads(d.get("alertas") or "[]")
        return d

    def padrao_vigente(self, especialidade: str, segmento: str = SEGMENTO_LEGADO) -> dict | None:
        with self.conexao() as con:
            r = con.execute("SELECT id FROM padroes WHERE segmento=? AND especialidade=? AND vigente=1",
                            (segmento, especialidade)).fetchone()
        return self.padrao(r["id"]) if r else None

    def itens_padrao(self, padrao_id: int) -> pd.DataFrame:
        df = self._df("SELECT * FROM padrao_itens WHERE padrao_id = ? ORDER BY id", (padrao_id,))
        return self._bool(df.drop(columns=["id", "padrao_id"]), BOOL_ITENS)

    def definir_vigente(self, padrao_id: int) -> None:
        p = self.padrao(padrao_id)
        if not p:
            raise ValueError("Padrão não encontrado.")
        with self.conexao() as con:
            con.execute("UPDATE padroes SET vigente = (id = ?) WHERE segmento = ? AND especialidade = ?",
                        (padrao_id, p["segmento"], p["especialidade"]))

    def padrao_em_uso(self, padrao_id: int) -> int:
        with self.conexao() as con:
            return con.execute("SELECT COUNT(*) FROM conferencias WHERE padrao_id=?", (padrao_id,)).fetchone()[0]

    def excluir_padrao(self, padrao_id: int) -> None:
        if self.padrao_em_uso(padrao_id):
            raise ValueError("Este padrão foi utilizado em conferências e não pode ser excluído (rastreabilidade).")
        with self.conexao() as con:
            con.execute("DELETE FROM padroes WHERE id = ?", (padrao_id,))

    # ------------------------------------------------------------------ projetos e listas
    def obter_ou_criar_projeto(self, numero: str, nome: str = "", cliente: str = "", veiculo: str = "") -> int:
        numero = numero.strip().upper()
        if not numero:
            raise ValueError("Informe o número do projeto (SP/OP).")
        with self.conexao() as con:
            r = con.execute("SELECT id FROM projetos WHERE numero = ?", (numero,)).fetchone()
            if r:
                if nome or cliente or veiculo:
                    con.execute("""UPDATE projetos SET nome=COALESCE(NULLIF(nome,''),?), cliente=COALESCE(NULLIF(cliente,''),?),
                                   veiculo=COALESCE(NULLIF(veiculo,''),?) WHERE id=?""", (nome, cliente, veiculo, r["id"]))
                return r["id"]
            return con.execute("INSERT INTO projetos (numero, nome, cliente, veiculo, criado_em) VALUES (?,?,?,?,?)",
                               (numero, nome, cliente, veiculo, agora())).lastrowid

    def listar_projetos(self) -> pd.DataFrame:
        return self._df("""SELECT p.*, COUNT(c.id) AS conferencias, MAX(c.data) AS ultima_conferencia
                           FROM projetos p LEFT JOIN conferencias c ON c.projeto_id = p.id
                           GROUP BY p.id ORDER BY p.numero""")

    def salvar_lista(self, projeto_id: int, especialidade: str, itens: pd.DataFrame, *, revisao: str = "",
                     arquivo: str = "", aba: str = "", hash_arquivo: str = "", metadados: dict | None = None,
                     mapeamento: dict | None = None, segmento: str | None = None) -> int:
        with self.conexao() as con:
            lid = con.execute(
                """INSERT INTO listas_projeto (projeto_id, segmento, especialidade, revisao, arquivo, aba, hash_arquivo,
                   metadados, mapeamento, importado_em) VALUES (?,?,?,?,?,?,?,?,?,?)""",
                (projeto_id, segmento, especialidade, revisao, arquivo, aba, hash_arquivo,
                 json.dumps(metadados or {}, ensure_ascii=False), json.dumps(mapeamento or {}), agora())).lastrowid
            self._inserir_df(con, "lista_itens", itens, {"lista_id": lid})
            return lid

    def itens_lista(self, lista_id: int) -> pd.DataFrame:
        df = self._df("SELECT * FROM lista_itens WHERE lista_id = ? ORDER BY id", (lista_id,))
        return self._bool(df.drop(columns=["id", "lista_id"]), BOOL_ITENS)

    # ------------------------------------------------------------------ conferências
    def salvar_conferencia(self, projeto_id: int, lista_id: int, padrao_id: int, especialidade: str, resultado,
                           *, parametros: dict | None = None, usuario: str = "", observacoes: str = "") -> int:
        with self.conexao() as con:
            seg = con.execute("SELECT segmento FROM padroes WHERE id=?", (padrao_id,)).fetchone()
            cid = con.execute(
                """INSERT INTO conferencias (projeto_id, lista_id, padrao_id, segmento, especialidade, data, usuario,
                   parametros, resumo, duplicados, indice_conformidade, observacoes) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                (projeto_id, lista_id, padrao_id, seg[0] if seg else None, especialidade, agora(), usuario,
                 json.dumps(parametros or {}), json.dumps(resultado.resumo, ensure_ascii=False),
                 resultado.duplicados.to_json(orient="records", force_ascii=False),
                 resultado.resumo.get("indice_conformidade"), observacoes)).lastrowid
            self._inserir_df(con, "conferencia_itens", resultado.itens, {"conferencia_id": cid})
            self._inserir_df(con, "conferencia_inconsistencias", resultado.inconsistencias, {"conferencia_id": cid})
            return cid

    def listar_conferencias(self, especialidade: str | None = None, projeto: str | None = None,
                            data_ini: str | None = None, data_fim: str | None = None,
                            padrao_id: int | None = None, segmento: str | None = None) -> pd.DataFrame:
        sql = """SELECT c.id, c.data, c.segmento, c.especialidade, pr.numero AS projeto, pr.nome AS projeto_nome,
                        pr.cliente, l.revisao AS revisao_lista, l.arquivo, l.aba,
                        p.revisao AS revisao_padrao, p.id AS padrao_id, c.usuario,
                        c.indice_conformidade, c.resumo, c.observacoes
                 FROM conferencias c
                 JOIN projetos pr ON pr.id = c.projeto_id
                 JOIN listas_projeto l ON l.id = c.lista_id
                 JOIN padroes p ON p.id = c.padrao_id WHERE 1=1"""
        params: list = []
        if segmento:
            sql += " AND c.segmento = ?"
            params.append(segmento)
        if especialidade:
            sql += " AND c.especialidade = ?"
            params.append(especialidade)
        if projeto:
            sql += " AND (pr.numero LIKE ? OR pr.nome LIKE ? OR pr.cliente LIKE ?)"
            params += [f"%{projeto}%"] * 3
        if data_ini:
            sql += " AND c.data >= ?"
            params.append(data_ini)
        if data_fim:
            sql += " AND c.data <= ?"
            params.append(data_fim + " 23:59:59")
        if padrao_id:
            sql += " AND c.padrao_id = ?"
            params.append(padrao_id)
        sql += " ORDER BY c.data DESC, c.id DESC"
        df = self._df(sql, params)
        if not df.empty:
            resumos = df["resumo"].apply(lambda s: json.loads(s or "{}"))
            for k in ("itens_padrao", "itens_projeto", "conformes", "divergentes", "ausentes", "nao_previstos",
                      "insumos", "duplicados", "inconsistencias"):
                df[k] = resumos.apply(lambda r: r.get(k, 0))
        return df.drop(columns=["resumo"])

    def conferencia(self, conferencia_id: int) -> dict | None:
        with self.conexao() as con:
            r = con.execute("""SELECT c.*, pr.numero AS projeto, pr.nome AS projeto_nome, pr.cliente, pr.veiculo,
                                      l.revisao AS revisao_lista, l.arquivo, l.aba, l.metadados AS metadados_lista,
                                      p.revisao AS revisao_padrao, p.titulo AS titulo_padrao, p.criado_em AS data_padrao
                               FROM conferencias c JOIN projetos pr ON pr.id = c.projeto_id
                               JOIN listas_projeto l ON l.id = c.lista_id JOIN padroes p ON p.id = c.padrao_id
                               WHERE c.id = ?""", (conferencia_id,)).fetchone()
        if not r:
            return None
        d = dict(r)
        d["resumo"] = json.loads(d["resumo"] or "{}")
        d["parametros"] = json.loads(d["parametros"] or "{}")
        d["metadados_lista"] = json.loads(d["metadados_lista"] or "{}")
        d["duplicados"] = pd.read_json(io.StringIO(d["duplicados"] or "[]"), orient="records")
        itens = self._df("SELECT * FROM conferencia_itens WHERE conferencia_id=? ORDER BY id", (conferencia_id,))
        d["itens"] = self._bool(itens.drop(columns=["id", "conferencia_id"]), BOOL_CONF)
        inc = self._df("SELECT * FROM conferencia_inconsistencias WHERE conferencia_id=? ORDER BY id", (conferencia_id,))
        d["inconsistencias"] = inc.drop(columns=["id", "conferencia_id"])
        return d

    def excluir_conferencia(self, conferencia_id: int) -> None:
        with self.conexao() as con:
            r = con.execute("SELECT lista_id FROM conferencias WHERE id=?", (conferencia_id,)).fetchone()
            if not r:
                return
            con.execute("DELETE FROM conferencias WHERE id=?", (conferencia_id,))
            if not con.execute("SELECT 1 FROM conferencias WHERE lista_id=?", (r["lista_id"],)).fetchone():
                con.execute("DELETE FROM listas_projeto WHERE id=?", (r["lista_id"],))

    # ------------------------------------------------------------------ insumos
    def listar_insumos(self, somente_ativos: bool = False) -> pd.DataFrame:
        sql = "SELECT * FROM insumos" + (" WHERE ativo = 1" if somente_ativos else "") + " ORDER BY codigo"
        df = self._df(sql)
        df["ativo"] = df["ativo"].astype(bool)
        return df

    def mapa_insumos(self) -> dict[str, dict]:
        """Base usada na conferência: {código normalizado: {descricao, giro, observacao}} (somente ativos)."""
        with self.conexao() as con:
            return {r["codigo"]: {"descricao": r["descricao"], "giro": r["giro"], "observacao": r["observacao"]}
                    for r in con.execute("SELECT codigo, descricao, giro, observacao FROM insumos WHERE ativo = 1")}

    def salvar_insumo(self, codigo: str, descricao: str = "", giro: str = "", observacao: str = "",
                      ativo: bool = True, usuario: str = "", status: str = "") -> str:
        """Cadastra ou atualiza um insumo individualmente. Retorna o código normalizado."""
        from .normalizacao import normalizar_codigo
        cod = normalizar_codigo(codigo)
        if not cod:
            raise ValueError("Informe o código do insumo.")
        with self.conexao() as con:
            existe = con.execute("SELECT 1 FROM insumos WHERE codigo=?", (cod,)).fetchone()
            if existe:
                con.execute("""UPDATE insumos SET descricao=?, giro=?, observacao=?, ativo=?, status=COALESCE(NULLIF(?,''), status),
                               atualizado_em=?, usuario=? WHERE codigo=?""",
                            (descricao.strip(), giro.strip(), observacao.strip(), int(ativo), status, agora(), usuario, cod))
            else:
                con.execute("""INSERT INTO insumos (codigo, codigo_original, descricao, giro, status, observacao, ativo, origem,
                               arquivo, criado_em, atualizado_em, usuario) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                            (cod, str(codigo).strip(), descricao.strip(), giro.strip(), status, observacao.strip(), int(ativo),
                             "MANUAL", "", agora(), agora(), usuario))
        return cod

    def excluir_insumos(self, codigos: list[str]) -> int:
        with self.conexao() as con:
            return con.executemany("DELETE FROM insumos WHERE codigo=?", [(c,) for c in codigos]).rowcount

    def importar_insumos(self, itens: pd.DataFrame, *, modo: str = "atualizar", arquivo: str = "", aba: str = "",
                         usuario: str = "") -> dict[str, int]:
        """Importa a planilha-base. modo='atualizar' inclui novos e atualiza existentes (mantém os demais);
        modo='substituir' faz a base ficar exatamente igual à planilha (remove os que não estão nela).
        Conferências já registradas não são alteradas (guardam a classificação da época)."""
        from .insumos import status_ativo
        if modo not in ("atualizar", "substituir"):
            raise ValueError("Modo de importação inválido.")
        cont = {"novos": 0, "atualizados": 0, "inalterados": 0, "removidos": 0}
        with self.conexao() as con:
            atuais = {r["codigo"]: dict(r) for r in con.execute("SELECT * FROM insumos")}
            agora_ = agora()
            for r in itens.itertuples(index=False):
                ativo = int(status_ativo(r.status))
                novo = (r.descricao or "", r.giro or "", r.status or "", r.observacao or "", ativo)
                if r.codigo in atuais:
                    a = atuais[r.codigo]
                    if (a["descricao"] or "", a["giro"] or "", a["status"] or "", a["observacao"] or "", a["ativo"]) == novo:
                        cont["inalterados"] += 1
                        continue
                    con.execute("""UPDATE insumos SET descricao=?, giro=?, status=?, observacao=?, ativo=?, origem='PLANILHA',
                                   arquivo=?, atualizado_em=?, usuario=? WHERE codigo=?""",
                                (*novo, arquivo, agora_, usuario, r.codigo))
                    cont["atualizados"] += 1
                else:
                    con.execute("""INSERT INTO insumos (codigo, codigo_original, descricao, giro, status, observacao, ativo,
                                   origem, arquivo, criado_em, atualizado_em, usuario) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                                (r.codigo, r.codigo_original, *novo, "PLANILHA", arquivo, agora_, agora_, usuario))
                    cont["novos"] += 1
            if modo == "substituir":
                manter = set(itens["codigo"])
                fora = [c for c in atuais if c not in manter]
                con.executemany("DELETE FROM insumos WHERE codigo=?", [(c,) for c in fora])
                cont["removidos"] = len(fora)
            con.execute("""INSERT INTO insumos_importacoes (data, arquivo, aba, modo, novos, atualizados, inalterados,
                           removidos, usuario) VALUES (?,?,?,?,?,?,?,?,?)""",
                        (agora_, arquivo, aba, modo, cont["novos"], cont["atualizados"], cont["inalterados"],
                         cont["removidos"], usuario))
        return cont

    def importacoes_insumos(self) -> pd.DataFrame:
        return self._df("SELECT * FROM insumos_importacoes ORDER BY id DESC")

    # ------------------------------------------------------------------ indicadores
    def ranking_codigos(self, status: str, especialidade: str | None = None, limite: int = 10,
                        segmento: str | None = None) -> pd.DataFrame:
        """Códigos que mais aparecem com um status nas conferências (ex.: mais ausentes)."""
        sql = """SELECT i.codigo, MAX(COALESCE(i.descricao_padrao, i.descricao_projeto)) AS descricao,
                        COUNT(DISTINCT i.conferencia_id) AS conferencias
                 FROM conferencia_itens i JOIN conferencias c ON c.id = i.conferencia_id
                 WHERE i.status = ?"""
        params: list = [status]
        if especialidade:
            sql += " AND c.especialidade = ?"
            params.append(especialidade)
        if segmento:
            sql += " AND c.segmento = ?"
            params.append(segmento)
        sql += " GROUP BY i.codigo ORDER BY conferencias DESC, i.codigo LIMIT ?"
        params.append(limite)
        return self._df(sql, params)

    def indicadores(self) -> dict:
        df = self.listar_conferencias()
        with self.conexao() as con:
            n_proj = con.execute("SELECT COUNT(*) FROM projetos").fetchone()[0]
            n_pad = con.execute("SELECT COUNT(*) FROM padroes").fetchone()[0]
        return {"conferencias": df, "total_projetos": n_proj, "total_padroes": n_pad}


def copiar_banco(origem: Path, destino: Path) -> None:
    shutil.copy2(origem, destino)

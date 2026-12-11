# Conferência de Listas de Materiais — Análise e Arquitetura

Documento base do sistema. Resume a análise da planilha
**"Conferência Listas x Padrão - Clínico.xlsx"**, as regras de negócio extraídas,
as limitações encontradas e a arquitetura adotada.

---

## 1. Estrutura da planilha analisada

| Aba | Visível | Conteúdo |
|---|---|---|
| `LME Padrão` | oculta | Lista Elétrica modelo (form. FM-EPD-006), 21 kits, 123 códigos únicos |
| `LMM Padrão` | oculta | Lista Mecânica modelo, 22 kits/grupos, 90 códigos únicos |
| `LMH Padrão` | oculta | Lista Hidráulica modelo, 12 kits, 45 códigos únicos |
| `Consolidado` | sim | Matriz de aderência: códigos do padrão × 5 projetos por especialidade |
| `1` a `5` | sim | LMM de 5 projetos (SP-316-25, SP-462-26, SP-428-26, 476-26, SP-429-26) |
| `6` a `10` | sim | LME dos mesmos 5 projetos |
| `11` a `15` | sim | LMH dos mesmos 5 projetos |

### 1.1 Listas padrão (abas ocultas)

* **Hierárquicas**: um código de kit (`100.xxxx.nnnn` / `200.xxxx.nnnn`, unidade `KIT`/`CJ`)
  seguido dos componentes. Há também cabeçalhos de grupo (`200.RVIS.2814 REVESTIMENTO`,
  `200.MOBL.3773 MOBILIÁRIOS`) sem quantidade.
* O **mesmo código aparece em vários kits** (ex.: `EE.CABO.0027` em 4 kits; `HD.ABRAC.0001` em 7).
  A quantidade total do padrão é a soma das ocorrências × quantidade do kit.
* **Layouts diferentes**: LME começa na coluna B com cabeçalho na linha 9 (CÓDIGO | DESCRIÇÃO | UNID | QTDE);
  LMM/LMH começam na coluna A, sem linha de cabeçalho, com ordens distintas
  (LMM: QTD → UNID; LMH: UNID → QTD).
* Metadados no topo: cliente, nº do projeto, elaborador, revisão (`R0`, `1`, `REV.00`).
* Legenda de cores: Incluso (verde), Alterado (amarelo), Excluído (vermelho), Pendente.

### 1.2 Listas de projeto (abas 1 a 15)

* **Planas** (sem kits): uma linha por código, com quantidade total.
* Cabeçalho em posições variadas (linha 3, 5, 6, 7 ou ausente) e com nomes variados:
  `QTDE`, `Qtde `, `TOTAL`, `total`, `QDE`; `UNID`, `UND`, `Un`; `CÓD`, `CÓDIGO`.
* Colunas extras: `STATUS` (EST = estoque, RC = requisição de compra, CLIENTE),
  `Posição/Fase` (ELETRICA/HIDRAULICA/CLIENTE), `OBSERVAÇÕES`.
* Itens com sufixo **`.C`** (ex.: `AC.HOME.0034.C`) são de **fornecimento do cliente**.

### 1.3 Regra da aba Consolidado

Para cada código da lista de referência e para cada um dos 5 projetos:

```
=IFERROR(IF(XLOOKUP(código; 'n'!A:A; 'n'!A:A)<>""; "X"; "-"); "-")
Contagem = CONT.SE(5 colunas; "X")
Status   = 0 → Não Encontrado | 1–2 → Divergência Alta | 3 → Divergência Moderada
           4 → Divergência Baixa | 5 → Conforme
```

Ou seja: **verifica apenas a presença do código** (coluna A, correspondência exata)
e mede a **aderência do padrão entre projetos** — quantos projetos usaram cada item padrão.

---

## 2. Limitações e inconsistências encontradas

| # | Problema | Evidência | Impacto |
|---|---|---|---|
| 1 | Comparação só por presença | Fórmula usa só XLOOKUP | Não detecta divergência de quantidade, unidade ou descrição |
| 2 | Espaços nos códigos quebram o XLOOKUP | `HD.ADPT.1028 `, `EE.CABO.0050 `, `FR.DOBR.1028 ` (12 casos no Consolidado e nas listas) | Item existente é marcado como "Não Encontrado" |
| 3 | Quantidades com erro `#VALUE!` | Abas 2, 3, 5, 8, 10, 13 e 15: `SUMIF([n]Kits!...)` aponta para pastas externas | 7 das 15 listas sem quantidade utilizável |
| 4 | Lista de referência do Consolidado ≠ abas Padrão | 36 códigos LMM, 27 LME e 7 LMH do Consolidado não existem nas abas Padrão; 32/41/4 do padrão ficam fora | Não há fonte única de verdade do padrão |
| 5 | Código duplicado no Consolidado | `EE.CABO.0050` duas vezes (uma com espaço) | Dupla contagem |
| 6 | Duplicados nas listas de projeto | Aba 1 com 24 códigos repetidos; abas 8 e 10 com 1 | Totais incorretos |
| 7 | Itens não previstos não aparecem | O Consolidado parte só do padrão | Excesso/itens indevidos no projeto passam despercebidos |
| 8 | Sem controle de revisão do padrão | Padrões sobrescritos nas abas ocultas | Conferências antigas perdem rastreabilidade |
| 9 | Quantidade e unidade invertidas | `LMH Padrão` linha 10: `1` em UNID e `PÇ` em QTDE | Erro silencioso |
| 10 | Quantidade texto com vírgula | `LMM Padrão` C41 = `'0,1'` | Valor não numérico |
| 11 | Quantidade simbólica | Aba 7: itens com `0,0001` | Mascara item não quantificado |
| 12 | Unidades não padronizadas | `PC`, `PÇ`, `PÇS`, `UN`, `UN ` / `M`, `MT`, `mt` | Falsas divergências |
| 13 | Código fora do formato | `EE.INTT.00067` (5 dígitos) | Provável erro de digitação |
| 14 | Linhas sem código com quantidade | `LMH Padrão` linha 28: "BOMBA - VERIFICAR..." qtd `-1` | Quantidade negativa/sem código |
| 15 | Range inflado | `LMM Padrão` com dimensão A1:XFC168 | Lentidão/arquivo pesado |
| 16 | Exclusões marcadas só por cor | Células vermelhas = excluídos, mas o XLOOKUP as conta | Itens excluídos contados como presentes |
| 17 | Faixas de status fixas para 5 projetos | `IF(H<=2...)` | Não escala para N projetos |

---

## 3. Regras de negócio adotadas no sistema

1. **Chave = código**, normalizado: maiúsculas, sem espaços (inclusive NBSP/tab) nas pontas
   e no meio. Descrição **nunca** é usada para casar itens.
2. **Padrão hierárquico → quantidade consolidada**: para cada código,
   `Qtd padrão = Σ (qtd no kit × qtd do kit)`. Cabeçalhos de kit/grupo não entram na comparação,
   mas ficam guardados (o relatório mostra em quais kits o item aparece).
3. **Lista de projeto**: duplicados são sinalizados e **somados** para a comparação.
4. **Classificação por item** (uma por código):
   * `CONFORME` — presente, quantidade, unidade e descrição compatíveis;
   * `DIVERGENTE` — presente com divergência de **quantidade**, **unidade** e/ou **descrição**
     (os três tipos são marcados individualmente);
   * `AUSENTE NO PROJETO` — no padrão e não na lista;
   * `NÃO PREVISTO NO PADRÃO` — na lista e não no padrão.
5. **Unidades** comparadas por tabela de equivalência editável (`PC=PÇ=PÇS=UN=UND`, `M=MT=METRO`, `CJ=KIT=CONJ`...).
6. **Quantidade** com tolerância configurável (% e absoluta; padrão 0).
7. **Descrição** comparada após normalização (acentos, espaços, pontuação) + similaridade:
   abaixo do limiar (padrão 85%) é divergência; entre o limiar e 100% é "variação menor" (informativo).
8. **Inconsistências de preenchimento** (lista de projeto e padrão): código vazio, código com espaços,
   código fora do formato, quantidade vazia/zero/negativa/erro (`#VALUE!`)/simbólica, quantidade
   em texto, unidade vazia/desconhecida, QTD↔UNID invertidas, descrição vazia,
   **possível erro de digitação** (código a 1 caractere de um código do padrão).
9. **Fornecimento cliente**: sufixo `.C` ou STATUS = CLIENTE → indicado em coluna própria.
10. **Índice de conformidade** = itens conformes ÷ itens do padrão.
11. **Aderência multiprojeto (Consolidado)**: reproduz a regra da planilha, generalizada para N projetos:
    `0% Não Encontrado | ≤40% Div. Alta | ≤60% Div. Moderada | <100% Div. Baixa | 100% Conforme`
    — para N = 5 o resultado é idêntico às faixas 0 / 1–2 / 3 / 4 / 5 da planilha.
12. **Versões de padrão são imutáveis**: uma atualização cria nova versão; a anterior vira
    "Histórica". Padrão usado em conferência não pode ser excluído. Cada conferência guarda o
    `id` da versão usada e um retrato (snapshot) dos resultados.

---

## 4. Arquitetura

```
conferencia_lm/
├── app.py                    # Ponto de entrada Streamlit (navegação + tema)
├── iniciar.bat / iniciar.sh  # Inicialização com 1 clique
├── requirements.txt
├── .streamlit/config.toml    # Tema visual
├── core/                     # Regras de negócio (sem Streamlit; testável)
│   ├── config.py             # Caminhos, constantes, parâmetros padrão
│   ├── database.py           # SQLite: esquema, migração, repositórios
│   ├── normalizacao.py       # Código, unidade, descrição, números
│   ├── leitor_excel.py       # Detecção de cabeçalho/colunas, leitura hierárquica
│   ├── motor_conferencia.py  # Comparação projeto × padrão
│   ├── aderencia.py          # Análise multiprojeto (lógica do Consolidado)
│   └── exportacao.py         # Relatórios Excel (OpenPyXL) e PDF (ReportLab)
├── ui/                       # Telas Streamlit
│   ├── componentes.py        # Cartões de KPI, estilos, tabelas
│   ├── pagina_inicio.py      # Dashboard
│   ├── pagina_conferencia.py # Nova conferência
│   ├── pagina_padroes.py     # Gestão de listas padrão
│   ├── pagina_historico.py   # Histórico e reabertura
│   ├── pagina_aderencia.py   # Consolidado multiprojeto
│   └── pagina_config.py      # Unidades e parâmetros
├── scripts/carregar_exemplo.py  # Carrega a planilha de referência no banco
├── data/conferencia.db       # Banco SQLite (criado automaticamente)
└── tests/                    # Pytest por módulo
```

Camadas: **UI (Streamlit)** → **core (Pandas, regras)** → **SQLite**. O `core` não depende de
Streamlit, o que permite testes automáticos e reaproveitamento futuro (ex.: linha de comando).

### Modelo de dados (SQLite)

* `padroes` (segmento = especialidade da unidade: Clínico/Oftalmológico/Castra Móvel/Odontológico/Farmácia; especialidade = LME/LMM/LMH; revisão, título, arquivo, hash, data, situação VIGENTE/HISTÓRICO)
* `padrao_itens` (linha, kit, código, descrição, unidade, qtd no kit, qtd total)
* `projetos` (número SP/OP, nome, cliente, veículo)
* `listas_projeto` + `lista_itens` (lista importada, preservada como foi lida)
* `conferencias` (projeto, lista, **versão do padrão**, parâmetros, resumo, índice)
* `conferencia_itens` (resultado por código) e `conferencia_inconsistencias`
* `unidades_equivalentes`, `parametros`

---

## 5. Telas e fluxo de utilização

1. **Início (Dashboard)** — KPIs gerais (conferências, índice médio, divergências), conformidade
   por especialidade, evolução no tempo, últimas conferências.
2. **Listas Padrão** — por especialidade: versão vigente, histórico de revisões,
   importar nova revisão (pré-visualização com kits e alertas antes de gravar),
   comparar duas revisões, exportar padrão.
3. **Nova Conferência** — ① informar projeto, especialidade, revisão da lista; ② enviar Excel
   e escolher aba (mapeamento de colunas automático, ajustável); ③ escolher versão do padrão
   (vigente por padrão); ④ executar → painel de resultados com abas (Resumo, Divergências,
   Ausentes, Não previstos, Duplicados, Inconsistências, Todos) e exportação Excel/PDF.
4. **Histórico** — filtros por projeto, especialidade, período, revisão do padrão;
   reabrir resultado, reexportar, excluir conferência.
5. **Aderência Multiprojeto** — escolhe especialidade, padrão e N conferências/listas;
   gera a matriz equivalente à aba Consolidado (com as correções), exportável.
6. **Configurações** — tabela de unidades equivalentes, tolerâncias, limiar de descrição, backup do banco.

Fluxo diário típico: **Nova Conferência → revisar divergências → exportar PDF/Excel → (registro automático no histórico)**.


## Versão 1.1 — padrões por especialidade

* Nova dimensão **especialidade da unidade** (`segmento` no banco): Clínico, Oftalmológico, Castra Móvel,
  Odontológico, Farmácia. Na interface, LME/LMM/LMH passam a ser chamados de **tipo de lista**.
* `padroes`: `UNIQUE(segmento, especialidade, revisao)`; a revisão vigente é única por (segmento, tipo de lista).
* `conferencias` e `listas_projeto` registram o segmento (o da conferência vem do padrão utilizado).
* Migração automática (esquema v2): reconstrói `padroes` com `segmento = 'Clínico'`, adiciona as colunas novas
  e preenche o segmento das conferências existentes; cópia do banco anterior em `*_antes_v2.db`.
* Sugestão automática da especialidade pelo nome do arquivo/cabeçalho (OFTALM, CASTRA, ODONTO, FARMAC, CLINIC),
  com aviso quando difere da seleção.


## Versão 1.3 — base de insumos

* Tabelas `insumos` (código normalizado, descrição, giro, status, observação, ativo, origem PLANILHA/MANUAL) e
  `insumos_importacoes` (histórico). Importação em dois modos: *atualizar* (upsert) e *substituir* (base = planilha).
  Status negativo (NÃO…, INATIVO, REPROVADO, EXCLUÍDO, CANCELADO) importa o item como inativo.
* Motor: item do projeto fora do padrão cujo código está na base ativa recebe o status **INSUMO** (em vez de
  NÃO PREVISTO); compara a descrição com a da base e alerta se divergir. Itens do padrão nunca viram insumo.
  O índice de conformidade (conformes ÷ itens do padrão) não muda.
* `conferencia_itens` guarda `descricao_insumo` e `giro_insumo`: a classificação fica congelada na conferência,
  e alterações posteriores da base não mudam o histórico.

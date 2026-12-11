# Conferência de Listas de Materiais (LME · LMM · LMH)

Sistema interno, executado localmente no navegador, para conferir listas de materiais de projetos
contra as listas padrão da Engenharia, com histórico de revisões dos padrões, painel de indicadores
e relatórios em Excel e PDF.

Tecnologias: Python, Streamlit, Pandas, OpenPyXL, SQLite, ReportLab e Plotly. Não depende de
internet nem de serviços pagos depois de instalado.

> A análise da planilha original, as regras de negócio adotadas e a arquitetura estão em
> [`docs/ANALISE_E_ARQUITETURA.md`](docs/ANALISE_E_ARQUITETURA.md).

---

## 1. Instalação e inicialização

**Pré-requisito:** Python 3.10 ou superior ([python.org](https://www.python.org/downloads/)).
No Windows, marque **"Add Python to PATH"** durante a instalação.

### Windows
Dê dois cliques em **`iniciar.bat`**.

### Linux / macOS
```bash
./iniciar.sh
```

Na primeira execução o script cria o ambiente `.venv` e instala as dependências (alguns minutos).
Nas próximas, o sistema abre direto em **http://localhost:8501**.

### Instalação manual (opcional)
```bash
python -m venv .venv
```
```bash
.venv\Scripts\activate        # Windows  (Linux/macOS: source .venv/bin/activate)
```
```bash
pip install -r requirements.txt
```
```bash
streamlit run app.py
```

### Uso em rede interna (opcional)
Para que colegas acessem pelo navegador a partir do seu computador:
```bash
streamlit run app.py --server.address 0.0.0.0
```
e acessem `http://<nome-ou-IP-do-computador>:8501`.

---

## 2. Primeiros passos

> **Especialidade × Tipo de lista** — cada **especialidade** (Clínico, Oftalmológico, Castra Móvel,
> Odontológico, Farmácia) tem seus próprios padrões **LME (elétrica)**, **LMM (mecânica)** e **LMH (hidráulica)**,
> cada um com revisões independentes. Bancos de versões anteriores são migrados automaticamente na primeira
> abertura: padrões e conferências existentes passam a pertencer a **Clínico**, e uma cópia do banco antigo é
> guardada em `data/conferencia_antes_v2.db`.

1. **Configurações → Banco de dados → Dados de exemplo** (opcional): carrega os padrões e as 15 listas
   da planilha *Conferência Listas x Padrão – Clínico* para conhecer o sistema.
2. **Listas Padrão** → escolha a especialidade → **Importar nova revisão**: envie o Excel do padrão,
   selecione o tipo de lista (LME, LMM ou LMH), confira a pré-visualização (kits, quantidades consolidadas e
   alertas) e informe a revisão (`R0`, `R1`…). O quadro no topo mostra a revisão vigente de cada combinação.
3. **Nova Conferência**: escolha a especialidade, envie a lista do projeto, confirme projeto/tipo de lista/revisão, escolha a
   versão do padrão (a vigente vem selecionada) e clique em **Executar conferência**.
   > Cadastre também a **base de insumos** (Cadastros → Insumos → Importar planilha): itens de consumo fora das
   > listas padrão passam a aparecer na aba **Insumos** da conferência, e não como "Não previstos".
4. Analise as abas **Divergências, Ausentes, Não previstos, Duplicados, Inconsistências** e exporte
   **Excel** ou **PDF**. A conferência fica registrada automaticamente no **Histórico**.

---

## 3. Módulos

| Tela | O que faz |
|---|---|
| **Painel** | Conformidade média, conferências, projetos, divergências e itens não encontrados; filtros por especialidade e tipo de lista; quadro de conformidade por especialidade; evolução; itens mais ausentes e itens fora do padrão mais recorrentes. |
| **Nova Conferência** | Importa a lista (qualquer aba, cabeçalho em qualquer linha, colunas em qualquer ordem), permite ajustar o mapeamento de colunas, executa e salva a conferência. |
| **Histórico** | Filtros por especialidade, tipo de lista, projeto/cliente, período e revisão do padrão; reabre, reexporta ou exclui conferências. |
| **Aderência Multiprojeto** | Evolução da aba *Consolidado*: matriz código × projetos com contagem, % e status; lista itens recorrentes fora do padrão (candidatos à inclusão). |
| **Listas Padrão** | Quadro especialidade × LME/LMM/LMH com a revisão vigente; versões (vigente/histórica), estrutura por kit, consolidado por código, alertas, exportação, comparação entre revisões (incluídos/alterados/excluídos). |
| **Insumos** | Base de insumos (itens de consumo fora das listas padrão): importação da planilha (adicionar/atualizar ou substituir a base), cadastro e edição individual, exclusão, exportação e histórico de importações. Na conferência, itens fora do padrão que estão nesta base aparecem na aba **Insumos**, separados dos **Não previstos**. |
| **Configurações** | Tolerâncias, limiar de descrição, nome nos relatórios, tabela de unidades equivalentes, cópia de segurança. |

### Regras de conferência (resumo)
* **Chave = código**, normalizado (espaços, NBSP e caixa ignorados). A descrição nunca é usada para casar itens.
* **Padrão com kits**: quantidade do padrão = Σ (qtd no kit × qtd do kit) por código.
* **Status por código**: `CONFORME`, `DIVERGENTE` (quantidade, unidade e/ou descrição),
  `AUSENTE NO PROJETO`, `NÃO PREVISTO NO PADRÃO`.
* **Unidades** comparadas pela tabela de equivalência (PC = PÇ = UN = UND, M = MT…).
* **Descrição**: similaridade abaixo do limiar (padrão 85%) = divergência.
* **Duplicados** na lista do projeto são sinalizados e somados.
* **Inconsistências**: código com espaços/fora do formato, possível erro de digitação
  (ex.: `EE.INTT.00067` × `EE.INTT.0067`), quantidade vazia/zero/negativa/simbólica/com erro
  (`#VALUE!`)/em texto, QTD e UNID invertidas, unidade vazia ou não cadastrada, linha sem código.
* **Índice de conformidade** = conformes ÷ itens do padrão.
* **Aderência multiprojeto**: 0% Não Encontrado · ≤40% Div. Alta · ≤60% Div. Moderada · <100% Div. Baixa ·
  100% Conforme (idêntico às faixas 0 / 1–2 / 3 / 4 / 5 da planilha para 5 projetos).

### Rastreabilidade dos padrões
* Cada importação cria uma **nova revisão**; não é possível regravar uma revisão existente.
* Uma revisão usada em conferências **não pode ser excluída**.
* Cada conferência guarda a versão exata do padrão, os parâmetros usados e o resultado completo.

---

## 4. Estrutura de arquivos

```
conferencia_lm/
├── app.py                  # entrada da aplicação
├── iniciar.bat / iniciar.sh
├── requirements.txt
├── core/                   # regras de negócio (independentes da interface)
│   ├── config.py  normalizacao.py  leitor_excel.py  motor_conferencia.py
│   ├── aderencia.py  database.py  visoes.py  exportacao.py
├── ui/                     # telas Streamlit
├── scripts/carregar_exemplo.py
├── exemplos/               # planilha de referência
├── data/conferencia.db     # banco SQLite (criado na 1ª execução)
├── docs/ANALISE_E_ARQUITETURA.md
└── tests/test_sistema.py
```

## 5. Testes
```bash
python -m pytest -q
```
Inclui um teste que reproduz a aba *Consolidado* da planilha original a partir das 15 listas:
os status coincidem, exceto nos códigos com espaço no final, que a planilha marcava
como "não encontrados" por erro de digitação e que o sistema corrige.

## 6. Backup e manutenção
* Todos os dados ficam em `data/conferencia.db`. Use **Configurações → Banco de dados → Gerar cópia de segurança**
  ou copie o arquivo com o sistema fechado.
* Para usar outro local de banco: variável de ambiente `CONFERENCIA_DB=caminho\arquivo.db`.
* Formatos aceitos: `.xlsx` e `.xlsm` (arquivos `.xls` antigos devem ser salvos como `.xlsx`).

#!/usr/bin/env bash
# Inicia o sistema (Linux/macOS). Na primeira execução cria o ambiente e instala as dependências.
set -e
cd "$(dirname "$0")"
if [ ! -x ".venv/bin/python" ]; then
  echo "Primeira execução: criando ambiente Python e instalando dependências..."
  python3 -m venv .venv
  .venv/bin/python -m pip install --upgrade pip
  .venv/bin/python -m pip install -r requirements.txt
fi
# evita o prompt de e-mail do Streamlit na primeira execução
mkdir -p "$HOME/.streamlit"
[ -f "$HOME/.streamlit/credentials.toml" ] || printf '[general]\nemail = ""\n' > "$HOME/.streamlit/credentials.toml"
echo "Iniciando o sistema em http://localhost:8501 ..."
exec .venv/bin/python -m streamlit run app.py --server.headless false

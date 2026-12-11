@echo off
chcp 65001 >nul
title Conferencia de Listas de Materiais
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    echo Primeira execucao: criando ambiente Python e instalando dependencias...
    python -m venv .venv || (echo ERRO: Python 3.10+ nao encontrado. Instale em python.org & pause & exit /b 1)
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt || (echo ERRO na instalacao & pause & exit /b 1)
)
if not exist "%USERPROFILE%\.streamlit" mkdir "%USERPROFILE%\.streamlit"
if not exist "%USERPROFILE%\.streamlit\credentials.toml" (
    echo [general]> "%USERPROFILE%\.streamlit\credentials.toml"
    echo email = "">> "%USERPROFILE%\.streamlit\credentials.toml"
)
echo Iniciando o sistema em http://localhost:8501 ...
".venv\Scripts\python.exe" -m streamlit run app.py --server.headless false
pause

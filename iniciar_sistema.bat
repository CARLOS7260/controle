@echo off
echo Iniciando Sistema PerfilLine...
echo.

REM Verificar se Python está instalado
python --version >nul 2>&1
if errorlevel 1 (
    echo ERRO: Python nao encontrado. Instale o Python primeiro.
    pause
    exit /b 1
)

REM Verificar se as dependências estão instaladas
echo Verificando dependencias...
python -c "import flask, flask_sqlalchemy, pandas, fpdf" >nul 2>&1
if errorlevel 1 (
    echo Instalando dependencias...
    python -m pip install -r requirements.txt
    if errorlevel 1 (
        echo ERRO: Falha ao instalar dependencias.
        pause
        exit /b 1
    )
)

echo.
echo Iniciando aplicacao...
echo Sistema disponivel em: http://127.0.0.1:5000
echo Pressione Ctrl+C para parar o servidor
echo.

REM Iniciar a aplicação
python app.py

pause
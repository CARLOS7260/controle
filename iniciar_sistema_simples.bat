@echo off
title Sistema PerfilLine
color 0A

echo ========================================
echo         SISTEMA PERFILLINE
echo ========================================
echo.

echo Verificando Python...
REM Tentar primeiro com 'py'
py --version >nul 2>&1
if not errorlevel 1 (
    set PYTHON_CMD=py
    echo [OK] Python encontrado (py)
    goto :check_deps
)

REM Tentar com 'python'
python --version >nul 2>&1
if not errorlevel 1 (
    set PYTHON_CMD=python
    echo [OK] Python encontrado (python)
    goto :check_deps
)

REM Tentar com 'python3'
python3 --version >nul 2>&1
if not errorlevel 1 (
    set PYTHON_CMD=python3
    echo [OK] Python encontrado (python3)
    goto :check_deps
)

echo [ERRO] Python nao encontrado!
echo Tente instalar o Python: https://python.org
echo Ou verifique se esta no PATH do sistema
pause
exit /b 1

:check_deps
echo.
echo Verificando dependencias...
%PYTHON_CMD% -c "import flask, flask_sqlalchemy, pandas, fpdf" >nul 2>&1
if errorlevel 1 (
    echo Instalando dependencias...
    %PYTHON_CMD% -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [ERRO] Falha ao instalar dependencias!
        pause
        exit /b 1
    )
)

echo [OK] Dependencias instaladas
echo.

echo ========================================
echo    INICIANDO APLICACAO
echo ========================================
echo Sistema disponivel em: http://127.0.0.1:5000
echo Pressione Ctrl+C para parar
echo.

%PYTHON_CMD% app.py

echo.
echo Aplicacao encerrada.
pause 
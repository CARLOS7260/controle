# Script PowerShell para iniciar o Sistema PerfilLine
# Contorna restrições de segurança do ambiente virtual

Write-Host "=== Sistema PerfilLine ===" -ForegroundColor Green
Write-Host "Iniciando sistema..." -ForegroundColor Yellow

# Verificar se Python está disponível
$pythonCmd = $null

# Tentar primeiro com 'py'
try {
    $pythonVersion = py --version 2>&1
    if ($LASTEXITCODE -eq 0) {
        $pythonCmd = "py"
        Write-Host "Python encontrado: $pythonVersion" -ForegroundColor Green
    }
} catch {
    # Continuar para próxima tentativa
}

# Tentar com 'python'
if (-not $pythonCmd) {
    try {
        $pythonVersion = python --version 2>&1
        if ($LASTEXITCODE -eq 0) {
            $pythonCmd = "python"
            Write-Host "Python encontrado: $pythonVersion" -ForegroundColor Green
        }
    } catch {
        # Continuar para próxima tentativa
    }
}

# Tentar com 'python3'
if (-not $pythonCmd) {
    try {
        $pythonVersion = python3 --version 2>&1
        if ($LASTEXITCODE -eq 0) {
            $pythonCmd = "python3"
            Write-Host "Python encontrado: $pythonVersion" -ForegroundColor Green
        }
    } catch {
        # Continuar para próxima tentativa
    }
}

if (-not $pythonCmd) {
    Write-Host "ERRO: Python não encontrado!" -ForegroundColor Red
    Write-Host "Instale o Python primeiro: https://python.org" -ForegroundColor Yellow
    Read-Host "Pressione Enter para sair"
    exit 1
}

# Verificar dependências
Write-Host "Verificando dependências..." -ForegroundColor Yellow
try {
    & $pythonCmd -c "import flask, flask_sqlalchemy, pandas, fpdf, openpyxl" 2>$null
    if ($LASTEXITCODE -eq 0) {
        Write-Host "Dependências OK!" -ForegroundColor Green
    } else {
        throw "Dependências não encontradas"
    }
} catch {
    Write-Host "Instalando dependências..." -ForegroundColor Yellow
    & $pythonCmd -m pip install -r requirements.txt
    if ($LASTEXITCODE -ne 0) {
        Write-Host "ERRO: Falha ao instalar dependências!" -ForegroundColor Red
        Read-Host "Pressione Enter para sair"
        exit 1
    }
}

Write-Host ""
Write-Host "=== Iniciando Aplicação ===" -ForegroundColor Green
Write-Host "Sistema disponível em: http://127.0.0.1:5000" -ForegroundColor Cyan
Write-Host "Pressione Ctrl+C para parar o servidor" -ForegroundColor Yellow
Write-Host ""

# Iniciar aplicação
& $pythonCmd app.py 
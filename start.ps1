# ============================================
#   PPT Auto Generator - 一键启动脚本
#   支持: Windows (start.bat), Linux/Mac (start.sh)
# ============================================

param(
    [string]$apiKey,
    [switch]$skipInstall
)

$ErrorActionPreference = "Stop"

Write-Host "============================================" -ForegroundColor Cyan
Write-Host "  PPT Auto Generator 一键启动" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host ""

# 检查 Python
Write-Host "[1/4] 检查 Python..." -NoNewline
try {
    $pythonVersion = python --version 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "Python not found"
    }
    Write-Host " OK ($pythonVersion)" -ForegroundColor Green
} catch {
    Write-Host ""
    Write-Host "[错误] 未找到 Python，请先安装 Python 3.8+" -ForegroundColor Red
    exit 1
}

# 检查/安装依赖
Write-Host "[2/4] 检查依赖..." -NoNewline
if (-not $skipInstall) {
    if (-not (python -c "import streamlit" 2>&1)) {
        Write-Host ""
        Write-Host "[3/4] 安装依赖包..." -ForegroundColor Yellow
        pip install -r requirements.txt
        if ($LASTEXITCODE -ne 0) {
            Write-Host "[错误] 依赖安装失败" -ForegroundColor Red
            exit 1
        }
    } else {
        Write-Host " OK" -ForegroundColor Green
    }
} else {
    Write-Host " 跳过" -ForegroundColor Gray
}

# 设置 API Key
Write-Host "[4/4] 检查配置..." -NoNewline
if ($apiKey) {
    $env:ANTHROPIC_AUTH_TOKEN = $apiKey
    Write-Host " API Key 已设置" -ForegroundColor Green
} else {
    if (-not $env:ANTHROPIC_AUTH_TOKEN) {
        Write-Host ""
        Write-Host "[提示] 请在应用界面侧边栏输入您的 MiniMax API Key" -ForegroundColor Yellow
    } else {
        Write-Host " OK" -ForegroundColor Green
    }
}

Write-Host ""
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "  启动中..." -ForegroundColor Cyan
Write-Host "  地址: http://localhost:8501" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host ""

# 启动应用
streamlit run app.py
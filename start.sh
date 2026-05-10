#!/bin/bash

# ============================================
#   PPT Auto Generator 一键启动 (Linux/Mac)
# ============================================

echo "============================================"
echo "  PPT Auto Generator 一键启动"
echo "============================================"
echo ""

# 检查 Python
if ! command -v python3 &> /dev/null; then
    if ! command -v python &> /dev/null; then
        echo "[错误] 未找到 Python，请先安装 Python 3.8+"
        exit 1
    fi
    PYTHON_CMD="python"
else
    PYTHON_CMD="python3"
fi

echo "Python 版本: $($PYTHON_CMD --version)"

# 检查依赖
echo ""
echo "[1/3] 检查依赖..."

if ! $PYTHON_CMD -c "import streamlit" &> /dev/null; then
    echo "[2/3] 安装依赖包..."
    pip install -r requirements.txt
    if [ $? -ne 0 ]; then
        echo "[错误] 依赖安装失败"
        exit 1
    fi
fi

# 设置 API Key
echo "[3/3] 检查 API Key..."
if [ -z "$ANTHROPIC_AUTH_TOKEN" ]; then
    echo ""
    echo "[提示] 请在应用界面侧边栏输入您的 MiniMax API Key"
    echo ""
fi

echo ""
echo "============================================"
echo "  启动中... 浏览器将自动打开"
echo "  地址: http://localhost:8501"
echo "============================================"
echo ""

# 启动应用
streamlit run app.py
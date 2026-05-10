@echo off
chcp 65001 > nul
echo ============================================
echo   PPT Auto Generator 一键启动
echo ============================================
echo.

:: 检查 Python
python --version > nul 2>&1
if errorlevel 1 (
    echo [错误] 未找到 Python，请先安装 Python 3.8+
    pause
    exit /b 1
)

:: 检查依赖
echo [1/3] 检查依赖...
pip show streamlit > nul 2>&1
if errorlevel 1 (
    echo [2/3] 安装依赖包...
    pip install -r requirements.txt
    if errorlevel 1 (
        echo [错误] 依赖安装失败
        pause
        exit /b 1
    )
)

:: 设置 API Key（如果已设置则跳过）
if defined MINIMAX_API_KEY (
    echo [3/3] 已检测到 API Key，启动应用...
) else (
    echo.
    echo [提示] 请在应用界面侧边栏输入您的 MiniMax API Key
    echo.
)

:: 启动应用
echo.
echo ============================================
echo   启动中... 浏览器将自动打开
echo   地址: http://localhost:8501
echo ============================================
echo.

streamlit run app.py
pause
# ============================================
#   PPT Auto Generator - 依赖安装脚本
# ============================================

@echo off
chcp 65001 > nul

echo ============================================
echo   安装 PPT Auto Generator 依赖
echo ============================================
echo.

pip install -r requirements.txt

if errorlevel 1 (
    echo.
    echo [错误] 依赖安装失败
    pause
    exit /b 1
)

echo.
echo ============================================
echo   依赖安装完成！
echo ============================================
echo.
echo 运行以下命令启动应用:
echo   streamlit run app.py
echo.
pause
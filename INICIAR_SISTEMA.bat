@echo off
chcp 65001 >nul
echo ========================================
echo   SISTEMA DE EXPORTAÇÃO - Processador de Pedidos
echo ========================================
echo.
echo Iniciando servidor...
echo Acesse: http://localhost:5000
echo.
echo Pressione Ctrl+C para parar.
echo ========================================
echo.
cd /d "%~dp0"
python app.py
pause

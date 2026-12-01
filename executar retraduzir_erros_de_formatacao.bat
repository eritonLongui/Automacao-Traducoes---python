@echo off
title Retraduzir Erros de Formatacao

cd /d "%~dp0"

python retraduzir_erros_de_formatacao.py

if errorlevel 1 (
    echo.
    echo Ocorreu um erro durante a execucao.
)

echo.
pause

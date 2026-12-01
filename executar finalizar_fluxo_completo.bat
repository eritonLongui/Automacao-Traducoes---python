@echo off
title Finalizar Fluxo Completo

cd /d "%~dp0"

echo ==================================================
echo Executando finalizar_fluxo_completo.py...
echo ==================================================
python finalizar_fluxo_completo.py

if errorlevel 1 (
    echo.
    echo Ocorreu um erro ao executar finalizar_fluxo_completo.py.
    pause
    exit /b 1
)

:: Oculta novamente os dois executaveis de recuperacao de erro
if exist "executar retraduzir_erros_de_formatacao.bat" attrib +h "executar retraduzir_erros_de_formatacao.bat"
if exist "executar finalizar_fluxo_completo.bat" attrib +h "executar finalizar_fluxo_completo.bat"

echo.
echo =======================================================
echo Atualizando data das certidoes para a data atual...
echo =======================================================
python atualizar_data_traducoes.py

if errorlevel 1 (
    echo.
    echo Ocorreu um erro ao atualizar a data das certidoes.
    pause
    exit /b 1
)

echo.
echo ======================================
echo Executando numerar_traducoes.py...
echo ======================================
python numerar_traducoes.py

if errorlevel 1 (
    echo.
    echo Ocorreu um erro ao executar numerar_traducoes.py.
    pause
    exit /b 1
)

echo.
echo ======================================
echo Fluxo finalizado com sucesso!
echo ======================================
pause

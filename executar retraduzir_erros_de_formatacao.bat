@echo off
title Retraduzir Erros de Formatacao

cd /d "%~dp0"

echo ==================================================
echo Executando retraduzir_erros_de_formatacao.py...
echo ==================================================
python retraduzir_erros_de_formatacao.py

if errorlevel 1 (
    echo.
    echo Ocorreu um erro ao executar retraduzir_erros_de_formatacao.py.
    pause
    exit /b 1
)

:: Oculta novamente os dois executaveis de recuperacao de erro
if exist "executar retraduzir_erros_de_formatacao.bat" attrib +h "executar retraduzir_erros_de_formatacao.bat"
if exist "executar finalizar_fluxo_completo.bat" attrib +h "executar finalizar_fluxo_completo.bat"

echo.
echo ===================================
echo Executando formatar_certidoes.py...
echo ===================================
python formatar_certidoes.py

if errorlevel 1 (
    echo.
    echo Ocorreu um erro ao executar formatar_certidoes.py.
    pause
    exit /b 1
)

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
echo Fluxo de retraducao concluido com sucesso!
echo ======================================
pause

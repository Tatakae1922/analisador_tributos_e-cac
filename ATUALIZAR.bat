@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"

echo ====================================================================
echo   ATUALIZAR ANALISADOR DE TRIBUTOS HEC
echo   Limpa a geracao anterior, gera o executavel versionado e sobe o
echo   codigo-fonte atualizado para o GitHub.
echo ====================================================================
echo.

set /p VERSAO="Numero da versao (ex.: 01.1): "
if "%VERSAO%"=="" (
    echo.
    echo       Nenhuma versao informada. Cancelado.
    pause
    exit /b 1
)
set NOME=AnalisadorTributos_HEC_v%VERSAO%

echo.
echo [1/4] Limpando geracao anterior (dist e build)...
if exist dist rmdir /s /q dist
if exist build rmdir /s /q build
if exist "%NOME%.spec" del "%NOME%.spec"
echo       OK.
echo.

echo [2/4] Gerando o executavel %NOME%.exe ...
python -m PyInstaller --onedir --windowed --name %NOME% --icon logo_hec.ico --add-data "logo.png;." --add-data "logo_hec.ico;." --collect-all customtkinter --collect-all pdfplumber --hidden-import motor_tributos --hidden-import DESIGN_BASE_HEC --exclude-module pyarrow --exclude-module matplotlib --exclude-module scipy --exclude-module IPython --exclude-module notebook --exclude-module PyQt5 --exclude-module PySide2 --exclude-module PySide6 --exclude-module PyQt6 --exclude-module tornado --exclude-module pytest AnalisadorTributosHEC.py

if not exist "dist\%NOME%\%NOME%.exe" (
    echo.
    echo ====================================================================
    echo   ERRO: o executavel nao foi gerado. Confira as mensagens acima.
    echo   O codigo NAO sera enviado ao GitHub.
    echo ====================================================================
    pause
    exit /b 1
)
echo       OK. Gerado em dist\%NOME%\%NOME%.exe
echo.

echo [3/4] Abrindo o programa para voce conferir antes de publicar...
start "" "dist\%NOME%\%NOME%.exe"
echo       Teste o programa. Feche a janela dele quando terminar.
pause
echo.

echo [4/4] Enviando o codigo-fonte atualizado para o GitHub...
set /p MSG="Descreva em uma linha o que mudou nesta versao: "
if "%MSG%"=="" set MSG=Atualizacao do Analisador de Tributos HEC v%VERSAO%

if exist "%NOME%.spec" del "%NOME%.spec"

git add -A
git commit -m "%MSG%"
if errorlevel 1 (
    echo.
    echo       Nada novo para commitar, ou houve um erro no commit.
    echo       Verifique acima antes de continuar.
    pause
    exit /b 1
)

git push
if errorlevel 1 (
    echo.
    echo ====================================================================
    echo   ERRO ao enviar para o GitHub. O commit foi feito localmente, mas
    echo   nao foi enviado. Confira sua conexao e tente "git push" de novo.
    echo ====================================================================
    pause
    exit /b 1
)

echo.
echo ====================================================================
echo   CONCLUIDO.
echo   - Executavel novo em: dist\%NOME%\%NOME%.exe
echo   - Codigo-fonte enviado ao GitHub.
echo.
echo   Falta so: distribuir a pasta dist\%NOME%, atualizar o
echo   Historico_de_versoes.txt (formato vX.Y - DD/MM/AAAA) e avisar a
echo   equipe.
echo ====================================================================
pause

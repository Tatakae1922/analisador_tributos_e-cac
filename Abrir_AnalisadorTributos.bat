@echo off
setlocal

:: ====================================================================
::  ABRIR ANALISADOR DE TRIBUTOS HEC (via servidor, com copia local automatica)
:: ====================================================================
::  Copia a pasta do programa do servidor para o computador do usuario
::  (so o que mudou - da segunda vez em diante e quase instantaneo) e
::  abre a COPIA LOCAL. Rodar o programa direto da rede e sempre lento.
::
::  CONFIGURACAO (uma vez so):
::  Ajuste a linha "set ORIGEM=" abaixo para o caminho da pasta do
::  servidor que CONTEM a pasta do programa. Exemplo: se o programa
::  esta em \\MEUSERVIDOR\Contabil\AnalisadorTributosHEC\AnalisadorTributos_HEC_v01.0
::  entao ORIGEM deve ser \\MEUSERVIDOR\Contabil\AnalisadorTributosHEC
::  (SEM aspas, SEM barra no final)
:: ====================================================================

set ORIGEM=\\SERVIDOR\Contabil\AnalisadorTributosHEC
set DESTINO=%LOCALAPPDATA%\AnalisadorTributosHEC

echo ====================================================================
echo   ANALISADOR DE TRIBUTOS HEC - Iniciando...
echo ====================================================================
echo.
echo Pasta do servidor - ORIGEM: %ORIGEM%
echo Pasta local - DESTINO:      %DESTINO%
echo.

if not exist "%ORIGEM%" (
    echo --------------------------------------------------------------
    echo   ERRO: nao encontrei a pasta do servidor acima.
    echo.
    echo   Possiveis causas:
    echo   1. O caminho na linha "set ORIGEM=" esta errado. Clique com
    echo      o botao direito neste arquivo, escolha Editar e confira.
    echo   2. O caminho foi colocado entre aspas - tire as aspas.
    echo   3. Este computador nao tem acesso a essa pasta da rede.
    echo --------------------------------------------------------------
    echo.
    pause
    exit /b 1
)

echo Sincronizando com o servidor - so baixa o que mudou...
echo Na primeira vez pode demorar 1-2 minutos. Nas proximas, segundos.
echo.
robocopy "%ORIGEM%" "%DESTINO%" /MIR /XF Abrir_AnalisadorTributos.bat /NFL /NDL /NJH /NJS /NP /R:1 /W:1
set RC=%errorlevel%
echo.
echo Codigo de retorno do robocopy: %RC%  -- de 0 a 7 e normal/sucesso

if %RC% GEQ 8 (
    echo --------------------------------------------------------------
    echo   ERRO: a copia do servidor falhou. Confira se voce tem
    echo   permissao de leitura na pasta do servidor e tente de novo.
    echo --------------------------------------------------------------
    echo.
    pause
    exit /b 1
)

set ACHOU=
for /r "%DESTINO%" %%F in (AnalisadorTributos_HEC_*.exe) do set ACHOU=%%F

if "%ACHOU%"=="" (
    echo --------------------------------------------------------------
    echo   ERRO: a copia funcionou, mas nao encontrei nenhum arquivo
    echo   AnalisadorTributos_HEC_*.exe dentro de:
    echo   %DESTINO%
    echo.
    echo   Confira se a pasta do servidor - ORIGEM - realmente contem a
    echo   pasta do programa, exemplo: AnalisadorTributos_HEC_v01.0 com
    echo   o .exe e a pasta _internal dentro.
    echo --------------------------------------------------------------
    echo.
    pause
    exit /b 1
)

echo.
echo Arquivo encontrado: %ACHOU%
echo Tentando abrir...
start "" "%ACHOU%"

echo Aguardando 5 segundos para conferir se o programa realmente abriu...
timeout /t 5 >nul

tasklist /fi "imagename eq AnalisadorTributos_HEC*" 2>nul | find /i "AnalisadorTributos_HEC" >nul
if errorlevel 1 (
    echo --------------------------------------------------------------
    echo   ATENCAO: o comando de abrir foi enviado, mas o programa NAO
    echo   aparece rodando agora. Causas mais comuns:
    echo.
    echo   1. O Windows SmartScreen bloqueou silenciosamente o arquivo
    echo      por ele ter acabado de ser copiado da rede - comum na
    echo      primeira vez. Va ate a pasta abaixo e abra o .exe com
    echo      duplo-clique manualmente uma vez -- se aparecer um aviso
    echo      azul "O Windows protegeu o computador", clique em
    echo      "Mais informacoes" e depois em "Executar assim mesmo".
    echo      Depois disso, o atalho automatico deve passar a funcionar.
    echo.
    echo   2. O antivirus da empresa pode ter colocado o arquivo em
    echo      quarentena. Confira o historico/quarentena do antivirus.
    echo.
    echo   Pasta onde o programa foi copiado:
    echo   %DESTINO%
    echo --------------------------------------------------------------
) else (
    echo --------------------------------------------------------------
    echo   OK! O Analisador de Tributos HEC esta rodando.
    echo --------------------------------------------------------------
)
echo.
pause

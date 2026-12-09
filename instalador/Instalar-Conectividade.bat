@echo off
REM ===========================================================================
REM  Instalar-Conectividade.bat
REM  Instalador da Conectividade Canada (extensao Chrome/Edge + native host C#).
REM
REM  O QUE ELE FAZ (sem o cliente precisar configurar nada a mao):
REM   1. Copia o native host (ConectividadeHost.exe) e os arquivos da extensao
REM      para C:\sga\conectividade\.
REM   2. Gera o manifesto do native host (com.canada.conectividade.json) com o
REM      caminho certo do .exe e o ID FIXO da extensao.
REM   3. Registra o native host no Chrome E no Edge (HKCU, sem precisar de admin).
REM   4. Deixa a extensao pronta para carregar (e, se possivel, forca a
REM      instalacao por politica de registro).
REM
REM  COMO USAR: copie a pasta inteira do projeto para a maquina do cliente e
REM  de um duplo-clique neste arquivo. (Nao precisa ser admin para o basico.)
REM ===========================================================================

setlocal EnableDelayedExpansion
cd /d "%~dp0"

REM ---- Configuracao ---------------------------------------------------------
set "DESTINO=C:\sga\conectividade"
set "EXTENSAO_DESTINO=%DESTINO%\extension"
set "ID_EXTENSAO=ihogejnbghlibacfddedfpledjjlehhj"
set "HOST_NAME=com.canada.conectividade"
set "MANIFESTO=%DESTINO%\%HOST_NAME%.json"

echo.
echo ============================================================
echo   Instalador Conectividade Canada
echo ============================================================
echo.

REM ---- 1. Cria a pasta de destino ------------------------------------------
if not exist "%DESTINO%" mkdir "%DESTINO%"
if not exist "%EXTENSAO_DESTINO%" mkdir "%EXTENSAO_DESTINO%"

REM ---- 2. Copia o .exe do native host --------------------------------------
echo [1/5] Copiando o servico (native host)...
set "EXE_ORIGEM=%~dp0ConectividadeHost.exe"
if not exist "%EXE_ORIGEM%" set "EXE_ORIGEM=%~dp0..\native-host\bin\Release\net8.0-windows\win-x64\publish\ConectividadeHost.exe"
if not exist "%EXE_ORIGEM%" (
    echo    [ERRO] Nao encontrei o ConectividadeHost.exe.
    echo           Gere o .exe antes ^(native-host\gerar-exe.bat^) ou coloque-o
    echo           junto deste instalador.
    echo.
    pause
    exit /b 1
)
copy /y "%EXE_ORIGEM%" "%DESTINO%\ConectividadeHost.exe" >nul
if errorlevel 1 (
    echo    [ERRO] Falha ao copiar o .exe. Feche o Chrome/Edge e tente de novo.
    pause
    exit /b 1
)

REM ---- 3. Copia os arquivos da extensao ------------------------------------
echo [2/5] Copiando os arquivos da extensao...
set "EXT_ORIGEM=%~dp0extension"
if not exist "%EXT_ORIGEM%" set "EXT_ORIGEM=%~dp0..\extension"
xcopy /e /i /y "%EXT_ORIGEM%" "%EXTENSAO_DESTINO%" >nul

REM ---- 4. Gera o manifesto do native host com o caminho certo --------------
echo [3/5] Gerando o manifesto do native host...
set "EXE_PATH=%DESTINO%\ConectividadeHost.exe"
set "EXE_PATH_JSON=%EXE_PATH:\=\\%"
(
    echo {
    echo   "name": "%HOST_NAME%",
    echo   "description": "Native host da Conectividade Canada",
    echo   "path": "%EXE_PATH_JSON%",
    echo   "type": "stdio",
    echo   "allowed_origins": [
    echo     "chrome-extension://%ID_EXTENSAO%/"
    echo   ]
    echo }
) > "%MANIFESTO%"

REM ---- 5. Registra o native host no Chrome e no Edge (HKCU) -----------------
echo [4/5] Registrando o servico no Chrome e no Edge...
set "MANIFESTO_REG=%MANIFESTO:\=\\%"
reg add "HKCU\Software\Google\Chrome\NativeMessagingHosts\%HOST_NAME%" /ve /t REG_SZ /d "%MANIFESTO%" /f >nul
reg add "HKCU\Software\Microsoft\Edge\NativeMessagingHosts\%HOST_NAME%"   /ve /t REG_SZ /d "%MANIFESTO%" /f >nul

echo [5/5] Concluido.
echo.
echo ============================================================
echo   INSTALACAO BASICA CONCLUIDA
echo ------------------------------------------------------------
echo   Servico (host) instalado em:
echo     %DESTINO%\ConectividadeHost.exe
echo   Extensao copiada para:
echo     %EXTENSAO_DESTINO%
echo   ID da extensao: %ID_EXTENSAO%
echo ============================================================
echo.
echo   FALTA 1 PASSO MANUAL ^(uma unica vez^):
echo   ------------------------------------------------------------
echo   Carregar a extensao no navegador:
echo     1. Abra  chrome://extensions   ^(ou  edge://extensions^)
echo     2. Ative o "Modo do desenvolvedor"
echo     3. Clique em "Carregar sem compactacao"
echo     4. Selecione a pasta:
echo          %EXTENSAO_DESTINO%
echo.
echo   ^(Dica: como a extensao tem uma chave fixa, o ID sera SEMPRE
echo    %ID_EXTENSAO% em qualquer maquina.^)
echo.
pause
endlocal

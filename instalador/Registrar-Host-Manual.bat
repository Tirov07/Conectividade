@echo off
REM ===========================================================================
REM  Registrar-Host-Manual.bat
REM
REM  Registra (ou re-registra) o native host da Conectividade no Chrome e no
REM  Edge, caso o Setup nao tenha criado a chave (ex.: redirecionamento 32/64
REM  bits). Use para testar/consertar rapidamente SEM recompilar o instalador.
REM
REM  Pre-requisito: os arquivos ja devem estar em C:\sga\conectividade\
REM  (ConectividadeHost.exe + extension\). Se instalou pelo Setup, ja estao.
REM
REM  Rode como ADMINISTRADOR (botao direito > Executar como administrador)
REM  para gravar em HKLM. Ele tambem grava em HKCU (nao exige admin).
REM ===========================================================================
setlocal
set "DESTINO=C:\sga\conectividade"
set "HOST_NAME=com.canada.conectividade"
set "ID_EXTENSAO=ihogejnbghlibacfddedfpledjjlehhj"
set "MANIFESTO=%DESTINO%\%HOST_NAME%.json"
set "EXE=%DESTINO%\ConectividadeHost.exe"

echo.
echo === Registrar native host da Conectividade ===
echo.

if not exist "%EXE%" (
    echo [ERRO] Nao encontrei %EXE%
    echo        Rode o Setup primeiro (ou copie os arquivos para %DESTINO%).
    pause & exit /b 1
)

REM --- Gera o manifesto JSON do host (caminho com barra dupla) ---
set "EXE_JSON=%EXE:\=\\%"
(
    echo {
    echo   "name": "%HOST_NAME%",
    echo   "description": "Native host da Conectividade Canada",
    echo   "path": "%EXE_JSON%",
    echo   "type": "stdio",
    echo   "allowed_origins": [
    echo     "chrome-extension://%ID_EXTENSAO%/"
    echo   ]
    echo }
) > "%MANIFESTO%"
echo Manifesto gerado: %MANIFESTO%

REM --- Registra no Chrome e no Edge, em HKLM (64-bit real) e HKCU ---
REM /reg:64 forca a view de 64 bits do registro (evita WOW6432Node).
reg add "HKLM\Software\Google\Chrome\NativeMessagingHosts\%HOST_NAME%" /ve /t REG_SZ /d "%MANIFESTO%" /f /reg:64 >nul 2>&1
reg add "HKLM\Software\Microsoft\Edge\NativeMessagingHosts\%HOST_NAME%"  /ve /t REG_SZ /d "%MANIFESTO%" /f /reg:64 >nul 2>&1
reg add "HKCU\Software\Google\Chrome\NativeMessagingHosts\%HOST_NAME%" /ve /t REG_SZ /d "%MANIFESTO%" /f >nul 2>&1
reg add "HKCU\Software\Microsoft\Edge\NativeMessagingHosts\%HOST_NAME%"  /ve /t REG_SZ /d "%MANIFESTO%" /f >nul 2>&1

echo.
echo === Conferencia (deve mostrar o caminho do .json) ===
echo -- HKCU Chrome:
reg query "HKCU\Software\Google\Chrome\NativeMessagingHosts\%HOST_NAME%" /ve 2>nul
echo -- HKLM Chrome (64):
reg query "HKLM\Software\Google\Chrome\NativeMessagingHosts\%HOST_NAME%" /ve /reg:64 2>nul

echo.
echo Pronto. FECHE o Chrome por completo e abra de novo para ele reler o host.
echo.
pause
endlocal

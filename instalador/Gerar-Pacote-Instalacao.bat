@echo off
REM ===========================================================================
REM  Gerar-Pacote-Instalacao.bat   (rodar na SUA maquina - Canada)
REM
REM  Monta uma pasta ENXUTA (dist\) so com o necessario para instalar no cliente,
REM  e gera um ZIP pronto para levar. O cliente NAO precisa da pasta do projeto.
REM
REM  Conteudo do pacote gerado (dist\):
REM    - ConectividadeHost.exe      (compilado)
REM    - extension\                 (a extensao)
REM    - Instalar-Conectividade.bat (o instalador)
REM    - LEIA-ME.txt
REM
REM  Fluxo: este .bat compila o .exe (se o .NET SDK estiver instalado), copia
REM  tudo para dist\ e zipa em ConectividadeCanada-Instalador.zip.
REM ===========================================================================
setlocal EnableDelayedExpansion
cd /d "%~dp0"

set "RAIZ=%~dp0.."
set "DIST=%~dp0dist"
set "ZIP=%~dp0ConectividadeCanada-Instalador.zip"

echo.
echo ============================================================
echo   Gerando pacote de instalacao da Conectividade
echo ============================================================
echo.

REM ---- 1. Compila o .exe (se possivel) --------------------------------------
echo [1/4] Compilando o native host (.exe)...
where dotnet >nul 2>&1
if %errorlevel%==0 (
    pushd "%RAIZ%\native-host"
    dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=false
    popd
) else (
    echo    [AVISO] "dotnet" nao encontrado. Vou tentar usar um .exe ja compilado.
)

set "EXE=%RAIZ%\native-host\bin\Release\net8.0-windows\win-x64\publish\ConectividadeHost.exe"
if not exist "%EXE%" (
    echo    [ERRO] Nao encontrei o ConectividadeHost.exe compilado em:
    echo           %EXE%
    echo           Instale o .NET 8 SDK e rode de novo, ou compile antes.
    pause & exit /b 1
)

REM ---- 2. Monta a pasta dist\ -----------------------------------------------
echo [2/4] Montando a pasta dist\...
if exist "%DIST%" rmdir /s /q "%DIST%"
mkdir "%DIST%"
mkdir "%DIST%\extension"

copy /y "%EXE%" "%DIST%\ConectividadeHost.exe" >nul
xcopy /e /i /y "%RAIZ%\extension" "%DIST%\extension" >nul
copy /y "%~dp0Instalar-Conectividade.bat" "%DIST%\Instalar-Conectividade.bat" >nul

REM ---- 3. LEIA-ME do cliente ------------------------------------------------
echo [3/4] Escrevendo LEIA-ME.txt...
(
    echo CONECTIVIDADE CANADA - INSTALACAO
    echo ====================================
    echo.
    echo 1^) Rode "Instalar-Conectividade.bat" ^(duplo-clique^).
    echo    Ele instala o servico e copia a extensao para C:\sga\conectividade.
    echo.
    echo 2^) Abra o Chrome ^(ou Edge^) e va em:  chrome://extensions
    echo    - Ative o "Modo do desenvolvedor" ^(canto superior direito^)
    echo    - Clique em "Carregar sem compactacao"
    echo    - Selecione a pasta:  C:\sga\conectividade\extension
    echo.
    echo 3^) Faca login no site do Cronotacografo ^(Inmetro^) no mesmo Chrome.
    echo.
    echo Pronto. O SGA ja conversa com a extensao.
    echo.
    echo Suporte: Canada Informatica.
) > "%DIST%\LEIA-ME.txt"

REM ---- 4. Zipa o pacote ------------------------------------------------------
echo [4/4] Gerando o ZIP...
if exist "%ZIP%" del /q "%ZIP%"
powershell -NoProfile -Command "Compress-Archive -Path '%DIST%\*' -DestinationPath '%ZIP%' -Force" 2>nul
if exist "%ZIP%" (
    echo.
    echo  OK! Pacote gerado:
    echo    %ZIP%
    echo  ^(Leve ESTE zip para a maquina do cliente, descompacte e rode o .bat.^)
) else (
    echo.
    echo  [AVISO] Nao consegui zipar automaticamente. Use a pasta:
    echo    %DIST%
)
echo.
pause
endlocal

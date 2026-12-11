; ===========================================================================
;  Conectividade.iss  -  Script do Inno Setup para gerar o Setup.exe unico.
;
;  O QUE O SETUP FAZ (duplo-clique no cliente):
;    1. Copia o ConectividadeHost.exe para C:\sga\conectividade\
;    2. Copia a pasta da extensao para C:\sga\conectividade\extension\
;    3. Gera o manifesto do native host (com.canada.conectividade.json) com o
;       caminho certo e o ID FIXO da extensao
;    4. Registra o native host no Chrome E no Edge
;    5. No fim, abre chrome://extensions e mostra como carregar a extensao
;
;  NAO precisa instalar .NET: o .exe ja e self-contained (o .NET vai embutido).
;
;  COMO GERAR O Setup.exe (na SUA maquina, uma vez):
;    1. Instale o Inno Setup: https://jrsoftware.org/isdl.php  (gratuito)
;    2. git pull  (pegar a versao mais recente do codigo)
;    3. Gere o .exe do host:  native-host\gerar-exe.bat
;       >>> IMPORTANTE: o Inno NAO compila nada; ele so EMPACOTA o .exe que ja
;           esta em native-host\bin\Release\...\publish. Se voce pular este
;           passo, o Setup leva um .exe ANTIGO para o cliente. SEMPRE recompile
;           o host (passo 3) ANTES de compilar o .iss (passo 4).
;    4. Abra ESTE arquivo (.iss) no Inno Setup e clique em "Compile" (Ctrl+F9)
;    5. O Setup.exe sai em  instalador\inno\Output\ConectividadeCanada-Setup.exe
;    Leve so esse Setup.exe para o cliente.
; ===========================================================================

#define MyAppName "Conectividade Canada"
; Mantenha igual a versao do extension\manifest.json e do VersaoHost (Program.cs).
#define MyAppVersion "0.7.0"
#define MyPublisher "Canada Informatica"
#define IdExtensao "ihogejnbghlibacfddedfpledjjlehhj"
#define HostName "com.canada.conectividade"
; Pasta de destino fixa (o SGA/host usam esse caminho).
#define Destino "C:\sga\conectividade"

[Setup]
AppId={{B7E9B2A1-7C3D-4E55-9A20-CANADACONECT01}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyPublisher}
; Instala sem exigir pasta de Program Files; usamos C:\sga\conectividade direto.
DefaultDirName={#Destino}
DisableDirPage=yes
DisableProgramGroupPage=yes
; Precisa de admin para gravar em C:\sga e no registro HKLM (Chrome/Edge).
PrivilegesRequired=admin
; IMPORTANTE: roda o instalador em modo 64-bit em Windows x64. Sem isto, o
; instalador (32-bit por padrao) grava o registro HKLM redirecionado para
; WOW6432Node, ONDE O CHROME (64-bit) NAO PROCURA o native host -> a chave
; "some" e a extensao nao conecta. Com isto, grava no HKLM real.
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=Output
OutputBaseFilename=ConectividadeCanada-Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
; Idioma/rotulos em portugues no corpo das mensagens.
AppComments=Conectividade Canada - Cronotacografo (Inmetro)

[Languages]
Name: "brazilianportuguese"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Files]
; O .exe self-contained do native host. Ajuste o caminho se necessario.
Source: "..\..\native-host\bin\Release\net8.0-windows\win-x64\publish\ConectividadeHost.exe"; DestDir: "{#Destino}"; Flags: ignoreversion
; A pasta inteira da extensao (todos os arquivos e subpastas, ex. icons).
Source: "..\..\extension\*"; DestDir: "{#Destino}\extension"; Flags: ignoreversion recursesubdirs createallsubdirs

[Registry]
; Registra o native host. Gravamos em HKLM (todas as contas) E em HKCU (conta
; atual) para o Chrome/Edge sempre acharem, independ 32/64 bits. O Chrome lê os
; dois. Em 64-bit mode (ver [Setup]) o HKLM vai para o lugar certo (sem WOW6432).
; --- Chrome ---
Root: HKLM; Subkey: "Software\Google\Chrome\NativeMessagingHosts\{#HostName}"; ValueType: string; ValueData: "{#Destino}\{#HostName}.json"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Google\Chrome\NativeMessagingHosts\{#HostName}"; ValueType: string; ValueData: "{#Destino}\{#HostName}.json"; Flags: uninsdeletekey
; --- Edge ---
Root: HKLM; Subkey: "Software\Microsoft\Edge\NativeMessagingHosts\{#HostName}"; ValueType: string; ValueData: "{#Destino}\{#HostName}.json"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Edge\NativeMessagingHosts\{#HostName}"; ValueType: string; ValueData: "{#Destino}\{#HostName}.json"; Flags: uninsdeletekey

[Code]
// Gera o manifesto JSON do native host apos copiar os arquivos, com o caminho
// real do .exe e o ID fixo da extensao.
procedure GerarManifestoHost();
var
  caminhoJson, conteudo, exePath: string;
begin
  exePath := ExpandConstant('{#Destino}\ConectividadeHost.exe');
  // No JSON do Chrome o caminho usa barra dupla.
  StringChangeEx(exePath, '\', '\\', True);
  conteudo :=
    '{' + #13#10 +
    '  "name": "{#HostName}",' + #13#10 +
    '  "description": "Native host da Conectividade Canada",' + #13#10 +
    '  "path": "' + exePath + '",' + #13#10 +
    '  "type": "stdio",' + #13#10 +
    '  "allowed_origins": [' + #13#10 +
    '    "chrome-extension://{#IdExtensao}/"' + #13#10 +
    '  ]' + #13#10 +
    '}' + #13#10;
  caminhoJson := ExpandConstant('{#Destino}\{#HostName}.json');
  SaveStringToFile(caminhoJson, conteudo, False);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
    GerarManifestoHost();
end;

[Run]
; Ao terminar, abre a tela de extensoes do Chrome para o cliente carregar a
; extensao (unico passo manual que o Chrome exige por seguranca).
Filename: "cmd.exe"; Parameters: "/c start chrome ""chrome://extensions"""; Flags: nowait runhidden skipifsilent

[Messages]
brazilianportuguese.FinishedLabel=A instalacao foi concluida.%n%nFALTA 1 PASSO (uma vez):%n1) Em chrome://extensions, ative o "Modo do desenvolvedor".%n2) Clique em "Carregar sem compactacao".%n3) Selecione a pasta:  C:\sga\conectividade\extension%n%nDepois, faca login no site do Cronotacografo (Inmetro) no mesmo Chrome.

[UninstallDelete]
; Remove o manifesto gerado e a pasta ao desinstalar.
Type: files; Name: "{#Destino}\{#HostName}.json"
Type: filesandordirs; Name: "{#Destino}\extension"

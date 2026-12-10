# Gerar o instalador único (Setup.exe) com Inno Setup

Este é o jeito de ter um **instalador de verdade**: o cliente dá dois cliques no
`ConectividadeCanada-Setup.exe` e ele deixa tudo pronto (pastas, arquivos e
registro). Feito com **Inno Setup** (gratuito).

## Você NÃO precisa instalar .NET no cliente

O `ConectividadeHost.exe` é compilado **self-contained** (`--self-contained
true`), ou seja, o .NET vai **embutido** no próprio `.exe`. O cliente não precisa
ter .NET instalado. Por isso o Setup só copia arquivos e registra — nada de
instalar runtime.

## Passo a passo (faça na SUA máquina, uma vez por versão)

1. **Instale o Inno Setup** (gratuito): https://jrsoftware.org/isdl.php
2. **Gere o `.exe` do host** (ele é a peça que o Setup empacota):
   ```
   native-host\gerar-exe.bat
   ```
   Isso cria `native-host\bin\Release\net8.0-windows\win-x64\publish\ConectividadeHost.exe`.
3. **Abra** o arquivo `instalador\inno\Conectividade.iss` no Inno Setup.
4. Clique em **Compile** (ou menu Build → Compile / `Ctrl+F9`).
5. O instalador final sai em:
   ```
   instalador\inno\Output\ConectividadeCanada-Setup.exe
   ```
6. **Leve só esse `Setup.exe`** para a máquina do cliente.

> Atualize o `#define MyAppVersion` no topo do `.iss` quando subir a versão da
> extensão, só para o instalador mostrar o número certo.

## O que o cliente faz

1. Duplo-clique no `ConectividadeCanada-Setup.exe` (pede elevação de admin —
   necessário para gravar em `C:\sga` e no registro do Chrome/Edge).
2. Avança o assistente. Ao terminar, ele **abre o `chrome://extensions`** e a
   tela final mostra o passo da extensão.
3. **Único passo manual** (limitação de segurança do Chrome): em
   `chrome://extensions` → ativar **Modo do desenvolvedor** → **Carregar sem
   compactação** → selecionar `C:\sga\conectividade\extension`.
4. Fazer **login no Cronotacógrafo** (Inmetro) nesse Chrome.

## Por que ainda tem 1 passo manual na extensão?

O Chrome **bloqueia** instalar extensão de fora da Web Store automaticamente em
máquinas comuns (proteção contra malware). As formas de eliminar isso são:
- **Active Directory/GPO** (só em redes corporativas com domínio), ou
- **Chrome Web Store** (publicar a extensão — instala/atualiza sozinho).

Para a fase de testes, o passo manual (carregar a pasta uma vez) é o mais
simples e funciona em qualquer máquina. Quando quiser eliminar de vez, o caminho
é publicar na Web Store (não listada).

## Desinstalar

O Setup registra o programa em "Adicionar ou remover programas" do Windows.
Desinstalar remove o host do registro (Chrome/Edge) e a pasta da extensão.
A extensão em si deve ser removida pelo `chrome://extensions`.

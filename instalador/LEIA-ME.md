# Instalador da Conectividade Canadá

Automatiza a instalação da **extensão** + **native host** nas máquinas dos
clientes, para a fase de testes.

## Como gerar o pacote para levar ao cliente (faça na SUA máquina)

Você NÃO precisa levar a pasta do projeto para o cliente. Rode:

```
instalador\Gerar-Pacote-Instalacao.bat
```

Ele compila o `.exe`, monta uma pasta enxuta `instalador\dist\` (só com o
`ConectividadeHost.exe`, a pasta `extension\`, o `Instalar-Conectividade.bat` e
um `LEIA-ME.txt`) e gera o `ConectividadeCanada-Instalador.zip`.

**Leve só esse ZIP** para o cliente, descompacte e rode o `.bat` de dentro dele.
(O `.exe` empacotado é o que você compilou na sua máquina.)

## O que o instalador faz

`Instalar-Conectividade.bat` (duplo-clique):

1. Copia o `ConectividadeHost.exe` para `C:\sga\conectividade\`.
2. Copia os arquivos da extensão para `C:\sga\conectividade\extension\`.
3. Gera o manifesto do native host (`com.canada.conectividade.json`) já com o
   caminho certo do `.exe` e o **ID fixo da extensão**.
4. Registra o native host no **Chrome e no Edge** (no `HKCU`, sem exigir admin).

Depois disso, falta só **1 passo manual** (uma vez por máquina): carregar a
extensão em `chrome://extensions` → *Modo do desenvolvedor* → *Carregar sem
compactação* → selecionar `C:\sga\conectividade\extension`.

> Antes de distribuir, gere o `.exe`: rode `native-host\gerar-exe.bat` e copie o
> `ConectividadeHost.exe` para junto do instalador (ou deixe o projeto inteiro;
> o `.bat` procura o `.exe` em `..\native-host\...\publish\` também).

## Por que o ID da extensão é fixo

O `manifest.json` tem um campo **`key`** (chave pública). Com ele, o Chrome/Edge
derivam **sempre o mesmo ID** em qualquer máquina:

```
ihogejnbghlibacfddedfpledjjlehhj
```

Isso é o que permite o instalador registrar o native host corretamente **antes**
mesmo de a extensão ser carregada. A **chave privada** fica fora do git
(`.chaves/`), guardada pela Canadá — ela só é necessária se um dia empacotar um
`.crx` ou publicar na Web Store.

## Navegadores suportados

- **Google Chrome** — suportado (alvo principal).
- **Microsoft Edge** — suportado (é Chromium; o instalador registra o host no
  Edge também e o ID da extensão é o mesmo).
- **Brave / Opera / outros Chromium** — devem funcionar; registrar o host na
  chave de registro equivalente do navegador (mesmo formato).
- **Firefox** — NÃO suportado por este pacote (usa outro formato de manifesto e
  de native messaging; exigiria porta específica).

## Eliminar também o passo manual (opcional, requer política)

Para instalar a extensão **sem** o "carregar sem compactação", dá para usar a
política `ExtensionInstallForcelist` do Chrome/Edge apontando para o ID fixo —
mas isso exige empacotar a extensão (`.crx`) hospedado ou publicá-la. Fica como
evolução pós-teste (ver seção "Próximos passos" no README do projeto).

## Desinstalar

- Remover as chaves de registro:
  - `HKCU\Software\Google\Chrome\NativeMessagingHosts\com.canada.conectividade`
  - `HKCU\Software\Microsoft\Edge\NativeMessagingHosts\com.canada.conectividade`
- Remover a extensão em `chrome://extensions`.
- Apagar a pasta `C:\sga\conectividade\`.

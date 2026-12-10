/**
 * background.js — Service worker da extensão Conectividade Canadá.
 *
 * Papel: ponte entre o NATIVE HOST (programa C# que lê C:\sga\req e escreve
 * C:\sga\resp) e a PÁGINA do Cronotacógrafo (onde a consulta acontece de fato,
 * dentro da sessão já logada manualmente pelo usuário).
 *
 * Fluxo de uma consulta (Operação 6 — consulta de selagem por placa):
 *   1. Native host detecta ENVIO.xml em C:\sga\req, extrai a placa e manda
 *      aqui uma mensagem { tipo: "consultar_selagem", placa, chassi, renavam, id }.
 *   2. Aqui a gente encontra (ou abre) a aba do cronotacografo e delega ao
 *      content.js, que "dirige" a página pelas 3 etapas e devolve os dados.
 *   3. A gente repassa o resultado de volta pro native host, que monta o
 *      RETORNO.xml e grava em C:\sga\resp.
 *
 * IMPORTANTE: a extensão NÃO lê/escreve arquivos do disco (o Chrome não
 * permite). Quem faz isso é o native host. A extensão só sabe "consultar placa
 * e devolver dados".
 */

// Deve bater com o "name" no manifesto do native host (com.canada.conectividade.json).
const NATIVE_HOST_NAME = "com.canada.conectividade";
const BASE_URL = "https://cronotacografo.rbmlq.gov.br";
const URL_CONSULTA_SELAGEM = `${BASE_URL}/selagens/consultar`;

let porta = null; // conexão persistente com o native host

// Consultas em andamento, aguardando o content.js terminar as 3 etapas.
// chave = id do pedido (vindo do native host) -> { resolve }
const pendentes = new Map();

/**
 * Conecta no native host e mantém a conexão viva. Se cair, tenta reconectar.
 */
function conectarNativeHost() {
  if (porta) return porta;

  try {
    porta = chrome.runtime.connectNative(NATIVE_HOST_NAME);
    log("Conectado ao native host:", NATIVE_HOST_NAME);

    porta.onMessage.addListener(onMensagemDoHost);

    porta.onDisconnect.addListener(() => {
      const erro = chrome.runtime.lastError;
      log("Native host desconectou.", erro ? erro.message : "(sem erro)");
      porta = null;
      // Reconecta IMEDIATAMENTE e de forma SÍNCRONA (sem setTimeout!). No MV3,
      // um setTimeout no onDisconnect pode NUNCA executar se o worker hibernar
      // logo após a desconexão (o timer morre com o worker) — era isso que
      // fazia "não voltar" depois da consulta. Reconectar já aqui garante que
      // a porta é reaberta dentro do mesmo evento, mantendo o worker vivo.
      conectarNativeHost();
    });
  } catch (e) {
    log("Falha ao conectar no native host:", e.message);
    porta = null;
    setTimeout(conectarNativeHost, 2000);
  }

  return porta;
}

/**
 * Recebe os pedidos vindos do native host.
 */
async function onMensagemDoHost(msg) {
  if (!msg || !msg.tipo) return;

  // Resposta do keepalive: só confirma que a ponte está viva. Silencioso
  // (chega a cada 20s; não polui o log).
  if (msg.tipo === "keepalive_ack") return;

  log("Mensagem do host:", msg);

  if (msg.tipo === "consultar_selagem") {
    const resultado = await consultarSelagem(msg);
    // Devolve pro host casar com o id do pedido e montar o RETORNO.xml.
    // (resultado traz status, dados?, message e naoEncontrado)
    responderHost({ tipo: "resultado_selagem", id: msg.id, ...resultado });
    return;
  }

  if (msg.tipo === "informar_selagem") {
    const resultado = await informarSelagem(msg);
    responderHost({ tipo: "resultado_informar", id: msg.id, ...resultado });
    return;
  }

  if (msg.tipo === "informar_ensaio") {
    const resultado = await informarEnsaio(msg);
    responderHost({ tipo: "resultado_informar_ensaio", id: msg.id, ...resultado });
    return;
  }

  if (msg.tipo === "progresso_lote") {
    atualizarProgressoLote(msg);
    return;
  }

  if (msg.tipo === "ping") {
    responderHost({ tipo: "pong" });
    return;
  }
}

/**
 * Orquestra a operação 3 (informar selagem). Igual à consulta, atravessa
 * recarregamentos de página; a resposta volta via runtime.sendMessage do
 * informar.js com o id da operação.
 */
async function informarSelagem(pedido) {
  try {
    const aba = await garantirAbaCronotacografo();

    const resultado = await new Promise((resolve, reject) => {
      const idConsulta = `i-${Date.now()}-${Math.random().toString(36).slice(2)}`;

      // Informar selagem pode demorar (3 AJAX encadeados + preenchimento).
      const timeout = setTimeout(() => {
        pendentes.delete(idConsulta);
        reject(new Error("Tempo esgotado ao informar a selagem."));
      }, 115000);

      pendentes.set(idConsulta, { resolve, timeout });

      // Dispara-e-segue: a resposta vem por runtime.sendMessage (idConsulta);
      // uma rejeição do sendMessage (navegação da aba) NÃO deve matar esta
      // Promise — quem trata falha real é o timeout acima.
      enviarParaContentScript(aba.id, {
        acao: "informar_selagem",
        idConsulta,
        veiculo: pedido.veiculo,
        equipamento: pedido.equipamento,
        selagem: pedido.selagem
      });
    });

    return resultado;
  } catch (e) {
    log("Erro ao informar selagem:", e.message);
    return { status: false, message: `Erro ao informar selagem: ${e.message}` };
  }
}

/**
 * Orquestra a operação 5 (informar ensaio). Mesma mecânica da Op.3: atravessa
 * o recarregamento da busca pelo protocolo; a resposta volta via
 * runtime.sendMessage do informar_ensaio.js com o id da operação.
 */
async function informarEnsaio(pedido) {
  try {
    const aba = await garantirAbaCronotacografo();

    const resultado = await new Promise((resolve, reject) => {
      const idConsulta = `e-${Date.now()}-${Math.random().toString(36).slice(2)}`;

      const timeout = setTimeout(() => {
        pendentes.delete(idConsulta);
        reject(new Error("Tempo esgotado ao informar o ensaio."));
      }, 115000);

      pendentes.set(idConsulta, { resolve, timeout });

      // Dispara-e-segue: resposta por runtime.sendMessage (idConsulta); falha
      // real é tratada pelo timeout acima, não pela rejeição do sendMessage.
      enviarParaContentScript(aba.id, {
        acao: "informar_ensaio",
        idConsulta,
        url: pedido.url,
        selagem: pedido.selagem,
        ensaio: pedido.ensaio,
        veiculo: pedido.veiculo
      });
    });

    return resultado;
  } catch (e) {
    log("Erro ao informar ensaio:", e.message);
    return { status: false, message: `Erro ao informar ensaio: ${e.message}` };
  }
}

/**
 * Atualiza o indicador de progresso do lote: um badge no ícone da extensão e
 * um overlay flutuante nas abas do Cronotacógrafo.
 */
// Guarda o último progresso conhecido do lote, para reexibir o overlay quando
// a página recarrega durante o lote (cada consulta recarrega a aba).
let ultimoProgressoLote = null;

async function atualizarProgressoLote(msg) {
  const { atual, total, placa, concluido } = msg;

  ultimoProgressoLote = concluido ? null : { atual, total, placa };

  // 1) Badge no ícone da extensão (visível mesmo fora da aba do site).
  try {
    if (concluido) {
      await chrome.action.setBadgeText({ text: "" });
    } else {
      await chrome.action.setBadgeBackgroundColor({ color: "#2d7" });
      await chrome.action.setBadgeText({ text: `${atual}` });
    }
  } catch (e) {
    log("Falha ao atualizar badge:", e.message);
  }

  // 2) Repassa o progresso para a(s) aba(s) do Cronotacógrafo, para o OVERLAY
  //    mostrar "Consultando lote … 14/36" + barra, e não piscar "Concluído" a
  //    cada placa. Quando concluido=true, manda esconder o overlay do lote.
  try {
    const abas = await chrome.tabs.query({ url: `${BASE_URL}/*` });
    for (const aba of abas) {
      chrome.tabs.sendMessage(aba.id, {
        acao: "lote_progresso",
        atual, total, placa, concluido: !!concluido, erro: msg.erro || ""
      }).catch(() => { /* aba sem content script ainda; ignora */ });
    }
  } catch (e) {
    log("Falha ao repassar progresso do lote à aba:", e.message);
  }

  // O progresso detalhado também aparece no POPUP da extensão (janelinha do
  // ícone), que consulta `ultimoProgressoLote` via __pedir_progresso_lote.
}

/**
 * Orquestra a consulta de uma placa: garante uma aba no cronotacografo e pede
 * ao content.js pra executar as 3 etapas. Em caso de erro (ex.: sessão não
 * logada, captcha), devolve STATUS=false com a mensagem.
 */
async function consultarSelagem(pedido) {
  try {
    const t0 = Date.now();
    log(`[tempo] consultarSelagem início`);
    const aba = await garantirAbaCronotacografo();
    log(`[tempo] aba pronta em ${Date.now() - t0}ms (abaId=${aba.id}, url=${aba.url || "?"})`);

    // A consulta atravessa recarregamentos de página (3 etapas). Por isso a
    // resposta NÃO volta pelo retorno do sendMessage, e sim por um
    // runtime.sendMessage posterior do content.js (com o id da consulta).
    // Montamos uma Promise que o ouvinte de mensagens resolve quando chegar.
    const resultado = await new Promise((resolve, reject) => {
      const idConsulta = `c-${Date.now()}-${Math.random().toString(36).slice(2)}`;

      // 70s: um pouco abaixo dos 75s que o host espera por placa, para que a
      // extensão responda (com erro) ANTES de o host desistir — assim, num
      // lote, a placa vira StatusConsulta=False e a consulta segue para a
      // próxima em vez de o host estourar o tempo sozinho.
      const timeout = setTimeout(() => {
        pendentes.delete(idConsulta);
        reject(new Error("Tempo esgotado aguardando a resposta da consulta."));
      }, 70000);

      pendentes.set(idConsulta, { resolve, timeout });

      // Dispara-e-segue: a resposta vem por runtime.sendMessage (idConsulta).
      // Uma rejeição do sendMessage (a aba navega para a página de busca e
      // fecha o canal) é ESPERADA e NÃO deve matar esta Promise — era isso que
      // fazia a consulta na aba reusada falhar. Falha real cai no timeout.
      enviarParaContentScript(aba.id, {
        acao: "consultar_selagem",
        idConsulta,
        placa: (pedido.placa || "").trim(),
        chassi: (pedido.chassi || "").trim(),
        renavam: (pedido.renavam || "").trim()
      });
    });

    return resultado; // { status, dados?, message }
  } catch (e) {
    log("Erro na consulta:", e.message);
    return {
      status: false,
      message: `Erro ao consultar no navegador: ${e.message}`
    };
  }
}

/**
 * Encontra uma aba já aberta no cronotacografo (pra reusar a sessão logada) ou
 * abre uma nova na página de consulta de selagem.
 */
async function garantirAbaCronotacografo() {
  const abas = await chrome.tabs.query({ url: `${BASE_URL}/*` });

  if (abas.length > 0) {
    // Reusa a primeira aba logada do cliente — e a traz pra frente para o
    // cliente ver o que está acontecendo (overlay "Consultando…").
    log(`[tempo] reusando aba existente (${abas.length} aberta(s))`);
    await trazerParaFrente(abas[0]);
    return abas[0];
  }

  // Nenhuma aba aberta — abre a página de consulta (ATIVA, já visível).
  // (Se a sessão não estiver logada, o site redireciona pro login; o
  // content.js detecta isso e devolve STATUS=false pedindo login manual.)
  log(`[tempo] NENHUMA aba aberta — abrindo nova (vai esperar carregar)`);
  const tAbrir = Date.now();
  const nova = await chrome.tabs.create({
    url: URL_CONSULTA_SELAGEM,
    active: true
  });
  await trazerParaFrente(nova);

  // Espera a aba terminar de carregar.
  await esperarAbaCarregar(nova.id);
  log(`[tempo] aba nova carregou em ${Date.now() - tAbrir}ms`);
  return nova;
}

/**
 * Traz o Chrome para frente e foca a aba do Cronotacógrafo, para o cliente ver
 * o overlay quando dispara a operação pelo SGA. É best-effort: o Windows pode
 * restringir trazer a janela à força (às vezes só pisca na barra de tarefas).
 */
async function trazerParaFrente(aba) {
  try {
    if (aba.id != null) {
      await chrome.tabs.update(aba.id, { active: true });
    }
    if (aba.windowId != null) {
      // focused:true foca a janela; drawAttention como reforço se o SO não
      // trouxer 100% pra frente (pisca na barra de tarefas).
      await chrome.windows.update(aba.windowId, { focused: true, drawAttention: true });
    }
  } catch (e) {
    log("Falha ao trazer o Chrome para frente:", e.message);
  }
}

function esperarAbaCarregar(tabId) {
  return new Promise((resolve) => {
    function ouvinte(id, info) {
      if (id === tabId && info.status === "complete") {
        chrome.tabs.onUpdated.removeListener(ouvinte);
        resolve();
      }
    }
    chrome.tabs.onUpdated.addListener(ouvinte);
  });
}

/**
 * DISPARA a mensagem pro content.js daquela aba. É só um "gatilho": a RESPOSTA
 * real NÃO volta pelo retorno do sendMessage, e sim por um runtime.sendMessage
 * posterior do content.js (com o idConsulta), porque o fluxo atravessa
 * recarregamentos de página (busca → resultados → detalhes).
 *
 * Em TODAS as abas que interessam (cronotacografo.rbmlq.gov.br/*) o content.js
 * JÁ está injetado pelo manifest (content_scripts, document_idle). Portanto NÃO
 * reinjetamos: a reinjeção manual criava um 2º contexto/listener e, pior,
 * acontecia bem no momento em que o content.js inicia a navegação para a página
 * de busca — a navegação fecha o canal do sendMessage, o erro era confundido
 * com "content script ausente", e o fluxo travava em "Injetando content.js"
 * sem nunca resolver a consulta (bug "só funciona recarregando a extensão").
 *
 * Então: disparamos o sendMessage e IGNORAMOS a rejeição. Se o content.js
 * realmente não responder, quem trata é o TIMEOUT da Promise da consulta
 * (pendentes), não este disparo.
 */
function enviarParaContentScript(tabId, mensagem) {
  // Dispara e SEGUE. Não aguardamos (await) nem reinjetamos: em
  // cronotacografo.rbmlq.gov.br/* o content.js já está presente (manifest), e
  // ao receber a ação ele normalmente NAVEGA (location.href) para a página de
  // busca — a navegação fecha o canal e o sendMessage rejeita com "message
  // channel closed". Isso é ESPERADO e benigno. Reinjetar aqui (como se fazia)
  // criava um 2º contexto na página em transição e quebrava o reuso da aba
  // ("precisa fechar a página pra funcionar"). A resposta real da consulta vem
  // sempre por runtime.sendMessage (idConsulta); falhas reais caem no timeout.
  chrome.tabs.sendMessage(tabId, mensagem).catch((e) => {
    log("sendMessage não retornou (provável navegação da aba) — seguindo:", e.message);
  });
}

// Responde ao popup com o status da conexão com o native host.
chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
  if (msg && msg.__popup === "status_host") {
    sendResponse({ conectado: !!porta });
    return true;
  }
  // content.js pergunta, ao carregar, se há um lote em andamento (para
  // reexibir o overlay após o recarregamento de página).
  if (msg && msg.__pedir_progresso_lote) {
    sendResponse({ progresso: ultimoProgressoLote });
    return true;
  }
});

// Recebe o resultado final que o content.js envia após percorrer as 3 etapas.
chrome.runtime.onMessage.addListener((msg) => {
  if (msg && msg.__conectividade_resultado && msg.idConsulta) {
    const pend = pendentes.get(msg.idConsulta);
    if (pend) {
      clearTimeout(pend.timeout);
      pendentes.delete(msg.idConsulta);
      pend.resolve({
        status: !!msg.status,
        dados: msg.dados,
        message: msg.message || "",
        naoEncontrado: !!msg.naoEncontrado,
        naoLogado: !!msg.naoLogado,
        protocolo: msg.protocolo || "",
        situacao: msg.situacao || ""
      });
    }
  }
});

function responderHost(obj) {
  if (!porta) {
    log("Sem conexão com o host; não foi possível responder:", obj);
    return;
  }
  porta.postMessage(obj);
}

function log(...args) {
  console.log("[Conectividade]", ...args);
}

// ---- Keep-alive do service worker (Manifest V3) -------------------------
// No MV3 o Chrome MATA o service worker após ~30s de inatividade. Quando isso
// acontece, a conexão com o native host cai e o host pode encerrar — aí, depois
// de um tempo parado, o SGA grava um req e ninguém responde ("trava").
// Para evitar: um alarme a cada 25s reacorda o service worker, garante que a
// conexão nativa existe e manda um "keepalive" ao host (que ele ignora). Isso
// mantém a ponte viva mesmo sem o cliente usar.
const KEEPALIVE_ALARM = "conectividade-keepalive";

function keepAlive() {
  // Garante a conexão (reconecta se tiver caído). Manter a conexão nativa
  // aberta é o que segura o service worker vivo no MV3.
  const p = conectarNativeHost();
  try {
    if (p) p.postMessage({ tipo: "keepalive" });
  } catch (e) {
    // Se falhar o postMessage, a porta está morta. NÃO forçar reconexão se há
    // uma operação em andamento (reconectar criaria um 2º host e deixaria o
    // host que está processando órfão). Fora de operação, reconecta.
    log("Keepalive falhou:", e.message);
    if (!pendentes || pendentes.size === 0) {
      porta = null;
      conectarNativeHost();
    }
  }
}

// =========================================================================
// MANTER O SERVICE WORKER VIVO NO MV3 — abordagem em CAMADAS.
//
// Fato (confirmado na pratica): no MV3 o Chrome mata o worker apos ~30s SEM
// EVENTO. setInterval/setTimeout NAO contam como evento e morrem junto com o
// worker — por isso o ping sozinho nao segurava e o host caia a cada ~20-30s
// ("Stream da extensao fechado" no host.log).
//
// O que REALMENTE reacorda um worker morto e um EVENTO (chrome.alarms). E o
// que o mantem vivo continuamente e RECEBER mensagens pela porta nativa.
// Combinamos:
//   (a) 3 alarmes escalonados (cada ~1 min, defasados ~20s) -> na pratica um
//       dispara a cada ~20s, reacordando o worker antes dos 30s. (O minimo
//       confiavel de um alarme e ~1 min; escalonar 3 da resolucao de 20s.)
//   (b) a cada alarme, mandamos keepalive -> o host responde keepalive_ack ->
//       a mensagem RECEBIDA conta como evento e renova o ciclo de vida.
// =========================================================================
try {
  chrome.alarms.create("cc-ka-0", { periodInMinutes: 1 });
  chrome.alarms.create("cc-ka-1", { delayInMinutes: 0.34, periodInMinutes: 1 });
  chrome.alarms.create("cc-ka-2", { delayInMinutes: 0.67, periodInMinutes: 1 });
  chrome.alarms.onAlarm.addListener((a) => {
    if (a.name && a.name.indexOf("cc-ka-") === 0) keepAlive();
  });
} catch (e) {
  log("Falha ao criar alarmes de keep-alive:", e.message);
}

// Reforço enquanto o worker ESTÁ vivo (não ressuscita, mas ajuda a não dormir
// nos primeiros segundos após um evento).
setInterval(keepAlive, 20000);

// Conecta assim que o service worker sobe (em QUALQUER evento que o acorde).
conectarNativeHost();

// Reconecta nos eventos de ciclo de vida da extensão.
chrome.runtime.onStartup.addListener(conectarNativeHost);
chrome.runtime.onInstalled.addListener(conectarNativeHost);

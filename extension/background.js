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
const URL_INFORMAR_SELAGEM = `${BASE_URL}/selagens/informar`;
const URL_ENSAIO_PADRAO = `${BASE_URL}/ensaios/informar`;
const URL_CONSULTA_VEICULO = `${BASE_URL}/veiculos/consultar`;

// Trazer o Chrome/aba para frente ao iniciar uma operação?
//  false (padrão) = a consulta roda EM SEGUNDO PLANO na aba do cronotacógrafo,
//                   sem roubar o foco — você pode deixar consultando numa guia
//                   e continuar usando outra/outro programa.
//  true           = foca a aba e traz a janela para frente (mostra o overlay
//                   "Consultando…" — comportamento antigo).
// Observação: quando NÃO há aba do cronotacógrafo aberta, abrimos uma nova.
// Nesse caso de 1ª abertura ela pode aparecer (o Chrome costuma focar aba nova);
// mas, reusando uma aba já aberta (o caso normal), nunca roubamos o foco.
const TRAZER_PARA_FRENTE = true;

let porta = null; // conexão persistente com o native host

// Consultas em andamento, aguardando o content.js terminar as 3 etapas.
// chave = id do pedido (vindo do native host) -> { resolve }
const pendentes = new Map();

// Aba onde a operação atual está rodando (id da aba do cronotacógrafo que o
// background navegou). Usado para direcionar o progresso do LOTE SOMENTE a essa
// aba — sem isto, o progresso era enviado para TODAS as abas do crono e o
// overlay cobria abas que o cliente poderia estar usando.
let abaOperacaoAtual = null;

// Tarefa pendente POR ABA: o que o content.js deve fazer assim que carregar na
// página certa. O background NAVEGA a aba (chrome.tabs.update) e deixa aqui a
// instrução; quando o content.js carrega, ele PERGUNTA (__pedir_tarefa) e
// recebe isto. Isso torna a aba REUSADA tão confiável quanto a aba nova: não
// dependemos de um sendMessage chegar numa página que está prestes a navegar,
// nem de sessionStorage residual. chave = tabId -> { acao, ...dados }.
const tarefaPorAba = new Map();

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
    log(`[host] consulta ${msg.id} concluída; porta ${porta ? "VIVA" : "NULA"}, aguardando próximo req`);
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

  if (msg.tipo === "consultar_veiculo_documento") {
    const resultado = await consultarVeiculoDocumento(msg);
    responderHost({ tipo: "resultado_veiculo_documento", id: msg.id, ...resultado });
    log(`[host] consulta por documento ${msg.id} concluída; porta ${porta ? "VIVA" : "NULA"}`);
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
    const idConsulta = `i-${Date.now()}-${Math.random().toString(36).slice(2)}`;

    // Informar selagem pode demorar (3 AJAX encadeados + preenchimento).
    const promessa = new Promise((resolve, reject) => {
      const timeout = setTimeout(() => {
        pendentes.delete(idConsulta);
        reject(new Error("Tempo esgotado ao informar a selagem."));
      }, 115000);
      pendentes.set(idConsulta, { resolve, timeout });
    });

    await prepararAbaParaTarefa(URL_INFORMAR_SELAGEM, {
      acao: "informar_selagem",
      idConsulta,
      veiculo: pedido.veiculo,
      equipamento: pedido.equipamento,
      selagem: pedido.selagem
    });

    return await promessa;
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
    const idConsulta = `e-${Date.now()}-${Math.random().toString(36).slice(2)}`;

    const promessa = new Promise((resolve, reject) => {
      const timeout = setTimeout(() => {
        pendentes.delete(idConsulta);
        reject(new Error("Tempo esgotado ao informar o ensaio."));
      }, 115000);
      pendentes.set(idConsulta, { resolve, timeout });
    });

    // A URL alvo do ensaio pode vir no pedido (link específico); senão, o
    // padrão. O content.js (informar_ensaio.js) também aceita a mesma url.
    const urlEnsaio = (pedido.url && /^https?:\/\//.test(pedido.url)) ? pedido.url : URL_ENSAIO_PADRAO;

    await prepararAbaParaTarefa(urlEnsaio, {
      acao: "informar_ensaio",
      idConsulta,
      url: pedido.url,
      selagem: pedido.selagem,
      ensaio: pedido.ensaio,
      veiculo: pedido.veiculo
    });

    return await promessa;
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

  // 2) Repassa o progresso SOMENTE para a aba onde a operação está rodando
  //    (abaOperacaoAtual), para o OVERLAY mostrar "Consultando lote … 14/36" +
  //    barra e não piscar "Concluído" a cada placa. ANTES isto era enviado para
  //    TODAS as abas do crono (tabs.query + loop), então o overlay cobria abas
  //    que o cliente poderia estar usando — agora vai só para a aba certa.
  if (abaOperacaoAtual != null) {
    chrome.tabs.sendMessage(abaOperacaoAtual, {
      acao: "lote_progresso",
      atual, total, placa, concluido: !!concluido, erro: msg.erro || ""
    }).catch(() => { /* aba fechada / sem content script; ignora */ });
  }

  // Lote terminou: não há mais aba de operação ativa.
  if (concluido) abaOperacaoAtual = null;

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
    const idConsulta = `c-${Date.now()}-${Math.random().toString(36).slice(2)}`;

    // Registra a Promise ANTES de preparar a aba: a resposta chega por
    // runtime.sendMessage (idConsulta) quando o content.js termina as 3 etapas.
    const promessa = new Promise((resolve, reject) => {
      // 70s: um pouco abaixo dos 75s que o host espera por placa.
      const timeout = setTimeout(() => {
        pendentes.delete(idConsulta);
        reject(new Error("Tempo esgotado aguardando a resposta da consulta."));
      }, 70000);
      pendentes.set(idConsulta, { resolve, timeout });
    });

    // O background NAVEGA a aba (reusada ou nova) para a página de consulta e
    // espera carregar; o content.js pega a tarefa ao carregar (via __pedir_tarefa)
    // e executa. Antes, a aba reusada recebia um sendMessage numa página
    // residual e, nessa máquina do cliente, não assumia — por isso "só funciona
    // fechando a aba" (o que forçava o caminho de aba nova).
    const aba = await prepararAbaParaTarefa(URL_CONSULTA_SELAGEM, {
      acao: "consultar_selagem",
      idConsulta,
      placa: (pedido.placa || "").trim(),
      chassi: (pedido.chassi || "").trim(),
      renavam: (pedido.renavam || "").trim()
    });
    log(`[tempo] aba pronta em ${Date.now() - t0}ms (abaId=${aba.id}, url=${aba.url || "?"})`);

    return await promessa; // { status, dados?, message }
  } catch (e) {
    log("Erro na consulta:", e.message);
    return {
      status: false,
      message: `Erro ao consultar no navegador: ${e.message}`
    };
  }
}

/**
 * Operação 17: consulta os veículos (placas) de um proprietário pelo CNPJ/CPF,
 * na tela /veiculos/consultar do Inmetro. Mesma mecânica das outras operações:
 * registra a Promise do idConsulta, prepara a aba na URL alvo e o content.js
 * (veiculos.js) pega a tarefa, preenche o documento, busca e devolve a lista de
 * veículos por runtime.sendMessage.
 */
async function consultarVeiculoDocumento(pedido) {
  try {
    const idConsulta = `v-${Date.now()}-${Math.random().toString(36).slice(2)}`;

    const promessa = new Promise((resolve, reject) => {
      // Pode percorrer MUITAS páginas (ex.: 218 veículos = 11 páginas), então
      // damos um tempo generoso. Fica abaixo do timeout do host (175s).
      const timeout = setTimeout(() => {
        pendentes.delete(idConsulta);
        reject(new Error("Tempo esgotado aguardando a consulta de veículos por documento."));
      }, 170000);
      pendentes.set(idConsulta, { resolve, timeout });
    });

    const urlAlvo = (pedido.url && /^https?:\/\//.test(pedido.url)) ? pedido.url : URL_CONSULTA_VEICULO;
    await prepararAbaParaTarefa(urlAlvo, {
      acao: "consultar_veiculo_documento",
      idConsulta,
      documento: (pedido.documento || "").trim()
    });

    return await promessa;
  } catch (e) {
    log("Erro na consulta por documento:", e.message);
    return { status: false, message: `Erro ao consultar veículos: ${e.message}` };
  }
}

/**
 * Garante que EXISTE uma aba do cronotacografo (reusando a já aberta, logada,
 * ou abrindo uma). NÃO espera carregar nem fixa a URL final: quem navega para a
 * página da operação e espera o load é o prepararAbaParaTarefa (chamador). Para
 * aba nova, abrimos direto na URL de consulta só para já estar no domínio.
 */
async function garantirAbaCronotacografo() {
  const abas = await chrome.tabs.query({ url: `${BASE_URL}/*` });

  if (abas.length > 0) {
    log(`[tempo] reusando aba existente (${abas.length} aberta(s))`);
    return abas[0];
  }

  // Nenhuma aba aberta — abre uma no domínio (o prepararAbaParaTarefa depois
  // navega para a URL da operação e espera carregar). Se a sessão não estiver
  // logada, o site redireciona pro login e o content.js devolve STATUS=false.
  log(`[tempo] NENHUMA aba aberta — abrindo nova (active=${TRAZER_PARA_FRENTE})`);
  const nova = await chrome.tabs.create({ url: URL_CONSULTA_SELAGEM, active: TRAZER_PARA_FRENTE });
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

function esperarAbaCarregar(tabId, timeoutMs = 30000) {
  return new Promise((resolve) => {
    let pronto = false;
    const finalizar = () => {
      if (pronto) return;
      pronto = true;
      chrome.tabs.onUpdated.removeListener(ouvinte);
      clearTimeout(t);
      resolve();
    };
    function ouvinte(id, info) {
      if (id === tabId && info.status === "complete") finalizar();
    }
    chrome.tabs.onUpdated.addListener(ouvinte);
    // NÃO checamos o status atual logo de cara de propósito: esta função é
    // chamada SEMPRE logo após um chrome.tabs.update (que acabou de iniciar uma
    // navegação), então um 'complete' imediato seria o da PÁGINA VELHA. Confiamos
    // no próximo evento 'complete' do onUpdated. O timeout é a rede de segurança
    // caso o evento não venha.
    const t = setTimeout(finalizar, timeoutMs);
  });
}

/**
 * Garante uma aba do Cronotacógrafo CARREGADA na URL alvo e registra a TAREFA
 * que o content.js deve executar assim que carregar (ele pergunta via
 * __pedir_tarefa). Serve igual para aba REUSADA e aba NOVA — o background é
 * quem navega (chrome.tabs.update), então não dependemos de o content.js
 * conseguir navegar a partir de uma página residual.
 *
 * urlAlvo: página onde a operação começa (busca/consulta).
 * tarefa:  { acao, ... } entregue ao content.js quando ele pedir.
 */
async function prepararAbaParaTarefa(urlAlvo, tarefa) {
  const aba = await garantirAbaCronotacografo();

  // Guarda qual aba é a da operação atual (para direcionar o progresso do lote
  // só a ela — ver atualizarProgressoLote).
  abaOperacaoAtual = aba.id;

  // Registra a tarefa ANTES de navegar, para já estar disponível quando o
  // content.js carregar e perguntar.
  tarefaPorAba.set(aba.id, tarefa);

  // Decide se traz o Chrome para frente AGORA. No LOTE, focar a cada placa fica
  // irritante (a janela "pula" para frente dezenas de vezes). Então: num lote,
  // só focamos na PRIMEIRA placa; nas demais, não. Fora de lote (consulta
  // única), sempre foca. O host envia o progresso do lote ANTES de cada
  // consulta, então ultimoProgressoLote já reflete a placa atual aqui.
  const emLote = ultimoProgressoLote != null;
  const primeiraDoLote = emLote && ultimoProgressoLote.atual <= 1;
  const focarAgora = TRAZER_PARA_FRENTE && (!emLote || primeiraDoLote);

  // Navega a aba para a URL alvo (o background faz a navegação — robusto).
  // Mesmo que a aba já esteja em cronotacografo, forçamos a ida à página de
  // início da operação, garantindo um content.js "fresco" e no estado certo.
  log(`[tarefa] registrada p/ aba ${aba.id} (${tarefa.acao}); navegando para ${urlAlvo}`);
  try {
    // active: só ativa a aba quando vamos focar agora. Em segundo plano (ou nas
    // placas seguintes do lote), navegamos SEM ativar — o usuário segue onde está.
    await chrome.tabs.update(aba.id, { url: urlAlvo, active: focarAgora });
  } catch (e) {
    log("Falha ao navegar a aba para a URL alvo:", e.message);
  }
  await esperarAbaCarregar(aba.id);
  // Re-consulta a aba para logar a URL REAL pós-navegação (o objeto antigo
  // tinha a URL anterior).
  try {
    const atual = await chrome.tabs.get(aba.id);
    log(`[tarefa] aba ${aba.id} carregou em ${atual.url}`);
  } catch (_) { /* ignore */ }
  if (focarAgora) await trazerParaFrente(aba);
  return aba;
}

// (A antiga enviarParaContentScript foi removida: as operações agora navegam a
//  aba via prepararAbaParaTarefa e o content.js puxa a tarefa por __pedir_tarefa,
//  em vez de receber um sendMessage numa página em transição.)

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

  // informar.js / informar_ensaio.js pedem para ENVIAR o formulário com
  // AUTO-CONFIRMAÇÃO do confirm() nativo. O site do Inmetro mostra um
  // window.confirm("...") no submit; no modo automático isso TRAVA o envio
  // esperando um clique humano em "OK". Um content script NÃO consegue
  // sobrescrever window.confirm da página (mundo isolado), então injetamos no
  // MUNDO PRINCIPAL (world:"MAIN") uma função que: sobrescreve confirm para
  // retornar true (só durante o submit), dá o submit, e restaura o confirm
  // original logo depois. Assim NÃO suprimimos confirm em nenhum outro momento.
  if (msg && msg.__enviar_com_auto_confirm) {
    const tabId = _sender && _sender.tab && _sender.tab.id;
    const seletorSubmit = msg.seletorSubmit || 'form#SelagemInformarForm input[type="submit"]';
    if (tabId == null) { sendResponse({ ok: false }); return true; }
    chrome.scripting.executeScript({
      target: { tabId },
      world: "MAIN",
      func: (sel) => {
        const originalConfirm = window.confirm;
        const originalBeforeUnload = window.onbeforeunload;
        // Auto-aceita o confirm e neutraliza o beforeunload SÓ durante o submit.
        window.confirm = () => true;
        try { window.onbeforeunload = null; } catch (_) {}
        try {
          const btn = document.querySelector(sel);
          if (btn) btn.click();
          // Se o seletor específico não achou o botão, NÃO submetemos um form
          // genérico (poderia enviar a coisa errada). O content script tem um
          // fallback próprio (clique direto) nesse caso.
        } finally {
          // Restaura em seguida. O confirm do submit é síncrono, então já
          // ocorreu antes desta linha; restaurar aqui é seguro.
          setTimeout(() => {
            try { window.confirm = originalConfirm; } catch (_) {}
            try { window.onbeforeunload = originalBeforeUnload; } catch (_) {}
          }, 1500);
        }
      },
      args: [seletorSubmit]
    }).then(() => sendResponse({ ok: true }))
      .catch((e) => { log("Falha ao enviar com auto-confirm:", e.message); sendResponse({ ok: false }); });
    return true; // resposta assíncrona
  }

  // content.js/informar*.js perguntam, ao carregar na página alvo, se há uma
  // tarefa pendente para ESTA aba (consulta/informar/ensaio que o background
  // acabou de navegar). Entregamos e REMOVEMOS (consumo único) para a tarefa
  // não ser reexecutada nos recarregamentos das etapas seguintes.
  if (msg && msg.__pedir_tarefa) {
    // Três content scripts rodam na mesma página (content/informar/
    // informar_ensaio) e TODOS perguntam. Só entregamos (e removemos) a tarefa
    // ao script cuja ação CASA com a tarefa pendente — assim o consumo único
    // não "rouba" a tarefa do script errado. msg.aceita = lista de ações que
    // o solicitante sabe tratar.
    const tabId = _sender && _sender.tab && _sender.tab.id;
    const tarefa = tabId != null ? tarefaPorAba.get(tabId) : null;
    const aceita = Array.isArray(msg.aceita) ? msg.aceita : [];
    if (tarefa && aceita.includes(tarefa.acao)) {
      tarefaPorAba.delete(tabId);
      log(`[tarefa] ENTREGUE p/ aba ${tabId} (${tarefa.acao}); aceita=${JSON.stringify(aceita)}`);
      sendResponse({ tarefa });
    } else {
      log(`[tarefa] pedido de aba ${tabId} sem tarefa p/ ele (tarefaPendente=${tarefa ? tarefa.acao : "nenhuma"}, aceita=${JSON.stringify(aceita)})`);
      sendResponse({ tarefa: null });
    }
    return true;
  }
});

// Recebe o resultado final que o content.js envia após percorrer as 3 etapas.
chrome.runtime.onMessage.addListener((msg) => {
  if (msg && msg.__conectividade_resultado && msg.idConsulta) {
    const pend = pendentes.get(msg.idConsulta);
    log(`[resultado] recebido idConsulta=${msg.idConsulta} status=${!!msg.status} (pendente ${pend ? "SIM" : "NAO"})`);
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
  try {
    porta.postMessage(obj);
    log(`[host] resposta enviada ao host: tipo=${obj.tipo} id=${obj.id || "-"} status=${obj.status}`);
  } catch (e) {
    log(`[host] FALHA ao responder o host (porta morta?): ${e.message}`);
    // Porta caiu bem na hora de responder. Reconecta para o próximo req.
    porta = null;
    conectarNativeHost();
  }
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

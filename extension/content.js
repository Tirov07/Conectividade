/**
 * content.js — roda DENTRO das páginas do cronotacografo.rbmlq.gov.br.
 *
 * É o equivalente ao que o Selenium fazia, só que "por dentro" da página, na
 * sessão já logada pelo usuário. Executa as 3 etapas da consulta de selagem:
 *
 *   Etapa 1 (/selagens/consultar) — preenche a placa e clica em "Buscar".
 *   Etapa 2 (lista de resultados)  — lê a tabela, pega a 1ª linha (mais
 *                                    recente) e abre o link "ver".
 *   Etapa 3 (ver_selagem_antecipada / ver) — extrai TODOS os dados (veículo,
 *                                    cronotacógrafo, selagem, ensaio,
 *                                    resultado, GRU).
 *
 * Como o site é CakePHP clássico (form POST → página recarrega), cada etapa é
 * uma página nova. Para atravessar as etapas sem perder o controle, o content
 * script guarda o "estado da consulta" em sessionStorage e retoma a etapa certa
 * a cada carga de página.
 *
 * Seletores confirmados a partir do HTML real das 3 telas (nov/2026).
 */

(() => {
  "use strict";

  const CHAVE_ESTADO = "__conectividade_consulta__";

  // Log de diagnóstico: manda para o service worker (aparece no Console dele,
  // junto com os logs [Conectividade]). Best-effort.
  function ccLog(texto) {
    try { chrome.runtime.sendMessage({ __cc_log: `content.js: ${texto}` }); } catch (_) {}
  }

  // ---- Utilidades de leitura do DOM --------------------------------------

  /** Retorna o texto de um .fakeinput pelo texto do <label> que o precede. */
  function valorPorLabel(raiz, textoLabel) {
    const labels = (raiz || document).querySelectorAll("label");
    for (const label of labels) {
      if (norm(label.textContent) === norm(textoLabel)) {
        // O valor fica no .fakeinput irmão logo após o label.
        const campo = label.nextElementSibling;
        if (campo && campo.classList.contains("fakeinput")) {
          return limpar(campo.textContent);
        }
        // Às vezes está dentro do mesmo container.
        const pai = label.parentElement;
        const fake = pai && pai.querySelector(".fakeinput");
        if (fake) return limpar(fake.textContent);
      }
    }
    return "";
  }

  function norm(s) {
    return (s || "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .trim()
      .toLowerCase();
  }

  function limpar(s) {
    return (s || "").replace(/\s+/g, " ").trim();
  }

  // ---- Estado da consulta (persistido entre recarregamentos) --------------

  function salvarEstado(estado) {
    sessionStorage.setItem(CHAVE_ESTADO, JSON.stringify(estado));
  }

  function lerEstado() {
    try {
      return JSON.parse(sessionStorage.getItem(CHAVE_ESTADO));
    } catch {
      return null;
    }
  }

  function limparEstado() {
    sessionStorage.removeItem(CHAVE_ESTADO);
  }

  // ---- Detecção de login --------------------------------------------------

  /**
   * Se não houver sessão logada, o site mostra a tela de login.
   * Usa a detecção central (CC.estaLogado), que trata tela de login /
   * captcha / sessão expirada de forma robusta. Fallback local só por garantia.
   */
  function estaLogado() {
    if (window.CC && typeof window.CC.estaLogado === "function") {
      return window.CC.estaLogado();
    }
    // Fallback (não deveria ser usado): prova positiva de sessão.
    return !!document.querySelector('a[href*="/usuarios/logout"]');
  }

  // ---- Etapa 1: busca -----------------------------------------------------

  function ehPaginaBusca() {
    return !!document.querySelector("#Gruveiculo_placa form, form#SelagemConsultarForm");
  }

  function preencherEbuscar(estado) {
    const campoPlaca = document.querySelector("#Gruveiculo_placa");
    const campoChassi = document.querySelector("#Gruveiculo_chassi");
    const campoRenavam = document.querySelector("#Gruveiculo_renavam");
    const form = document.querySelector("form#SelagemConsultarForm");

    if (!campoPlaca || !form) {
      throw new Error("Formulário de consulta não encontrado na página.");
    }

    if (estado.placa) setInput(campoPlaca, estado.placa.toUpperCase());
    if (estado.chassi && campoChassi) setInput(campoChassi, estado.chassi.toUpperCase());
    if (estado.renavam && campoRenavam) setInput(campoRenavam, estado.renavam);

    // Marca que a próxima página será a lista de resultados.
    estado.etapa = "resultados";
    salvarEstado(estado);

    form.submit();
  }

  function setInput(el, valor) {
    el.value = valor;
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
  }

  // ---- Etapa 2: lista de resultados --------------------------------------

  function ehPaginaResultados() {
    return !!document.querySelector("table.table-list-resultados");
  }

  /**
   * Após submeter a busca, o site pode responder com um alerta
   * "Nenhum resultado encontrado." (div.alert) e SEM a tabela de resultados.
   * Retorna o texto literal do alerta (como o SGA espera no Message), ou null
   * se não houver esse alerta.
   */
  function textoAlertaSemResultado() {
    const alerta = document.querySelector(".alert .alert-heading, .alert-heading");
    if (!alerta) return null;

    const txt = limpar(alerta.textContent);
    // Só tratamos como "sem resultado" se a mensagem for a esperada.
    if (/nenhum resultado encontrado/i.test(txt)) {
      // O SGA espera o texto do .alert inteiro (inclui o "×" do botão fechar).
      const caixa = alerta.closest(".alert") || alerta;
      return (caixa.textContent || txt).replace(/\s+\n/g, "\n").trim();
    }
    return null;
  }

  /**
   * Lê a tabela de resultados. Retorna a lista de linhas e o link "ver" da
   * primeira (mais recente). Também captura dados que só existem na lista
   * (protocolo, selos) para completar o retorno.
   */
  function lerResultados() {
    const tabela = document.querySelector("table.table-list-resultados");
    if (!tabela) return { encontrou: false }; // defesa: sem tabela na página

    const linhas = [...tabela.querySelectorAll("tr")].filter(
      (tr) => tr.querySelectorAll("td").length > 0
    );

    if (linhas.length === 0) {
      return { encontrou: false };
    }

    // 1ª linha de dados = selagem mais recente.
    const tr = linhas[0];
    const tds = tr.querySelectorAll("td");

    // Colunas: PROTOCOLO, RENAVAM, PLACA, GRU Nº, MARCA/MODELO, Nº SÉRIE,
    // SELOS PLÁSTICOS, SELOS ADESIVOS, DATA, POSTO, SITUAÇÃO, AÇÕES
    const lista = {
      protocolo: limpar(tds[0]?.textContent),
      renavam: limpar(tds[1]?.textContent),
      placa: limpar(tds[2]?.textContent),
      numGru: limpar(tds[3]?.textContent),
      marcaModelo: limpar(tds[4]?.textContent),
      numSerie: limpar(tds[5]?.textContent),
      selosPlasticos: juntarSelos(tds[6]),
      selosAdesivos: juntarSelos(tds[7]),
      data: limpar(tds[8]?.textContent),
      posto: limpar(tds[9]?.textContent),
      situacao: limpar(tds[10]?.textContent)
    };

    // Link "ver" (abre a Etapa 3 com todos os detalhes).
    const linkVer = tr.querySelector('a[href*="/selagens/ver"]');

    return {
      encontrou: true,
      lista,
      urlVer: linkVer ? linkVer.href : null
    };
  }

  /** Concatena os selos (vêm separados por <br>) sem separador, como no XML. */
  function juntarSelos(td) {
    if (!td) return "";
    return [...td.childNodes]
      .map((n) => (n.textContent || "").trim())
      .filter(Boolean)
      .join("");
  }

  // ---- Etapa 3: detalhes --------------------------------------------------

  function ehPaginaDetalhes() {
    return location.pathname.includes("/selagens/ver");
  }

  /** Extrai todos os blocos de dados da página de detalhes. */
  function lerDetalhes() {
    const d = {};

    // Veículo
    d.renavam = valorPorLabel(document, "RENAVAM");
    d.placa = valorPorLabel(document, "Placa");
    d.chassi = valorPorLabel(document, "Chassi");
    d.marca = valorPorLabel(document, "Marca"); // 1º "Marca" = veículo
    d.modelo = valorPorLabel(document, "Modelo");
    d.ano = valorPorLabel(document, "Ano");
    d.aro = valorPorLabel(document, "Aro");
    d.pneu = valorPorLabel(document, "Pneu");

    // Cronotacógrafo / equipamento
    d.constanteK = valorPorLabel(document, "Constante K");
    d.redutor = valorPorLabel(document, "Redutor");
    d.numSerie = valorPorLabel(document, "Nº de série");

    // Ensaio
    d.velMax = valorPorLabel(document, "Vel. máx. total (km/h)");

    // Resultado
    d.dataEmissao = valorPorLabel(document, "Data emissão");
    d.dataValidade = valorPorLabel(document, "Data validade");
    d.tipoCertificado = valorPorLabel(document, "Documento");
    d.numCertificado = valorPorLabel(document, "Doc. nº");

    // GRU
    d.numGru = valorPorLabel(document, "N° da GRU") || valorPorLabel(document, "Nº da GRU");
    d.valorGru = valorPorLabel(document, "Valor");
    d.dataDocGru = valorPorLabel(document, "Dt. documento");
    d.dataPagGru = valorPorLabel(document, "Dt. pagamento");

    // Marca/Modelo do cronotacógrafo e posto/UF da selagem são mais seguros
    // de pegar na própria tabela de selagem desta página.
    extrairEquipamentoEPostoDetalhe(d);

    return d;
  }

  /**
   * Na página de detalhes há dois blocos "Marca/Modelo": o do veículo e o do
   * cronotacógrafo. O valorPorLabel pega o primeiro; aqui refinamos o do
   * equipamento e o posto/UF da selagem usando os cabeçalhos de seção.
   */
  function extrairEquipamentoEPostoDetalhe(d) {
    const legends = [...document.querySelectorAll(".legend")];
    for (const legend of legends) {
      const titulo = norm(legend.textContent);
      const fieldset = legend.nextElementSibling;
      if (!fieldset) continue;

      if (titulo.includes("cronotacografo")) {
        d.equipMarca = valorPorLabel(fieldset, "Marca");
        d.equipModelo = valorPorLabel(fieldset, "Modelo");
        d.numSerie = valorPorLabel(fieldset, "Nº de série") || d.numSerie;
        d.constanteK = valorPorLabel(fieldset, "Constante K") || d.constanteK;
        d.redutor = valorPorLabel(fieldset, "Redutor") || d.redutor;
      }

      if (titulo.includes("ensaio")) {
        d.ufEnsaio = valorPorLabel(fieldset, "Estado");
        d.postoEnsaio = valorPorLabel(fieldset, "Posto de ensaio / verificação");
        d.dataEnsaio = valorPorLabel(fieldset, "Dt. Realizado");
      }

      if (titulo.includes("resultado da verificacao")) {
        d.ufResultado = valorPorLabel(fieldset, "Estado");
        d.respTecnico = valorPorLabel(fieldset, "Responsável técnico");
        // Quando o certificado ainda não saiu, o bloco traz apenas o texto
        // "não emitido" (sem os campos Estado/Data validade/Documento). Marca
        // isso para o montarDados aplicar a regra de certificado preliminar.
        const txtResultado = norm(fieldset.textContent || "");
        d.resultadoNaoEmitido =
          txtResultado.includes("nao emitido") ||
          txtResultado.includes("nao emitida") ||
          txtResultado.includes("certificado/notificacao nao emitido");
      }
    }
  }

  /**
   * Converte "dd/mm/aaaa" em Date. Retorna null se não for uma data válida.
   */
  function parseDataBR(txt) {
    const m = (txt || "").trim().match(/^(\d{2})\/(\d{2})\/(\d{4})/);
    if (!m) return null;
    const dia = +m[1], mes = +m[2], ano = +m[3];
    const dt = new Date(ano, mes - 1, dia);
    // valida (evita 31/02 etc.)
    if (dt.getFullYear() !== ano || dt.getMonth() !== mes - 1 || dt.getDate() !== dia) return null;
    return dt;
  }

  /** Formata um Date como "dd/mm/aaaa". */
  function formatarDataBR(dt) {
    const d = String(dt.getDate()).padStart(2, "0");
    const m = String(dt.getMonth() + 1).padStart(2, "0");
    return `${d}/${m}/${dt.getFullYear()}`;
  }

  /** Soma meses a um Date (preservando o dia quando possível). */
  function somarMeses(dt, meses) {
    const novo = new Date(dt.getTime());
    novo.setMonth(novo.getMonth() + meses);
    return novo;
  }

  // ---- Máquina de estados: decide o que fazer nesta carga de página -------

  function processar() {
    const estado = lerEstado();
    if (!estado) return; // Nenhuma consulta em andamento.

    // Indicador visual de "processando" enquanto a consulta anda (atravessa
    // os recarregamentos das 3 etapas). Se houver um LOTE em andamento (o
    // service worker guarda o progresso), mostramos o progresso do lote em vez
    // da mensagem de placa única — e NÃO piscamos "Concluído" entre placas.
    try {
      if (window.CCUI) {
        const alvo = estado.placa || estado.renavam || estado.chassi || "";
        window.CCUI.mostrar("Consultando no Inmetro…", alvo ? `Placa/documento: ${alvo}` : "");
        // Pergunta ao background se há lote ativo (persiste entre recarregamentos).
        chrome.runtime.sendMessage({ __pedir_progresso_lote: true }, (resp) => {
          try {
            const p = resp && resp.progresso;
            if (p && window.CCUI) {
              window.__cc_emLote = true;
              window.CCUI.progresso(p.atual, p.total, p.placa || "");
            }
          } catch (_) { /* ignore */ }
        });
      }
    } catch (_) { /* ignore */ }

    if (!estaLogado()) {
      finalizar(estado, {
        status: false,
        naoLogado: true,
        message:
          "SESSAO DO CRONOTACOGRAFO NAO ESTA CONECTADA. FACA LOGIN NO SITE DO INMETRO E TENTE NOVAMENTE."
      });
      return;
    }

    try {
      // Etapa 3 — detalhes
      if (ehPaginaDetalhes() && estado.etapa === "detalhes") {
        const detalhes = lerDetalhes();
        const dados = montarDados(estado, detalhes);
        finalizar(estado, { status: true, dados, message: `CONSULTA DA PLACA ${estado.placa} FINALIZADA.` });
        return;
      }

      // Etapa 2 — resultados (ou tela de "nenhum resultado")
      if (estado.etapa === "resultados") {
        // Caso 1: o site respondeu "Nenhum resultado encontrado." (sem tabela).
        const semResultado = textoAlertaSemResultado();
        if (semResultado) {
          // Sinaliza explicitamente "não encontrado". O host padroniza a
          // Message no formato que o SGA espera (texto em maiúsculas).
          finalizar(estado, {
            status: false,
            naoEncontrado: true,
            message: semResultado
          });
          return;
        }

        // Caso 2: não tem tabela nem alerta conhecido — página inesperada.
        // Aguarda (pode ainda estar carregando); não finaliza aqui.
        if (!ehPaginaResultados()) {
          return;
        }

        const r = lerResultados();
        if (!r.encontrou) {
          finalizar(estado, {
            status: false,
            message: `Nenhuma selagem encontrada para a placa ${estado.placa}.`
          });
          return;
        }
        estado.lista = r.lista; // guarda dados da lista p/ compor o retorno
        if (r.urlVer) {
          estado.etapa = "detalhes";
          salvarEstado(estado);
          location.href = r.urlVer; // vai pra Etapa 3
        } else {
          // Sem link "ver" — retorna só o que a lista tem.
          finalizar(estado, {
            status: true,
            dados: montarDados(estado, {}),
            message: `CONSULTA DA PLACA ${estado.placa} FINALIZADA (sem detalhes).`
          });
        }
        return;
      }

      // Etapa 1 — busca
      if (ehPaginaBusca() && (!estado.etapa || estado.etapa === "busca")) {
        preencherEbuscar(estado);
        return;
      }
    } catch (e) {
      finalizar(estado, { status: false, message: `Erro ao ler a página: ${e.message}` });
    }
  }

  /** Mescla os dados da lista (Etapa 2) com os detalhes (Etapa 3). */
  function montarDados(estado, detalhes) {
    const lista = estado.lista || {};
    return {
      veiculo: {
        renavam: detalhes.renavam || lista.renavam || "",
        placa: detalhes.placa || lista.placa || estado.placa || "",
        marca: detalhes.marca || "",
        modelo: detalhes.modelo || "",
        ano: detalhes.ano || "",
        aro: detalhes.aro || "",
        pneu: detalhes.pneu || "",
        chassi: detalhes.chassi || estado.chassi || ""
      },
      equipamento: {
        marca: detalhes.equipMarca || "",
        modelo: detalhes.equipModelo || "",
        nroSerie: detalhes.numSerie || lista.numSerie || "",
        constK: detalhes.constanteK || "",
        redutor: detalhes.redutor || "-"
      },
      selagem: {
        dataSelagem: (lista.data || "").split(" - ")[0] || detalhes.dataEnsaio || "",
        postoSelagem: lista.posto || "",
        protocolo: lista.protocolo || "",
        selosAdesivos: lista.selosAdesivos || "",
        selosPlasticos: lista.selosPlasticos || "",
        situacao: lista.situacao || ""
      },
      ensaio: {
        ufEnsaio: detalhes.ufEnsaio || "",
        postoEnsaio: detalhes.postoEnsaio || "",
        dataEnsaio: detalhes.dataEnsaio || "",
        velMax: detalhes.velMax || "",
        padraoUtilizado: ""
      },
      resultado: resultadoComFallback(detalhes, lista),
      gru: {
        numGru: detalhes.numGru || lista.numGru || "",
        dataPag: detalhes.dataPagGru || "",
        valorPag: "",
        valorGru: detalhes.valorGru || ""
      }
    };
  }

  /**
   * Monta o bloco "resultado". Quando o certificado está "não emitido" (o site
   * mostra só esse texto, sem Data validade/Documento), replica a regra da
   * Conectividade ANTIGA: gera um CERTIFICADO PRELIMINAR com validade =
   *   data do ENSAIO + 1 mês        -> tipo "CERT. PRELIMINAR (CPE)"
   *   (se não houver data de ensaio) data da SELAGEM + 1 mês -> "(CPS)"
   * Assim o SGA sempre recebe uma Data validade válida e não quebra.
   */
  function resultadoComFallback(detalhes, lista) {
    const base = {
      ufResultado: detalhes.ufResultado || "",
      respTecnico: detalhes.respTecnico || "",
      dataEmissao: detalhes.dataEmissao || "",
      dataValidade: detalhes.dataValidade || "",
      numCertificado: detalhes.numCertificado || "",
      tipoCertificado: detalhes.tipoCertificado || ""
    };

    // Se já veio uma Data validade do próprio bloco de resultado, usa ela.
    if (base.dataValidade) return base;

    // Sem data de validade: aplica o fallback só se o resultado está
    // "não emitido" OU se simplesmente não há data (evita quebrar o SGA).
    const dataEnsaio = parseDataBR(detalhes.dataEnsaio);
    const dataSelagem = parseDataBR((lista && lista.data ? lista.data.split(" - ")[0] : "") || detalhes.dataEnsaio);

    if (dataEnsaio) {
      base.dataValidade = formatarDataBR(somarMeses(dataEnsaio, 1));
      if (!base.tipoCertificado) base.tipoCertificado = "CERT. PRELIMINAR (CPE)";
    } else if (dataSelagem) {
      base.dataValidade = formatarDataBR(somarMeses(dataSelagem, 1));
      if (!base.tipoCertificado) base.tipoCertificado = "CERT. PRELIMINAR (CPS)";
    }

    return base;
  }

  /** Envia o resultado final pro background e limpa o estado. */
  function finalizar(estado, resultado) {
    limparEstado();
    // Indicador visual (se o overlay estiver disponível): estado final.
    // EXCEÇÃO: num LOTE, NÃO mostramos sucesso/erro a cada placa — o overlay
    // fica no modo "Consultando lote … X/Y" e só finaliza quando o lote acaba
    // (mensagem lote_progresso com concluido=true).
    try {
      if (window.CCUI && !window.__cc_emLote) {
        if (resultado && resultado.status) {
          window.CCUI.sucesso(`Consulta da placa ${estado.placa || ""} concluída.`);
        } else {
          window.CCUI.erro((resultado && resultado.message) || "Não foi possível consultar.");
        }
      }
    } catch (_) { /* overlay é só visual; nunca quebra o fluxo */ }

    // O background está esperando a resposta do sendMessage que iniciou a
    // consulta; mas como houve navegação, respondemos por runtime.sendMessage
    // com o id da consulta pra ele casar.
    chrome.runtime.sendMessage({
      __conectividade_resultado: true,
      idConsulta: estado.idConsulta,
      ...resultado
    });
  }

  // ---- Entrada: mensagens do background + auto-processamento --------------

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    // Progresso de LOTE (Op.13): atualiza o overlay com "14/36" + barra e marca
    // que estamos num lote (para não piscar "Concluído" a cada placa).
    if (msg && msg.acao === "lote_progresso") {
      try {
        if (msg.concluido) {
          window.__cc_emLote = false;
          if (window.CCUI) {
            // Se o lote terminou por ERRO (ex.: sessão não logada), mostra o
            // erro; senão, sucesso.
            if (msg.erro) window.CCUI.erro(msg.erro);
            else window.CCUI.sucesso("Consulta de lote finalizada.");
          }
        } else {
          window.__cc_emLote = true;
          if (window.CCUI) window.CCUI.progresso(msg.atual, msg.total, msg.placa || "");
        }
      } catch (_) { /* overlay é só visual */ }
      return; // não precisa de resposta
    }

    if (msg && msg.acao === "consultar_selagem") {
      // Caminho LEGADO (ex.: lote ainda usa sendMessage direto). Inicia uma
      // consulta nesta aba. O caminho principal (consulta única) agora vem por
      // __pedir_tarefa no load — ver iniciarConsultaDeTarefa.
      iniciarConsultaDeTarefa(msg);
      return;
    }
  });

  /**
   * Inicia uma consulta a partir de uma "tarefa" (do background): monta o
   * estado e, se já estamos na página de busca, processa; senão, navega pra
   * ela (síncrono). Usada tanto pelo __pedir_tarefa (load) quanto pelo
   * sendMessage legado do lote.
   */
  function iniciarConsultaDeTarefa(tarefa) {
    const estado = {
      idConsulta: tarefa.idConsulta,
      placa: tarefa.placa || "",
      chassi: tarefa.chassi || "",
      renavam: tarefa.renavam || "",
      etapa: "busca"
    };
    salvarEstado(estado);
    if (!ehPaginaBusca()) {
      // Fallback: o background normalmente já navegou a aba para /consultar
      // antes de entregar a tarefa. Se por algum motivo não estamos na busca,
      // navegamos (síncrono).
      ccLog(`tarefa recebida mas NÃO estou na página de busca (${location.href}); navegando p/ /consultar`);
      location.href = "https://cronotacografo.rbmlq.gov.br/selagens/consultar";
      return;
    }
    ccLog(`iniciando consulta da placa ${estado.placa} (na página de busca); processar()`);
    processar();
  }

  // A CADA carga de página:
  //  1) Pergunta ao background se há uma TAREFA pendente para esta aba (o
  //     caminho principal: o background navegou a aba até aqui e deixou a
  //     consulta esperando). Se houver, inicia por ela.
  //  2) Senão, continua uma consulta em andamento pelo estado salvo
  //     (sessionStorage) — as etapas 2/3 que atravessam recarregamentos.
  ccLog(`carregou em ${location.href} (ehPaginaBusca=${ehPaginaBusca()}, estadoSalvo=${!!lerEstado()}); pedindo tarefa`);
  try {
    chrome.runtime.sendMessage({ __pedir_tarefa: true, aceita: ["consultar_selagem"] }, (resp) => {
      // lastError acontece se o background estiver dormindo no exato momento;
      // nesse caso seguimos para o processamento normal do estado salvo.
      if (chrome.runtime.lastError) {
        ccLog(`__pedir_tarefa lastError: ${chrome.runtime.lastError.message}; caindo p/ processar()`);
        processar();
        return;
      }
      const tarefa = resp && resp.tarefa;
      ccLog(`resposta da tarefa: ${tarefa ? tarefa.acao : "nenhuma"}`);
      if (tarefa && tarefa.acao === "consultar_selagem") {
        iniciarConsultaDeTarefa(tarefa);
      } else {
        processar();
      }
    });
  } catch (_) {
    processar();
  }
})();

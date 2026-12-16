/*
 * informar_ensaio.js — Operação 5: INFORMAR ENSAIO (escrita no Inmetro).
 *
 * ⚠️ OPERAÇÃO DE ESCRITA FISCAL: informa o laudo/resultado do ensaio de uma
 * selagem já existente (identificada pelo PROTOCOLO). Por isso, por padrão,
 * roda em MODO SEGURO: preenche TODA a tela e PARA antes de clicar em "Salvar",
 * deixando o operador conferir e salvar à mão. Quando estiver validado, basta
 * mudar SALVAR_AUTOMATICO para true.
 *
 * Fluxo mapeado a partir do app ANTIGO (Servicos/InformarEnsaio.vb):
 *   Etapa 1 (busca):   preenche o Protocolo e clica "Buscar" -> recarrega.
 *   Etapa 2 (preencher):
 *     a) marca o radio (resultado do ensaio)
 *     b) marca o checkbox "confirmar selagem"
 *     c) Data do laudo
 *     d) Vel. máxima
 *     e) seleciona o Padrão utilizado (pelo texto)
 *     f) MODO SEGURO: para aqui. (ou "Salvar", se SALVAR_AUTOMATICO)
 *
 * IDs dos campos (do app antigo, tela em IE/WebBrowser) — PODEM diferir na tela
 * atual (CakePHP). Estão centralizados no bloco SEL abaixo para ajuste fácil
 * quando tivermos o HTML real da etapa 2. A etapa 1 (busca) tende a ser igual.
 *
 * Diferente do app antigo (que devolvia a mensagem de erro GENÉRICA da tela),
 * aqui devolvemos mensagens ESPECÍFICAS por tipo de erro — mesmo padrão da Op.3.
 */

(() => {
  "use strict";

  // Salvamento do ensaio.
  // true  = salva automaticamente (clica "Salvar") — comportamento de produção.
  // false = preenche a tela e PARA (modo seguro, para depuração).
  // ⚠️ true grava o laudo do ensaio OFICIAL no Inmetro.
  const SALVAR_AUTOMATICO = true;

  const CC = window.CC;
  const CHAVE = "__conectividade_ensaio__";
  // URL padrão da tela de informar ensaio; se o host mandar `url`, usamos ela.
  const URL_ENSAIO_PADRAO = "https://cronotacografo.rbmlq.gov.br/ensaios/informar";

  // ---- Seletores (AJUSTAR quando tiver o HTML real da etapa 2) -------------
  const SEL = {
    // Etapa 1 — busca pelo protocolo (nomes do app antigo):
    campoProtocolo: "#CrServicoProtocoloNrProtocolo, [name='data[CrServicoProtocolo][nr_protocolo]']",
    formBusca: "form", // refinamos ao ver o HTML; por ora, o form que contém o campo

    // Etapa 2 — preenchimento:
    checkboxConfirmaSelagem: "#EnsaioConfirmaSelagem, [name='data[Ensaio][confirma_selagem]']",
    dataLaudo: "#EnsaioDataLaudo, [name='data[Ensaio][data_laudo]']",
    velMax: "#EnsaioVelMax, [name='data[Ensaio][vel_max]']",
    padraoUtilizado: "#EnsaioEnsaioTipoId, [name='data[Ensaio][ensaio_tipo_id]']"
  };

  // ---- Estado persistido entre recarregamentos ----------------------------

  function salvar(estado) {
    sessionStorage.setItem(CHAVE, JSON.stringify(estado));
  }
  function ler() {
    try {
      return JSON.parse(sessionStorage.getItem(CHAVE));
    } catch {
      return null;
    }
  }
  function limpar() {
    sessionStorage.removeItem(CHAVE);
  }

  // ---- Detecção de etapa --------------------------------------------------

  function campoProtocolo() {
    return document.querySelector(SEL.campoProtocolo);
  }
  function ehPaginaBusca() {
    // Etapa 1: existe o campo de protocolo e ainda NÃO há a tela de
    // preenchimento (sem o select de padrão / checkbox de selagem).
    return !!campoProtocolo() && !ehPaginaPreenchimento();
  }
  function ehPaginaPreenchimento() {
    // Etapa 2: já carregou a tela com os campos do ensaio.
    return (
      !!document.querySelector(SEL.padraoUtilizado) ||
      !!document.querySelector(SEL.dataLaudo) ||
      !!document.querySelector(SEL.checkboxConfirmaSelagem)
    );
  }

  // ---- Etapa 1: busca pelo protocolo --------------------------------------

  function buscar(estado) {
    const campo = campoProtocolo();
    if (!campo) throw new Error("Campo de protocolo (busca do ensaio) não encontrado.");

    const prot = (estado.selagem && estado.selagem.protocolo) || "";
    if (!prot) throw new Error("Protocolo da selagem não informado para o ensaio.");

    CC.setInput(campo, prot);

    estado.etapa = "preencher";
    salvar(estado);

    // Envia o formulário que contém o campo (recarrega -> etapa 2).
    const form = campo.closest("form") || document.querySelector(SEL.formBusca);
    if (!form) throw new Error("Formulário de busca do ensaio não encontrado.");
    form.submit();
  }

  // ---- Etapa 2: preenchimento ---------------------------------------------

  async function preencher(estado) {
    const e = estado.ensaio || {};

    // a) Radio do resultado do ensaio. O app antigo marcava o PRIMEIRO
    //    input[type=radio] da página. Mantemos isso, mas só se existir —
    //    quando tivermos o HTML real, dá pra escolher o radio certo por nome.
    marcarPrimeiroRadio();

    // b) Checkbox "confirmar selagem".
    const chk = document.querySelector(SEL.checkboxConfirmaSelagem);
    if (chk) CC.marcar(chk, true);

    // c) Data do laudo.
    const data = document.querySelector(SEL.dataLaudo);
    if (data && e.dataEnsaio) CC.setInput(data, e.dataEnsaio);

    // d) Velocidade máxima.
    const vel = document.querySelector(SEL.velMax);
    if (vel && e.velMax) CC.setInput(vel, e.velMax);

    // e) Padrão utilizado (select, pelo TEXTO da option).
    const padrao = document.querySelector(SEL.padraoUtilizado);
    if (padrao && e.padraoUtilizado) CC.selectByText(padrao, e.padraoUtilizado);

    // Verifica se surgiu algum erro após preencher (ex.: validação de campo).
    const rErro = lerResultado();
    if (rErro.pronto && rErro.status === false) {
      finalizar(estado, { status: false, message: rErro.message });
      return;
    }

    if (!SALVAR_AUTOMATICO) {
      // MODO SEGURO: preenchido; deixa o operador conferir e clicar "Salvar".
      finalizar(estado, {
        status: false,
        message:
          "ENSAIO PREENCHIDO EM MODO SEGURO. CONFIRA OS DADOS E CLIQUE EM SALVAR MANUALMENTE."
      });
      return;
    }

    // Envio automático (só quando SALVAR_AUTOMATICO = true).
    estado.etapa = "aguardando_resultado";
    salvar(estado);
    const btn = acharBotaoSalvar();
    if (!btn) {
      finalizar(estado, { status: false, message: "BOTÃO SALVAR NÃO ENCONTRADO NA TELA DE ENSAIO." });
      return;
    }
    // Marca o botão com um atributo estável para o background clicar nele no
    // mundo principal com AUTO-CONFIRMAÇÃO (o site mostra um confirm() nativo
    // no salvar que, no modo automático, travaria esperando "OK" humano).
    try {
      btn.setAttribute("data-cc-salvar", "1");
      chrome.runtime.sendMessage({
        __enviar_com_auto_confirm: true,
        seletorSubmit: '[data-cc-salvar="1"]'
      });
    } catch (_) {
      btn.click(); // fallback: clique direto (o confirm pode aparecer)
    }
  }

  function marcarPrimeiroRadio() {
    const radio = document.querySelector("input[type=radio]");
    if (radio) CC.marcar(radio, true);
  }

  function acharBotaoSalvar() {
    // Procura um botão/submit cujo texto seja "Salvar" (ou input submit).
    const candidatos = document.querySelectorAll(
      "button, input[type=submit], input[type=button], a.btn"
    );
    for (const b of candidatos) {
      const txt = ((b.value || b.textContent) || "").trim().toLowerCase();
      if (txt === "salvar" || txt.includes("salvar")) return b;
    }
    return null;
  }

  // ---- Detecção de resultado (ERRO específico / sucesso) ------------------
  // Mesmo padrão da Op.3: erro em caixa vermelha (.alert-error) com a mensagem
  // específica no <li>, ou SweetAlert (decide pelo TEXTO), ou sucesso.

  function lerResultado() {
    // 1) SweetAlert (pode ter ícone verde mas ser erro -> decide por TEXTO).
    const swalBox = document.querySelector(".sweet-alert");
    if (swalBox && (swalBox.classList.contains("visible") || swalBox.offsetParent !== null)) {
      const p = swalBox.querySelector("p, .sa-content, h2");
      const texto = CC.limpar((p && p.textContent) || swalBox.textContent || "");
      if (texto) {
        const ehErro = /erro|não|nao|inválid|invalid|impossível|impossivel|já|ja /i.test(texto)
          || !/sucesso/i.test(texto);
        return { pronto: true, status: !ehErro, message: texto };
      }
    }

    // 2) Caixa de ERRO vermelha (.alert-error / .alert-danger).
    const erro = document.querySelector(".alert.alert-error, .alert-error, .alert.alert-danger");
    if (erro) {
      return { pronto: true, status: false, message: textoDoAlerta(erro) || "Não foi possível informar o ensaio." };
    }

    // 3) Caixa de AVISO amarela (.alert-warning) — no ensaio, o Inmetro usa
    //    este box para erros IMPEDITIVOS (ex.: "veículo possui histórico de
    //    ensaio em Banco de rolos e deve passar por Banco de rolos"). O app
    //    antigo devolvia a mensagem crua; aqui devolvemos a mensagem LIMPA
    //    (sem o "×" nem o link "Clique aqui") como erro específico.
    const aviso = document.querySelector(".alert.alert-warning, .alert-warning");
    if (aviso) {
      const msg = textoDoAlerta(aviso);
      // Só trata como erro se houver mensagem (evita um warning vazio/decorativo).
      if (msg) return { pronto: true, status: false, message: msg };
    }

    // 4) SUCESSO — caixa verde (.alert-success / .alert-info / texto "sucesso").
    const ok = acharAlertaSucesso();
    if (ok) {
      let texto = textoDoAlerta(ok);
      return { pronto: true, status: true, message: texto || "Ensaio informado com sucesso." };
    }

    return { pronto: false };
  }

  /**
   * Extrai a mensagem de um box de alerta (.alert) de forma LIMPA:
   *  - prefere o <li> (mensagem específica) ou o .alert-heading/<h4> (título);
   *  - remove o "×" do botão fechar;
   *  - remove o texto de links de AÇÃO dentro da mensagem (ex.: "Clique aqui"),
   *    que não fazem parte da mensagem em si;
   *  - normaliza espaços/quebras de linha.
   */
  function textoDoAlerta(box) {
    const alvo =
      box.querySelector("ul li") ||
      box.querySelector(".alert-heading") ||
      box.querySelector("h4") ||
      box;

    // Clona para poder remover o botão de fechar e os links sem afetar a página.
    const clone = alvo.cloneNode(true);
    clone.querySelectorAll("a.close, .close").forEach((el) => el.remove());
    // Links de ação dentro da mensagem (ex.: "Clique aqui") não são a mensagem.
    clone.querySelectorAll("a").forEach((el) => el.remove());

    let texto = CC.limpar(clone.textContent || "");
    texto = texto.replace(/^×\s*/, "").trim();
    // Remove sobras comuns de instrução de ação.
    texto = texto.replace(/\s*clique aqui\.?\s*$/i, "").trim();
    return texto;
  }

  function acharAlertaSucesso() {
    const porClasse = document.querySelector(".alert-success, .alert.alert-info");
    if (porClasse) return porClasse;
    for (const el of document.querySelectorAll(".alert")) {
      if (
        el.classList.contains("alert-error") ||
        el.classList.contains("alert-danger") ||
        el.classList.contains("alert-warning")
      ) continue;
      if (/sucesso/i.test(el.textContent || "")) return el;
    }
    return null;
  }

  // ---- Finalização --------------------------------------------------------

  function finalizar(estado, resultado) {
    limpar();
    try {
      if (window.CCUI) {
        if (resultado && resultado.status) window.CCUI.sucesso(resultado.message || "Ensaio informado.");
        else window.CCUI.erro((resultado && resultado.message) || "Não foi possível informar o ensaio.");
      }
    } catch (_) { /* overlay é só visual */ }
    chrome.runtime.sendMessage({
      __conectividade_resultado: true,
      idConsulta: estado.idConsulta,
      ...resultado
    });
  }

  // ---- Máquina de estados a cada carga de página --------------------------

  async function processar() {
    const estado = ler();
    if (!estado || estado.__tipo !== "ensaio") return;

    try {
      if (window.CCUI) {
        const prot = (estado.selagem && estado.selagem.protocolo) || "";
        window.CCUI.mostrar("Informando ensaio…", prot ? `Protocolo: ${prot}` : "");
      }
    } catch (_) { /* ignore */ }

    if (!CC.estaLogado()) {
      finalizar(estado, {
        status: false,
        naoLogado: true,
        message:
          "SESSAO DO CRONOTACOGRAFO NAO ESTA CONECTADA. FACA LOGIN NO SITE DO INMETRO E TENTE NOVAMENTE."
      });
      return;
    }

    try {
      // Erro pode aparecer depois da busca (ex.: protocolo inexistente) ou do
      // envio. Só consideramos se já passamos da busca.
      if (estado.etapa === "preencher" || estado.etapa === "aguardando_resultado") {
        const r = lerResultado();
        if (r.pronto && r.status === false) {
          finalizar(estado, { status: false, message: r.message });
          return;
        }
        if (estado.etapa === "aguardando_resultado") {
          if (r.pronto) finalizar(estado, { status: r.status, message: r.message });
          return; // aguarda próxima carga
        }
      }

      // Etapa 2: tela de preenchimento carregou.
      if (estado.etapa === "preencher" && ehPaginaPreenchimento()) {
        await preencher(estado);
        return;
      }

      // Etapa 2 pedida mas a tela ainda não apareceu: espera ativa ~6s cobrindo
      // (1) carregar preenchimento, (2) erro, (3) ficar na busca (protocolo
      // inválido -> o site não avança).
      if (estado.etapa === "preencher") {
        const prazoMs = 6000;
        const inicio = Date.now();
        while (Date.now() - inicio < prazoMs) {
          if (ehPaginaPreenchimento()) {
            await preencher(estado);
            return;
          }
          const r = lerResultado();
          if (r.pronto && r.status === false) {
            finalizar(estado, { status: false, message: r.message });
            return;
          }
          await CC.sleep(300);
        }
        if (ehPaginaBusca()) {
          finalizar(estado, { status: false, message: "PROTOCOLO NÃO ENCONTRADO OU INVÁLIDO." });
          return;
        }
        finalizar(estado, {
          status: false,
          message: "NÃO FOI POSSÍVEL PROSSEGUIR COM O ENSAIO. VERIFIQUE OS DADOS."
        });
        return;
      }

      // Etapa 1: busca.
      if ((!estado.etapa || estado.etapa === "busca") && ehPaginaBusca()) {
        buscar(estado);
        return;
      }
    } catch (e) {
      finalizar(estado, { status: false, message: `Erro ao informar ensaio: ${e.message}` });
    }
  }

  // ---- Entrada: mensagem do background ------------------------------------

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (msg && msg.acao === "informar_ensaio") {
      iniciarEnsaioDeTarefa(msg);
      return;
    }
  });

  /**
   * Inicia um "informar ensaio" a partir de uma tarefa (do background). Monta
   * o estado e processa (ou navega para a tela, como fallback). Usada pelo
   * __pedir_tarefa (load) e pelo sendMessage legado.
   */
  function iniciarEnsaioDeTarefa(tarefa) {
    const estado = {
      __tipo: "ensaio",
      idConsulta: tarefa.idConsulta,
      selagem: tarefa.selagem || {},
      ensaio: tarefa.ensaio || {},
      veiculo: tarefa.veiculo || {},
      etapa: "busca"
    };
    salvar(estado);
    if (!ehPaginaBusca() && !ehPaginaPreenchimento()) {
      const urlEnsaio = (tarefa.url && /^https?:\/\//.test(tarefa.url)) ? tarefa.url : URL_ENSAIO_PADRAO;
      location.href = urlEnsaio; // fallback: o background já costuma navegar
      return;
    }
    processar();
  }

  // A cada carga de página: pergunta se há tarefa pendente para esta aba
  // (caminho principal: o background navegou a aba até aqui); senão, continua
  // uma operação em andamento pelo estado salvo.
  try {
    chrome.runtime.sendMessage({ __pedir_tarefa: true, aceita: ["informar_ensaio"] }, (resp) => {
      if (chrome.runtime.lastError) { processar(); return; }
      const tarefa = resp && resp.tarefa;
      if (tarefa && tarefa.acao === "informar_ensaio") {
        iniciarEnsaioDeTarefa(tarefa);
      } else {
        processar();
      }
    });
  } catch (_) {
    processar();
  }
})();

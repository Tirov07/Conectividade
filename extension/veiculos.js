/**
 * veiculos.js — Operação 17: consulta os VEÍCULOS de um proprietário pelo
 * CNPJ/CPF, na tela /veiculos/consultar do Cronotacógrafo (Inmetro).
 *
 * Seletores e lógica CONFIRMADOS a partir do HTML real da tela e do código da
 * Conectividade antiga (ConsultaVeiculoxCNPJ.vb):
 *   - Campo do documento: input#CrVeiculoProprietarioNrIdentificacao
 *   - Form de busca:       form#VeiculoConsultarForm  (botão "Buscar")
 *   - Tabela de resultados: table.table-list-resultados, colunas:
 *       0 PROPRIETÁRIO | 1 CPF/CNPJ | 2 RENAVAM | 3 PLACA | 4 CHASSI | 5 MARCA
 *       | 6 CADASTRADO EM | 7 AÇÕES
 *   - "Nenhum resultado": div.alert.alert-info
 *   - PAGINAÇÃO: a lista é paginada (20/página, pode ter dezenas de páginas).
 *     Seguimos o link "próxima" (rel="next") acumulando os veículos no
 *     sessionStorage entre os recarregamentos, até não haver mais "próxima".
 *
 * Fluxo:
 *   Etapa "busca"      — preenche o documento e submete.
 *   Etapa "resultados" — lê a página atual, soma ao acumulado; se há próxima,
 *                        navega; senão, devolve a lista completa ao background.
 */
(() => {
  "use strict";

  const CHAVE_ESTADO = "__conectividade_veiculos__";
  const URL_CONSULTA = "https://cronotacografo.rbmlq.gov.br/veiculos/consultar";

  function limpar(s) { return (s || "").replace(/\s+/g, " ").trim(); }
  function soDigitos(s) { return (s || "").replace(/\D+/g, ""); }

  function salvarEstado(e) { sessionStorage.setItem(CHAVE_ESTADO, JSON.stringify(e)); }
  function lerEstado() {
    try { return JSON.parse(sessionStorage.getItem(CHAVE_ESTADO)); } catch { return null; }
  }
  function limparEstado() { sessionStorage.removeItem(CHAVE_ESTADO); }

  function estaLogado() {
    if (window.CC && typeof window.CC.estaLogado === "function") return window.CC.estaLogado();
    return !!document.querySelector('a[href*="/usuarios/logout"]');
  }

  // ---- Detecção de página / campos ----------------------------------------

  function campoDocumento() {
    return document.querySelector("#CrVeiculoProprietarioNrIdentificacao");
  }

  function formConsulta() {
    return document.querySelector("form#VeiculoConsultarForm");
  }

  function ehPaginaBusca() {
    return !!(campoDocumento() && formConsulta());
  }

  function tabelaResultados() {
    return document.querySelector("table.table-list-resultados");
  }

  // Alerta "Nenhum resultado encontrado." (div.alert.alert-info na tela antiga).
  function semResultado() {
    const info = document.querySelector("div.alert-info, .alert.alert-info");
    return !!info && /nenhum|não|nao/i.test(info.textContent || "");
  }

  function setInput(el, valor) {
    el.value = valor;
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
  }

  // ---- Leitura da página atual de resultados ------------------------------
  // Colunas (0-based): 2=Renavam, 3=Placa, 4=Chassi. Pula a linha de cabeçalho
  // (a 1ª <tr>, que contém <th>). Descarta linha sem placa/renavam/chassi.
  function lerPaginaAtual() {
    const tabela = tabelaResultados();
    if (!tabela) return [];

    const veiculos = [];
    const linhas = [...tabela.querySelectorAll("tr")];
    for (const tr of linhas) {
      const tds = tr.querySelectorAll("td");
      if (tds.length === 0) continue; // linha de cabeçalho (só <th>)

      const renavam = limpar(tds[2]?.textContent);
      const placa = limpar(tds[3]?.textContent);
      const chassi = limpar(tds[4]?.textContent);

      const vazio = (v) => !v || v === "-";
      if (vazio(placa) && vazio(renavam) && vazio(chassi)) continue;

      veiculos.push({ placa, renavam, chassi });
    }
    return veiculos;
  }

  // Link para a PRÓXIMA página (rel="next"), se existir e estiver habilitado.
  function linkProxima() {
    // O site usa <a rel="next"> nos blocos de paginação. Pega o primeiro.
    const a = document.querySelector('.paging a[rel="next"], a[rel="next"]');
    return a && a.getAttribute("href") ? a.href : null;
  }

  // ---- Envio do resultado ao background -----------------------------------

  function finalizar(estado, resultado) {
    limparEstado();
    try {
      if (window.CCUI) {
        if (resultado && resultado.status) window.CCUI.sucesso(resultado.message || "Consulta concluída.");
        else window.CCUI.erro((resultado && resultado.message) || "Não foi possível consultar.");
      }
    } catch (_) { /* overlay é só visual */ }

    chrome.runtime.sendMessage({
      __conectividade_resultado: true,
      idConsulta: estado.idConsulta,
      ...resultado
    });
  }

  // ---- Máquina de estados -------------------------------------------------

  function processar() {
    const estado = lerEstado();
    if (!estado) return;

    try {
      if (window.CCUI) {
        const qtd = (estado.veiculos || []).length;
        window.CCUI.mostrar("Consultando veículos no Inmetro…",
          estado.documento ? `Documento: ${estado.documento}${qtd ? ` — ${qtd} veículo(s)` : ""}` : "");
      }
    } catch (_) { /* ignore */ }

    if (!estaLogado()) {
      finalizar(estado, {
        status: false,
        naoLogado: true,
        message: "SESSAO DO CRONOTACOGRAFO NAO ESTA CONECTADA. FACA LOGIN NO SITE DO INMETRO E TENTE NOVAMENTE."
      });
      return;
    }

    try {
      // Etapa 2 — resultados (pode atravessar várias páginas).
      if (estado.etapa === "resultados") {
        // "Nenhum resultado" (só válido se ainda não acumulamos nada).
        if (semResultado() && (!estado.veiculos || estado.veiculos.length === 0)) {
          finalizar(estado, {
            status: true,
            dados: { veiculos: [] },
            message: `NENHUM VEICULO ENCONTRADO PARA O DOCUMENTO ${estado.documento}.`
          });
          return;
        }

        // Página ainda carregando / sem tabela: aguarda próximo evento.
        if (!tabelaResultados()) return;

        // Soma os veículos desta página ao acumulado.
        const acumulado = estado.veiculos || [];
        const novos = lerPaginaAtual();
        estado.veiculos = acumulado.concat(novos);

        // Há próxima página? Navega para ela e continua acumulando.
        const prox = linkProxima();
        if (prox) {
          salvarEstado(estado);
          location.href = prox;
          return;
        }

        // Acabou: devolve a lista completa.
        finalizar(estado, {
          status: true,
          dados: { veiculos: estado.veiculos },
          message: `CONSULTA DO DOCUMENTO ${estado.documento} FINALIZADA (${estado.veiculos.length} veiculo(s)).`
        });
        return;
      }

      // Etapa 1 — busca
      if (ehPaginaBusca() && (!estado.etapa || estado.etapa === "busca")) {
        const campo = campoDocumento();
        const form = formConsulta();
        if (!campo || !form) {
          finalizar(estado, {
            status: false,
            message: "FORMULARIO DE CONSULTA DE VEICULOS NAO ENCONTRADO NA PAGINA."
          });
          return;
        }
        // Preenche o CPF/CNPJ (só dígitos — o campo aceita o número puro, como
        // fazia a Conectividade antiga: Set_Value_Input_Name do documento).
        setInput(campo, soDigitos(estado.documento));
        estado.etapa = "resultados";
        estado.veiculos = [];
        salvarEstado(estado);
        form.submit();
        return;
      }
    } catch (e) {
      finalizar(estado, { status: false, message: `ERRO AO LER A PAGINA: ${e.message}` });
    }
  }

  function iniciarDeTarefa(tarefa) {
    const estado = {
      idConsulta: tarefa.idConsulta,
      documento: tarefa.documento || "",
      etapa: "busca",
      veiculos: []
    };
    salvarEstado(estado);
    if (!ehPaginaBusca()) {
      location.href = URL_CONSULTA; // fallback: o background já costuma navegar
      return;
    }
    processar();
  }

  // ---- Entrada: pergunta a tarefa ao carregar -----------------------------

  chrome.runtime.onMessage.addListener((msg) => {
    if (msg && msg.acao === "consultar_veiculo_documento") {
      iniciarDeTarefa(msg); // caminho legado (sendMessage direto)
    }
  });

  try {
    chrome.runtime.sendMessage({ __pedir_tarefa: true, aceita: ["consultar_veiculo_documento"] }, (resp) => {
      if (chrome.runtime.lastError) { processar(); return; }
      const tarefa = resp && resp.tarefa;
      if (tarefa && tarefa.acao === "consultar_veiculo_documento") iniciarDeTarefa(tarefa);
      else processar();
    });
  } catch (_) {
    processar();
  }
})();

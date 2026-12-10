/**
 * veiculos.js — Operação 17: consulta os VEÍCULOS de um proprietário pelo
 * CNPJ/CPF, na tela /veiculos/consultar do Cronotacógrafo (Inmetro).
 *
 * Fluxo (mesmo modelo das outras operações):
 *   1. Ao carregar, pergunta ao background se há uma tarefa
 *      "consultar_veiculo_documento" para esta aba (__pedir_tarefa).
 *   2. Se houver, preenche o campo do documento, submete a busca e guarda o
 *      estado (sessionStorage) para retomar após o recarregamento.
 *   3. Na página de resultados, lê a tabela e devolve a LISTA de veículos ao
 *      background por runtime.sendMessage (idConsulta).
 *
 * ┌─────────────────────────────────────────────────────────────────────────┐
 * │ ATENÇÃO — SELETORES NÃO CONFIRMADOS                                        │
 * │ A tela /veiculos/consultar ainda NÃO foi calibrada a partir do HTML real. │
 * │ Os seletores abaixo são SUPOSIÇÕES baseadas no padrão de                  │
 * │ /selagens/consultar (CakePHP: #Gruveiculo_<campo>, form de consulta,      │
 * │ table.table-list-resultados). Ajustar quando o HTML real for enviado.     │
 * │ Os CANDIDATOS e fallbacks tentam cobrir variações até a calibração.       │
 * └─────────────────────────────────────────────────────────────────────────┘
 */
(() => {
  "use strict";

  const CHAVE_ESTADO = "__conectividade_veiculos__";
  const URL_CONSULTA = "https://cronotacografo.rbmlq.gov.br/veiculos/consultar";

  // ---- Utilidades ---------------------------------------------------------

  function limpar(s) {
    return (s || "").replace(/\s+/g, " ").trim();
  }

  function soDigitos(s) {
    return (s || "").replace(/\D+/g, "");
  }

  function salvarEstado(estado) {
    sessionStorage.setItem(CHAVE_ESTADO, JSON.stringify(estado));
  }

  function lerEstado() {
    try { return JSON.parse(sessionStorage.getItem(CHAVE_ESTADO)); }
    catch { return null; }
  }

  function limparEstado() {
    sessionStorage.removeItem(CHAVE_ESTADO);
  }

  function estaLogado() {
    if (window.CC && typeof window.CC.estaLogado === "function") return window.CC.estaLogado();
    return !!document.querySelector('a[href*="/usuarios/logout"]');
  }

  // ---- Detecção de página / campos (SUPOSIÇÕES a calibrar) ----------------

  // Campo onde se digita o CNPJ/CPF do proprietário. Tentamos vários
  // candidatos; o primeiro que existir é usado.
  function acharCampoDocumento() {
    const candidatos = [
      "#Gruveiculo_documento",
      "#Gruveiculo_cpfcnpj",
      "#Gruveiculo_cnpj",
      "#Gruveiculo_cpf",
      "#Veiculo_documento",
      "input[name*='documento']",
      "input[name*='cpf']",
      "input[name*='cnpj']"
    ];
    for (const sel of candidatos) {
      const el = document.querySelector(sel);
      if (el) return el;
    }
    return null;
  }

  // O form de consulta de veículos. Candidatos + fallback: o form que contém
  // o campo do documento.
  function acharFormConsulta(campoDoc) {
    const candidatos = [
      "form#VeiculoConsultarForm",
      "form#GruveiculoConsultarForm",
      "form[action*='/veiculos/consultar']"
    ];
    for (const sel of candidatos) {
      const el = document.querySelector(sel);
      if (el) return el;
    }
    return campoDoc ? campoDoc.closest("form") : null;
  }

  function ehPaginaBusca() {
    return !!acharCampoDocumento();
  }

  function ehPaginaResultados() {
    return !!document.querySelector("table.table-list-resultados, table.table-list, table.table");
  }

  function setInput(el, valor) {
    el.value = valor;
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
  }

  // ---- Leitura da tabela de resultados ------------------------------------
  // Lê a tabela de veículos. Como o layout exato não está confirmado, usamos
  // o CABEÇALHO da tabela para mapear as colunas por nome (placa, renavam,
  // chassi, marca, modelo, ano) — mais robusto do que índices fixos.
  function lerVeiculos() {
    const tabela =
      document.querySelector("table.table-list-resultados") ||
      document.querySelector("table.table-list") ||
      document.querySelector("table.table") ||
      document.querySelector("table");
    if (!tabela) return [];

    // Mapa coluna -> índice, a partir do <thead> (ou 1ª linha).
    const ths = [...tabela.querySelectorAll("thead th, tr th")];
    const indicePorNome = {};
    ths.forEach((th, i) => {
      const t = limpar(th.textContent).toLowerCase();
      if (/placa/.test(t) && indicePorNome.placa == null) indicePorNome.placa = i;
      else if (/renavam/.test(t) && indicePorNome.renavam == null) indicePorNome.renavam = i;
      else if (/chassi/.test(t) && indicePorNome.chassi == null) indicePorNome.chassi = i;
      else if (/marca/.test(t) && indicePorNome.marca == null) indicePorNome.marca = i;
      else if (/modelo/.test(t) && indicePorNome.modelo == null) indicePorNome.modelo = i;
      else if (/ano/.test(t) && indicePorNome.ano == null) indicePorNome.ano = i;
    });

    const linhas = [...tabela.querySelectorAll("tbody tr")].filter(
      (tr) => tr.querySelectorAll("td").length > 0
    );
    // Se não houver tbody, pega linhas de dados direto (pulando o cabeçalho).
    const linhasDados = linhas.length
      ? linhas
      : [...tabela.querySelectorAll("tr")].filter((tr) => tr.querySelectorAll("td").length > 0);

    const col = (tds, nome) =>
      indicePorNome[nome] != null && tds[indicePorNome[nome]]
        ? limpar(tds[indicePorNome[nome]].textContent)
        : "";

    const veiculos = [];
    for (const tr of linhasDados) {
      const tds = tr.querySelectorAll("td");
      const placa = col(tds, "placa");
      // Linha sem placa não é um veículo (pode ser linha de rodapé/paginação).
      if (!placa) continue;
      veiculos.push({
        placa,
        renavam: col(tds, "renavam"),
        chassi: col(tds, "chassi"),
        marca: col(tds, "marca"),
        modelo: col(tds, "modelo"),
        ano: col(tds, "ano")
      });
    }
    return veiculos;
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
        window.CCUI.mostrar("Consultando veículos no Inmetro…",
          estado.documento ? `Documento: ${estado.documento}` : "");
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
      // Etapa 2 — resultados
      if (estado.etapa === "resultados") {
        if (!ehPaginaResultados()) {
          // Pode ter voltado um alerta "nenhum resultado" ou a página ainda
          // está carregando. Se houver alerta conhecido, finaliza; senão espera.
          const alerta = document.querySelector(".alert .alert-heading, .alert-heading");
          if (alerta && /nenhum|não|nao/i.test(alerta.textContent || "")) {
            finalizar(estado, {
              status: true,
              dados: { veiculos: [] },
              message: `NENHUM VEICULO ENCONTRADO PARA O DOCUMENTO ${estado.documento}.`
            });
          }
          return;
        }
        const veiculos = lerVeiculos();
        finalizar(estado, {
          status: true,
          dados: { veiculos },
          message: `CONSULTA DO DOCUMENTO ${estado.documento} FINALIZADA (${veiculos.length} veiculo(s)).`
        });
        return;
      }

      // Etapa 1 — busca
      if (ehPaginaBusca() && (!estado.etapa || estado.etapa === "busca")) {
        const campoDoc = acharCampoDocumento();
        const form = acharFormConsulta(campoDoc);
        if (!campoDoc || !form) {
          finalizar(estado, {
            status: false,
            message: "FORMULARIO DE CONSULTA DE VEICULOS NAO ENCONTRADO NA PAGINA."
          });
          return;
        }
        // Preenche o documento (só dígitos; se a máscara do site exigir
        // formatação, calibrar aqui depois do HTML real).
        setInput(campoDoc, soDigitos(estado.documento));
        estado.etapa = "resultados";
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
      etapa: "busca"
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

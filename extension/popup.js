/**
 * popup.js — mostra ao cliente, na janelinha do ícone:
 *   1. se o native host (comunicação com o SGA) está conectado;
 *   2. se há uma aba logada no Cronotacógrafo;
 *   3. o progresso de uma consulta em lote (ex.: 30/120), quando houver.
 *
 * O popup abre ao clicar no ícone e fecha ao clicar fora (comportamento padrão
 * do Chrome). Enquanto está aberto, atualiza o progresso do lote de tempos em
 * tempos para acompanhar em tempo real.
 */

const BASE_URL = "https://cronotacografo.rbmlq.gov.br";

async function atualizarStatus() {
  // Status da sessão: existe alguma aba aberta no cronotacografo?
  try {
    const abas = await chrome.tabs.query({ url: `${BASE_URL}/*` });
    setBadge("badge-login", abas.length > 0, {
      ok: "conectado",
      off: "sem sessão"
    });
  } catch {
    setBadge("badge-login", false, { ok: "conectado", off: "sem sessão" });
  }

  // Status do host: pergunta ao background.
  try {
    const resp = await chrome.runtime.sendMessage({ __popup: "status_host" });
    setBadge("badge-host", !!(resp && resp.conectado), {
      ok: "conectado",
      off: "desconectado"
    });
  } catch {
    setBadge("badge-host", false, { ok: "conectado", off: "desconectado" });
  }
}

async function atualizarLote() {
  try {
    const resp = await chrome.runtime.sendMessage({ __pedir_progresso_lote: true });
    const p = resp && resp.progresso;
    const box = document.getElementById("lote");

    if (!p) {
      box.classList.remove("ativo"); // sem lote: esconde a seção
      return;
    }

    const pct = p.total > 0 ? Math.round((p.atual / p.total) * 100) : 0;
    document.getElementById("lote-contagem").textContent = `${p.atual}/${p.total} · ${pct}%`;
    document.getElementById("lote-placa").textContent = p.placa ? `Placa atual: ${p.placa}` : "";
    document.getElementById("lote-barra").style.width = `${pct}%`;
    box.classList.add("ativo");
  } catch {
    /* background ocupado; tenta de novo no próximo tick */
  }
}

/**
 * Atualiza um badge de status (pílula). Remove o estado "carregando" e aplica
 * ok/off, trocando também o texto do rótulo.
 */
function setBadge(id, ok, textos) {
  const el = document.getElementById(id);
  if (!el) return;
  el.classList.remove("ok", "off", "carregando");
  el.classList.add(ok ? "ok" : "off");
  const rotulo = el.querySelector(".rotulo");
  if (rotulo) rotulo.textContent = ok ? textos.ok : textos.off;
}

// Mostra a versão da extensão no rodapé (lida do manifest).
try {
  const v = chrome.runtime.getManifest().version;
  const el = document.getElementById("versao");
  if (el && v) el.textContent = v;
} catch { /* ignore */ }

// Primeira carga.
atualizarStatus();
atualizarLote();

// Enquanto o popup está aberto, atualiza o status e o progresso periodicamente.
setInterval(atualizarStatus, 2000);
setInterval(atualizarLote, 1000);

// ===========================================================================
// AJUDA — busca de passo a passo do SGA
// ===========================================================================
// O conteúdo vem de ajuda.json (embutido na extensão). Para adicionar/editar um
// passo a passo, basta editar esse arquivo — não precisa mexer neste código.
// A busca casa o termo digitado com o título e as palavras-chave de cada item.

let ITENS_AJUDA = [];

/** Normaliza texto para busca: minúsculas e sem acentos. */
function normalizar(s) {
  return (s || "")
    .toString()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .trim();
}

async function carregarAjuda() {
  try {
    const url = chrome.runtime.getURL("ajuda.json");
    const resp = await fetch(url);
    const dados = await resp.json();
    ITENS_AJUDA = Array.isArray(dados.itens) ? dados.itens : [];
  } catch (e) {
    ITENS_AJUDA = [];
  }
  // Com a lista carregada, renderiza conforme o termo atual (vazio = mostra tudo).
  const campo = document.getElementById("busca-ajuda");
  renderizarAjuda(campo ? campo.value : "");
}

/** Filtra os itens pelo termo (título + palavras-chave + passos). */
function filtrarItens(termo) {
  const t = normalizar(termo);
  if (!t) return ITENS_AJUDA;

  // Cada "palavra" digitada precisa casar em algum campo do item (AND entre
  // palavras) — assim "cancelar boleto" encontra o item de cancelar boleto.
  const termos = t.split(/\s+/).filter(Boolean);

  return ITENS_AJUDA.filter((item) => {
    const alvo = normalizar(
      [item.titulo, (item.palavras || []).join(" "), (item.passos || []).join(" ")].join(" ")
    );
    return termos.every((p) => alvo.includes(p));
  });
}

function renderizarAjuda(termo) {
  const lista = document.getElementById("ajuda-lista");
  if (!lista) return;

  const itens = filtrarItens(termo);
  lista.innerHTML = "";

  if (itens.length === 0) {
    const vazio = document.createElement("div");
    vazio.className = "ajuda-vazio";
    vazio.textContent = normalizar(termo)
      ? "Nenhum passo a passo encontrado para esse termo."
      : "Digite para pesquisar um passo a passo.";
    lista.appendChild(vazio);
    return;
  }

  for (const item of itens) {
    const box = document.createElement("div");
    box.className = "ajuda-item";

    const botao = document.createElement("button");
    botao.className = "ajuda-titulo";
    botao.type = "button";
    const rotulo = document.createElement("span");
    rotulo.textContent = item.titulo || "(sem título)";
    const seta = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    seta.setAttribute("class", "seta");
    seta.setAttribute("viewBox", "0 0 24 24");
    seta.setAttribute("width", "15");
    seta.setAttribute("height", "15");
    seta.setAttribute("fill", "none");
    seta.setAttribute("stroke", "currentColor");
    seta.setAttribute("stroke-width", "2.2");
    seta.setAttribute("stroke-linecap", "round");
    seta.setAttribute("stroke-linejoin", "round");
    seta.innerHTML = '<path d="M9 6l6 6-6 6"></path>';
    botao.appendChild(rotulo);
    botao.appendChild(seta);

    const passos = document.createElement("ol");
    passos.className = "ajuda-passos";
    for (const p of item.passos || []) {
      const li = document.createElement("li");
      li.textContent = p;
      passos.appendChild(li);
    }

    botao.addEventListener("click", () => {
      box.classList.toggle("aberto");
    });

    box.appendChild(botao);
    box.appendChild(passos);
    lista.appendChild(box);

    // Se houver busca ativa e um único resultado, já abre expandido (atalho útil).
    if (normalizar(termo) && itens.length === 1) box.classList.add("aberto");
  }
}

// Liga a caixa de busca.
(() => {
  const campo = document.getElementById("busca-ajuda");
  if (campo) {
    campo.addEventListener("input", (e) => renderizarAjuda(e.target.value));
  }
  carregarAjuda();
})();

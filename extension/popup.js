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

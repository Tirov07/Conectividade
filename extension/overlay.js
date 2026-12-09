/*
 * overlay.js — COVER de tela cheia da Conectividade Canadá.
 *
 * Enquanto a extensão trabalha (consulta / informar selagem / informar ensaio),
 * cobre TODA a aba do Cronotacógrafo com um painel da Canadá, para o cliente:
 *   - NÃO ver a extensão mexendo no site (campos sendo preenchidos, navegação);
 *   - ver claramente que algo está acontecendo ("Consultando…", "Informando…").
 *
 * Exposto em window.CCUI:
 *   CCUI.mostrar(titulo, subtitulo)   -> abre/atualiza o cover
 *   CCUI.atualizar(titulo, subtitulo) -> troca os textos
 *   CCUI.sucesso(msg)  -> estado final OK (some sozinho em ~2.2s)
 *   CCUI.erro(msg)     -> estado final erro (some sozinho em ~3.5s)
 *   CCUI.esconder()    -> remove o cover
 *
 * Sem libs externas nem arquivos (CSP-safe): logo desenhada em SVG inline.
 */
(() => {
  "use strict";
  if (window.CCUI) return;

  // Marca de versão: aparece no Console (F12) da aba do Cronotacógrafo.
  // Serve para CONFIRMAR que o Chrome carregou a versão NOVA do overlay
  // (fullscreen). Se não aparecer "overlay v2 (fullscreen)", a extensão ainda
  // está com a versão antiga em cache -> remover e recarregar.
  try {
    const _v = (chrome && chrome.runtime && chrome.runtime.getManifest)
      ? chrome.runtime.getManifest().version : "?";
    console.log("[Conectividade] overlay fullscreen carregado · v" + _v);
  } catch (_) {}

  const ID = "__cc_cover__";
  const VERMELHO = "#c01722";
  const VERMELHO_ESC = "#9b0f18";

  // Símbolo (folha estilizada) + nome, em SVG — não depende de nenhum arquivo.
  const LOGO_SVG = `
    <svg width="230" height="64" viewBox="0 0 230 64" fill="none" xmlns="http://www.w3.org/2000/svg" aria-label="Canadá Informática">
      <circle cx="30" cy="32" r="26" fill="#fff"/>
      <circle cx="30" cy="32" r="26" stroke="${VERMELHO}" stroke-width="2.5"/>
      <path fill="${VERMELHO}" d="M30 13l3.4 6.7 7.2-1.6-2.4 6.1 6 .8-4.7 4 3.3 5.2-6.6-1.1.2 6.1-3.6-3.6-3.6 3.6.2-6.1-6.6 1.1 3.3-5.2-4.7-4 6-.8-2.4-6.1 7.2 1.6z"/>
      <text x="68" y="40" font-family="Segoe UI, Arial, sans-serif" font-size="25" font-weight="700" fill="#2b2b2b">Canadá</text>
      <text x="68" y="40" font-family="Segoe UI, Arial, sans-serif" font-size="25" font-weight="700" fill="${VERMELHO}" dx="92">Info</text>
    </svg>`;

  function el() { return document.getElementById(ID); }

  function garantir() {
    let raiz = el();
    if (raiz) return raiz;

    raiz = document.createElement("div");
    raiz.id = ID;
    raiz.innerHTML = `
      <style>
        #${ID} {
          position: fixed !important;
          top: 0 !important; left: 0 !important; right: 0 !important; bottom: 0 !important;
          width: 100vw !important; height: 100vh !important;
          max-width: none !important; max-height: none !important;
          min-width: 0 !important; min-height: 0 !important;
          margin: 0 !important; padding: 0 !important;
          z-index: 2147483647 !important;
          background: linear-gradient(160deg, #ffffff 0%, #fbeced 55%, #f6dadb 100%) !important;
          display: flex !important; flex-direction: column !important;
          align-items: center !important; justify-content: center !important;
          gap: 26px !important; text-align: center !important;
          font-family: "Segoe UI", system-ui, -apple-system, Arial, sans-serif !important;
          color: #1f2937 !important; animation: ccFade .2s ease !important;
          -webkit-font-smoothing: antialiased;
          box-sizing: border-box !important;
        }
        @keyframes ccFade { from { opacity: 0; } to { opacity: 1; } }
        #${ID} .cc-faixa {
          position: absolute; top: 0; left: 0; right: 0; height: 6px;
          background: linear-gradient(90deg, ${VERMELHO}, ${VERMELHO_ESC});
        }
        #${ID} .cc-logo { margin-bottom: 4px; }
        #${ID} .cc-spin-wrap { position: relative; width: 84px; height: 84px; }
        #${ID} .cc-spin {
          width: 84px; height: 84px; border-radius: 50%;
          border: 6px solid rgba(192,23,34,.15); border-top-color: ${VERMELHO};
          animation: ccSpin .9s linear infinite;
        }
        @keyframes ccSpin { to { transform: rotate(360deg); } }
        #${ID} .cc-ico {
          position: absolute; inset: 0; display: grid; place-items: center;
          font-size: 34px; font-weight: 800; color: ${VERMELHO};
        }
        #${ID} .cc-titulo { font-size: 26px; font-weight: 700; letter-spacing: .3px; }
        #${ID} .cc-sub {
          font-size: 16px; color: #5b636e; max-width: 520px; line-height: 1.4;
          padding: 0 24px; word-break: break-word;
        }
        #${ID} .cc-rodape {
          position: absolute; bottom: 20px; left: 0; right: 0;
          font-size: 12px; color: #9aa1ab;
        }
        /* estados finais */
        #${ID}.cc-ok { background: linear-gradient(160deg,#ffffff,#e9f9ef 60%,#d8f3e3); }
        #${ID}.cc-ok .cc-faixa { background: linear-gradient(90deg,#16a34a,#15803d); }
        #${ID}.cc-ok .cc-spin { border: 6px solid #d8f3e3; border-top-color:#16a34a; animation: none; }
        #${ID}.cc-ok .cc-ico { color:#16a34a; }
        #${ID}.cc-err { background: linear-gradient(160deg,#ffffff,#fdeeee 60%,#fbdcdc); }
        #${ID}.cc-err .cc-faixa { background: linear-gradient(90deg,#e5484d,#b42318); }
        #${ID}.cc-err .cc-spin { border: 6px solid #fbdcdc; border-top-color:#e5484d; animation: none; }
        #${ID}.cc-err .cc-ico { color:#e5484d; }
      </style>
      <div class="cc-faixa"></div>
      <div class="cc-logo">${LOGO_SVG}</div>
      <div class="cc-spin-wrap">
        <div class="cc-spin"></div>
        <div class="cc-ico"></div>
      </div>
      <div>
        <div class="cc-titulo">Processando…</div>
        <div class="cc-sub"></div>
      </div>
      <div class="cc-rodape">Conectividade Canadá · Cronotacógrafo / Inmetro</div>
    `;
    (document.documentElement || document.body).appendChild(raiz);
    return raiz;
  }

  let timerAutoHide = null;

  function set(titulo, sub, estado) {
    const raiz = garantir();
    raiz.classList.remove("cc-ok", "cc-err");
    if (estado === "ok") raiz.classList.add("cc-ok");
    if (estado === "err") raiz.classList.add("cc-err");
    const t = raiz.querySelector(".cc-titulo");
    const s = raiz.querySelector(".cc-sub");
    const ico = raiz.querySelector(".cc-ico");
    if (t && titulo != null) t.textContent = titulo;
    if (s) s.textContent = sub || "";
    if (ico) ico.textContent = estado === "ok" ? "✓" : estado === "err" ? "!" : "";
    if (timerAutoHide) { clearTimeout(timerAutoHide); timerAutoHide = null; }
    // Trava a rolagem da página por baixo enquanto o cover está ativo.
    try { document.documentElement.style.overflow = "hidden"; } catch (_) {}
  }

  window.CCUI = {
    mostrar(titulo, sub) { set(titulo || "Processando…", sub, null); },
    atualizar(titulo, sub) { set(titulo, sub, null); },
    sucesso(msg) {
      set("Concluído", msg || "", "ok");
      timerAutoHide = setTimeout(() => this.esconder(), 2200);
    },
    erro(msg) {
      set("Não foi possível concluir", msg || "", "err");
      timerAutoHide = setTimeout(() => this.esconder(), 3500);
    },
    esconder() {
      const raiz = el();
      if (raiz) raiz.remove();
      try { document.documentElement.style.overflow = ""; } catch (_) {}
      if (timerAutoHide) { clearTimeout(timerAutoHide); timerAutoHide = null; }
    }
  };

  // Auto-cobertura ANTECIPADA: se há uma operação em andamento (estado salvo
  // no sessionStorage, que atravessa os recarregamentos de página), mostra o
  // cover IMEDIATAMENTE ao injetar este script — assim o cliente NÃO vê o site
  // "piscar" nem a extensão preenchendo campos entre uma etapa e outra.
  try {
    const emAndamento =
      sessionStorage.getItem("__conectividade_consulta__") ||
      sessionStorage.getItem("__conectividade_informar__") ||
      sessionStorage.getItem("__conectividade_ensaio__");
    if (emAndamento) {
      let titulo = "Processando…";
      if (sessionStorage.getItem("__conectividade_informar__")) titulo = "Informando selagem…";
      else if (sessionStorage.getItem("__conectividade_ensaio__")) titulo = "Informando ensaio…";
      else if (sessionStorage.getItem("__conectividade_consulta__")) titulo = "Consultando no Inmetro…";
      window.CCUI.mostrar(titulo, "");
    }
  } catch (_) { /* ignore */ }
})();

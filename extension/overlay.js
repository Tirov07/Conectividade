/*
 * overlay.js — COVER de tela cheia da Conectividade Canadá.
 *
 * Enquanto a extensão trabalha (consulta / informar selagem / informar ensaio),
 * cobre TODA a aba do Cronotacógrafo com um painel da Canadá, para o cliente:
 *   - NÃO ver a extensão mexendo no site (campos sendo preenchidos, navegação);
 *   - ver claramente que algo está acontecendo ("Consultando…", "Informando…").
 *
 * Design: fundo escurecido com blur + CARD central elevado (logo real da
 * Canadá, spinner, título e subtítulo). Estados de sucesso/erro.
 *
 * API window.CCUI:
 *   CCUI.mostrar(titulo, sub) / CCUI.atualizar(titulo, sub)
 *   CCUI.sucesso(msg) / CCUI.erro(msg) / CCUI.esconder()
 */
(() => {
  "use strict";
  if (window.CCUI) return;

  try {
    const _v = (chrome && chrome.runtime && chrome.runtime.getManifest)
      ? chrome.runtime.getManifest().version : "?";
    console.log("[Conectividade] overlay (card) carregado · v" + _v);
  } catch (_) {}

  const ID = "__cc_cover__";
  const VERMELHO = "#c01722";

  // Logo real da Canadá (empacotada na extensão, exposta via web_accessible_resources).
  let LOGO_URL = "";
  try { LOGO_URL = chrome.runtime.getURL("icons/logo_horizontal.png"); } catch (_) {}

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
          top:0 !important; left:0 !important; right:0 !important; bottom:0 !important;
          width:100vw !important; height:100vh !important;
          max-width:none !important; max-height:none !important;
          margin:0 !important; padding:0 !important;
          z-index: 2147483647 !important;
          display:flex !important; align-items:center !important; justify-content:center !important;
          background: rgba(24,20,22,.38) !important;
          -webkit-backdrop-filter: blur(6px); backdrop-filter: blur(6px);
          font-family: "Segoe UI", system-ui, -apple-system, Roboto, Arial, sans-serif !important;
          box-sizing:border-box !important; animation: ccFade .18s ease;
        }
        @keyframes ccFade { from { opacity:0 } to { opacity:1 } }
        #${ID} * { box-sizing:border-box; }

        #${ID} .cc-card {
          width: 380px; max-width: calc(100vw - 48px);
          background:#fff; border-radius:18px;
          box-shadow: 0 24px 60px rgba(0,0,0,.28), 0 6px 18px rgba(0,0,0,.14);
          overflow:hidden; animation: ccPop .22s cubic-bezier(.2,.8,.2,1);
        }
        @keyframes ccPop { from { opacity:0; transform: translateY(10px) scale(.98) } to { opacity:1; transform:none } }

        /* faixa superior com a marca */
        #${ID} .cc-top {
          background: linear-gradient(135deg, ${VERMELHO} 0%, #9b0f18 100%);
          padding: 20px; display:flex; align-items:center; justify-content:center;
          position:relative;
        }
        #${ID} .cc-top::after {
          content:""; position:absolute; inset:0;
          background: radial-gradient(120% 90% at 85% -20%, rgba(255,255,255,.18), transparent 60%);
        }
        #${ID} .cc-logo-pill {
          background:#fff; border-radius:999px; padding:8px 18px;
          display:inline-flex; align-items:center; box-shadow:0 3px 10px rgba(0,0,0,.18); z-index:1;
        }
        #${ID} .cc-logo-pill img { height:30px; width:auto; display:block; }
        #${ID} .cc-logo-fallback { font-size:18px; font-weight:800; color:${VERMELHO}; letter-spacing:.3px; }
        #${ID} .cc-logo-fallback span { color:#2b2b2b; }

        /* corpo */
        #${ID} .cc-body { padding: 28px 26px 26px; text-align:center; }
        #${ID} .cc-spin-wrap { width:56px; height:56px; margin: 0 auto 18px; position:relative; }
        #${ID} .cc-spin {
          width:56px; height:56px; border-radius:50%;
          border:5px solid rgba(192,23,34,.14); border-top-color:${VERMELHO};
          animation: ccSpin .85s linear infinite;
        }
        @keyframes ccSpin { to { transform: rotate(360deg) } }
        #${ID} .cc-ico { position:absolute; inset:0; display:grid; place-items:center; font-size:26px; font-weight:800; }
        #${ID} .cc-titulo { font-size:19px; font-weight:700; color:#1f2937; }
        #${ID} .cc-sub { font-size:13.5px; color:#6b7280; margin-top:6px; line-height:1.45; word-break:break-word; }

        /* barra indeterminada no rodapé do card */
        #${ID} .cc-bar { height:4px; background:#f0f0f3; overflow:hidden; }
        #${ID} .cc-bar-i {
          height:100%; width:38%;
          background: linear-gradient(90deg, transparent, ${VERMELHO}, transparent);
          animation: ccSlide 1.15s ease-in-out infinite;
        }
        @keyframes ccSlide { 0% { transform: translateX(-130%) } 100% { transform: translateX(330%) } }
        /* barra DETERMINADA (lote): cor sólida, largura = progresso */
        #${ID} .cc-bar-i.cc-bar-det {
          background: linear-gradient(90deg, ${VERMELHO}, #e23744) !important;
          transition: width .35s ease;
        }

        /* estados finais */
        #${ID}.cc-ok  .cc-top { background: linear-gradient(135deg,#16a34a,#15803d); }
        #${ID}.cc-ok  .cc-spin { border:5px solid #dcfce7; border-top-color:#16a34a; animation:none; }
        #${ID}.cc-ok  .cc-ico { color:#16a34a; }
        #${ID}.cc-ok  .cc-bar-i { animation:none; width:100%; background:#16a34a; }
        #${ID}.cc-err .cc-top { background: linear-gradient(135deg,#e5484d,#b42318); }
        #${ID}.cc-err .cc-spin { border:5px solid #fde8e8; border-top-color:#e5484d; animation:none; }
        #${ID}.cc-err .cc-ico { color:#e5484d; }
        #${ID}.cc-err .cc-bar-i { animation:none; width:100%; background:#e5484d; }
      </style>
      <div class="cc-card">
        <div class="cc-top">
          <span class="cc-logo-pill">
            ${LOGO_URL
              ? `<img src="${LOGO_URL}" alt="Canadá Informática" />`
              : `<span class="cc-logo-fallback">Canadá <span>Informática</span></span>`}
          </span>
        </div>
        <div class="cc-body">
          <div class="cc-spin-wrap">
            <div class="cc-spin"></div>
            <div class="cc-ico"></div>
          </div>
          <div class="cc-titulo">Processando…</div>
          <div class="cc-sub"></div>
        </div>
        <div class="cc-bar"><div class="cc-bar-i"></div></div>
      </div>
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
    try { document.documentElement.style.overflow = "hidden"; } catch (_) {}
  }

  window.CCUI = {
    mostrar(titulo, sub) { barraIndeterminada(); set(titulo || "Processando…", sub, null); },
    atualizar(titulo, sub) { set(titulo, sub, null); },
    /**
     * Modo LOTE: mostra "Consultando lote" + contagem (14/36) + barra de
     * progresso DETERMINADA. Não finaliza entre as placas.
     */
    progresso(atual, total, placa) {
      const pct = total > 0 ? Math.round((atual / total) * 100) : 0;
      const sub = (placa ? `Placa: ${placa}` : "") +
        (placa ? "  ·  " : "") + `${atual}/${total} (${pct}%)`;
      set("Consultando lote no Inmetro…", sub, null);
      barraDeterminada(pct);
    },
    sucesso(msg) { barraIndeterminada(); set("Concluído", msg || "", "ok"); timerAutoHide = setTimeout(() => this.esconder(), 2200); },
    erro(msg) { barraIndeterminada(); set("Não foi possível concluir", msg || "", "err"); timerAutoHide = setTimeout(() => this.esconder(), 3500); },
    esconder() {
      const raiz = el();
      if (raiz) raiz.remove();
      try { document.documentElement.style.overflow = ""; } catch (_) {}
      if (timerAutoHide) { clearTimeout(timerAutoHide); timerAutoHide = null; }
    }
  };

  // Alterna a barra entre indeterminada (animada) e determinada (largura = %).
  function barraIndeterminada() {
    const b = el() && el().querySelector(".cc-bar-i");
    if (!b) return;
    b.style.animation = "";
    b.style.width = "";
    b.classList.remove("cc-bar-det");
  }
  function barraDeterminada(pct) {
    const b = garantir().querySelector(".cc-bar-i");
    if (!b) return;
    b.classList.add("cc-bar-det");
    b.style.animation = "none";
    b.style.width = Math.max(0, Math.min(100, pct)) + "%";
  }

  // Auto-cobertura ANTECIPADA: se há operação em andamento (estado no
  // sessionStorage, que atravessa os recarregamentos), cobre imediatamente ao
  // injetar o script — assim o cliente não vê o site "piscar" entre as etapas.
  try {
    const temConsulta = sessionStorage.getItem("__conectividade_consulta__");
    const temInformar = sessionStorage.getItem("__conectividade_informar__");
    const temEnsaio = sessionStorage.getItem("__conectividade_ensaio__");
    if (temConsulta || temInformar || temEnsaio) {
      const titulo = temInformar ? "Informando selagem…"
        : temEnsaio ? "Informando ensaio…"
        : "Consultando no Inmetro…";
      window.CCUI.mostrar(titulo, "");
    }
  } catch (_) {}
})();

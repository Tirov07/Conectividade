/*
 * overlay.js — Indicador visual "processando" da Conectividade Canadá.
 *
 * Mostra um painel flutuante na aba do Cronotacógrafo enquanto a extensão
 * trabalha (consulta, informar selagem, informar ensaio), para o cliente ver
 * que ALGO está acontecendo e não achar que o SGA travou.
 *
 * Exposto em window.CCUI:
 *   CCUI.mostrar(titulo, subtitulo)  -> abre/atualiza o painel
 *   CCUI.atualizar(titulo, subtitulo)-> troca os textos
 *   CCUI.sucesso(msg) / CCUI.erro(msg) -> estado final (some sozinho em ~2.5s)
 *   CCUI.esconder()                  -> remove o painel
 *
 * Sem libs externas (CSP). Tudo via DOM + CSS inline.
 */
(() => {
  "use strict";
  if (window.CCUI) return; // já injetado

  const ID = "__cc_overlay__";
  const VERMELHO = "#c01722";

  function el() {
    return document.getElementById(ID);
  }

  function garantir() {
    let raiz = el();
    if (raiz) return raiz;

    raiz = document.createElement("div");
    raiz.id = ID;
    raiz.setAttribute("data-cc", "overlay");
    raiz.innerHTML = `
      <style>
        #${ID} {
          position: fixed; top: 18px; right: 18px; z-index: 2147483647;
          width: 300px; background: #fff; color: #1f2937;
          font-family: "Segoe UI", system-ui, Arial, sans-serif;
          border: 1px solid #eceef1; border-radius: 14px;
          box-shadow: 0 10px 30px rgba(16,24,40,.18), 0 2px 8px rgba(16,24,40,.12);
          overflow: hidden; animation: ccIn .25s ease;
        }
        @keyframes ccIn { from { opacity: 0; transform: translateY(-8px); } to { opacity: 1; transform: none; } }
        #${ID} .cc-top {
          background: linear-gradient(135deg, ${VERMELHO}, #9b0f18);
          color: #fff; padding: 10px 14px; display: flex; align-items: center; gap: 9px;
          font-size: 12.5px; font-weight: 700; letter-spacing:.2px;
        }
        #${ID} .cc-top .cc-dot {
          width: 8px; height: 8px; border-radius: 50%; background:#fff;
          box-shadow: 0 0 0 0 rgba(255,255,255,.7); animation: ccPulse 1.4s infinite;
        }
        @keyframes ccPulse {
          0% { box-shadow: 0 0 0 0 rgba(255,255,255,.6); }
          70% { box-shadow: 0 0 0 8px rgba(255,255,255,0); }
          100% { box-shadow: 0 0 0 0 rgba(255,255,255,0); }
        }
        #${ID} .cc-body { padding: 14px; display: flex; align-items: center; gap: 12px; }
        #${ID} .cc-spin {
          width: 26px; height: 26px; flex: 0 0 26px; border-radius: 50%;
          border: 3px solid #f0f0f3; border-top-color: ${VERMELHO};
          animation: ccSpin .8s linear infinite;
        }
        @keyframes ccSpin { to { transform: rotate(360deg); } }
        #${ID} .cc-texto { min-width: 0; }
        #${ID} .cc-titulo { font-size: 13.5px; font-weight: 600; }
        #${ID} .cc-sub { font-size: 12px; color: #6b7280; margin-top: 2px; word-break: break-word; }
        #${ID} .cc-barra { height: 3px; background: #f0f0f3; overflow: hidden; }
        #${ID} .cc-barra-i {
          height: 100%; width: 40%;
          background: linear-gradient(90deg, transparent, ${VERMELHO}, transparent);
          animation: ccSlide 1.1s ease-in-out infinite;
        }
        @keyframes ccSlide { 0% { transform: translateX(-120%);} 100% { transform: translateX(320%);} }
        /* estados finais */
        #${ID}.cc-ok .cc-spin { border: 3px solid #dcfce7; border-top-color: #16a34a; animation: none; position: relative; }
        #${ID}.cc-ok .cc-spin::after { content: "✓"; position:absolute; inset:0; display:grid; place-items:center; color:#16a34a; font-weight:700; font-size:15px; }
        #${ID}.cc-ok .cc-top { background: linear-gradient(135deg,#16a34a,#15803d); }
        #${ID}.cc-ok .cc-barra-i { animation: none; width:100%; background:#16a34a; }
        #${ID}.cc-err .cc-spin { border: 3px solid #fde8e8; border-top-color:#e5484d; animation:none; position:relative; }
        #${ID}.cc-err .cc-spin::after { content: "!"; position:absolute; inset:0; display:grid; place-items:center; color:#e5484d; font-weight:800; font-size:15px; }
        #${ID}.cc-err .cc-top { background: linear-gradient(135deg,#e5484d,#b42318); }
        #${ID}.cc-err .cc-barra-i { animation:none; width:100%; background:#e5484d; }
      </style>
      <div class="cc-top"><span class="cc-dot"></span><span class="cc-top-txt">Conectividade Canadá</span></div>
      <div class="cc-body">
        <div class="cc-spin"></div>
        <div class="cc-texto">
          <div class="cc-titulo"></div>
          <div class="cc-sub"></div>
        </div>
      </div>
      <div class="cc-barra"><div class="cc-barra-i"></div></div>
    `;
    (document.body || document.documentElement).appendChild(raiz);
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
    const top = raiz.querySelector(".cc-top-txt");
    if (t && titulo != null) t.textContent = titulo;
    if (s) s.textContent = sub || "";
    if (top) top.textContent = estado === "ok" ? "Concluído" : estado === "err" ? "Atenção" : "Conectividade Canadá";
    if (timerAutoHide) { clearTimeout(timerAutoHide); timerAutoHide = null; }
  }

  window.CCUI = {
    mostrar(titulo, sub) { set(titulo || "Processando…", sub, null); },
    atualizar(titulo, sub) { set(titulo, sub, null); },
    sucesso(msg) {
      set("Concluído", msg || "", "ok");
      timerAutoHide = setTimeout(() => this.esconder(), 2500);
    },
    erro(msg) {
      set("Não foi possível concluir", msg || "", "err");
      timerAutoHide = setTimeout(() => this.esconder(), 3500);
    },
    esconder() {
      const raiz = el();
      if (raiz) raiz.remove();
      if (timerAutoHide) { clearTimeout(timerAutoHide); timerAutoHide = null; }
    }
  };
})();

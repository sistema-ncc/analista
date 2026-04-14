/**
 * Fluxo em duas etapas:
 * 1) Tela BU E&E → INICIAR: libera o shell e mostra "Seja bem-vindo" ao lado da barra lateral.
 * 2) Setor → Engenharia: exibe o formulário (conteúdo RACT).
 */
(function () {
  function reduceMotion() {
    return window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  }

  function qs(sel, root) {
    return (root || document).querySelector(sel);
  }

  function qsa(sel, root) {
    return Array.prototype.slice.call((root || document).querySelectorAll(sel));
  }

  function setExpanded(btn, expanded) {
    if (!btn) return;
    btn.setAttribute("aria-expanded", expanded ? "true" : "false");
  }

  function setPressed(btn, pressed) {
    if (!btn) return;
    btn.setAttribute("aria-pressed", pressed ? "true" : "false");
    btn.title = pressed ? "Soltar menu" : "Fixar menu";
  }

  function closeOtherSubmenus(currentRoot) {
    qsa(".menu-item-submenu.submenu-open").forEach(function (li) {
      if (currentRoot && li === currentRoot) return;
      li.classList.remove("submenu-open");
      var btn = li.querySelector(":scope > .menu-parent");
      setExpanded(btn, false);
    });
  }

  function toggleSubmenu(li) {
    if (!li) return;
    var btn = li.querySelector(":scope > .menu-parent");
    var willOpen = !li.classList.contains("submenu-open");
    closeOtherSubmenus(li);
    li.classList.toggle("submenu-open", willOpen);
    setExpanded(btn, willOpen);
  }

  function setActiveShortcut(btn) {
    qsa(".submenu-link.is-active").forEach(function (b) {
      b.classList.remove("is-active");
    });
    if (btn) btn.classList.add("is-active");
  }

  function initSidebarUi() {
    var rail = document.getElementById("sidebar-rail");
    var pinBtn = document.getElementById("sidebar-toggle");
    if (!rail || !pinBtn) return;

    // Persistência simples por sessão (não grava no disco)
    var pinned = rail.classList.contains("sidebar-rail--pinned");
    setPressed(pinBtn, pinned);

    pinBtn.addEventListener("click", function () {
      pinned = !rail.classList.contains("sidebar-rail--pinned");
      rail.classList.toggle("sidebar-rail--pinned", pinned);
      setPressed(pinBtn, pinned);
    });

    // Submenus por clique (com aria-expanded)
    qsa(".menu-item-submenu").forEach(function (li) {
      var btn = li.querySelector(":scope > .menu-parent");
      if (!btn) return;
      btn.addEventListener("click", function (e) {
        // Se o clique veio do botão, tratamos como toggle do submenu.
        e.preventDefault();
        toggleSubmenu(li);
      });
    });

    // Fechar submenus com ESC
    document.addEventListener("keydown", function (e) {
      if (e.key !== "Escape") return;
      closeOtherSubmenus(null);
    });
  }

  function desbloquearShell() {
    document.body.classList.add("app-unlocked");
    var shell = document.getElementById("app-shell");
    if (shell) {
      shell.setAttribute("aria-hidden", "false");
    }
  }

  function fecharWelcomeOverlay() {
    var welcome = document.getElementById("welcome-screen");
    if (welcome) {
      welcome.classList.add("welcome-screen--hidden");
      welcome.setAttribute("aria-hidden", "true");
    }
  }

  function mostrarSoBoasVindas() {
    var pBV = document.getElementById("painel-boas-vindas");
    var pCont = document.getElementById("painel-conteudo-engenharia");
    if (pBV) {
      pBV.classList.remove("content-panel--escondido");
      pBV.setAttribute("aria-hidden", "false");
    }
    if (pCont) {
      pCont.classList.add("content-panel--escondido");
      pCont.setAttribute("aria-hidden", "true");
    }
  }

  function mostrarConteudoEngenharia() {
    var pBV = document.getElementById("painel-boas-vindas");
    var pCont = document.getElementById("painel-conteudo-engenharia");
    if (pBV) {
      pBV.classList.add("content-panel--escondido");
      pBV.setAttribute("aria-hidden", "true");
    }
    if (pCont) {
      pCont.classList.remove("content-panel--escondido");
      pCont.setAttribute("aria-hidden", "false");
    }
    var el = document.getElementById("sect-ract");
    if (el) {
      el.scrollIntoView({ behavior: reduceMotion() ? "auto" : "smooth", block: "start" });
    }
  }

  function ativarAbaFormulario(tabId) {
    if (typeof window.ractAtivarFormTab === "function") {
      window.ractAtivarFormTab(tabId);
    } else {
      requestAnimationFrame(function () {
        if (typeof window.ractAtivarFormTab === "function") {
          window.ractAtivarFormTab(tabId);
        }
      });
    }
  }

  /** Botão INICIAR na tela inicial BU E&E */
  function entrarPelaTelaInicial() {
    desbloquearShell();
    fecharWelcomeOverlay();
    mostrarSoBoasVindas();
    var pBV = document.getElementById("painel-boas-vindas");
    if (pBV) {
      pBV.scrollIntoView({ behavior: reduceMotion() ? "auto" : "smooth", block: "start" });
    }
  }

  /**
   * Engenharia no menu Setor (sem aba específica = mantém Solicitante).
   * Com tabId, abre o formulário já na aba correspondente.
   */
  function abrirEngenhariaDoMenu(tabId) {
    desbloquearShell();
    fecharWelcomeOverlay();
    mostrarConteudoEngenharia();
    if (tabId) {
      ativarAbaFormulario(tabId);
    }
  }

  function wire() {
    initSidebarUi();
    document.getElementById("btn-entrar-engenharia")?.addEventListener("click", entrarPelaTelaInicial);
    document.getElementById("menu-engenharia-btn")?.addEventListener("click", function () {
      abrirEngenhariaDoMenu(null);
    });
    document.querySelectorAll(".submenu-link--atalho[data-ract-tab]").forEach(function (btn) {
      btn.addEventListener("click", function () {
        var tab = btn.getAttribute("data-ract-tab");
        setActiveShortcut(btn);
        abrirEngenhariaDoMenu(tab);
      });
    });
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", wire);
  } else {
    wire();
  }
})();

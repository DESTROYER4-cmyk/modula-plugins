/**
 * Modula — Logique applicative du catalogue de plugins
 * ====================================================
 * Lit dynamiquement les données depuis plugins.js (SITE_CONFIG, FILTER_OPTIONS,
 * PLUGINS_DATA, UPCOMING_ROADMAP).
 */

(function () {
  "use strict";

  const THEME_STORAGE_KEY = "modula-theme-preference";

  // État local de l'application
  const state = {
    activeFilter: "all",
    searchQuery: "",
    activePlugin: null,
    lastFocusedElement: null
  };

  // Références DOM
  const els = {
    html: document.documentElement,
    navbar: document.getElementById("navbar"),
    navLinks: document.getElementById("nav-links"),
    mobileMenuToggle: document.getElementById("mobile-menu-toggle"),
    themeToggle: document.getElementById("theme-toggle"),
    themeLabel: document.getElementById("theme-label"),
    statPluginsCount: document.getElementById("stat-plugins-count"),
    filterBar: document.getElementById("filter-bar"),
    searchInput: document.getElementById("plugin-search"),
    searchClear: document.getElementById("search-clear"),
    catalogCounter: document.getElementById("catalog-counter"),
    pluginsGrid: document.getElementById("plugins-grid"),
    emptyState: document.getElementById("empty-state"),
    resetFiltersBtn: document.getElementById("reset-filters-btn"),
    roadmapList: document.getElementById("roadmap-list"),
    requestCustomBtn: document.getElementById("request-custom-btn"),
    notifyProBtn: document.getElementById("notify-pro-btn"),
    contactEmailLink: document.getElementById("contact-email-link"),
    contactForm: document.getElementById("contact-form"),
    contactName: document.getElementById("contact-name"),
    contactEmail: document.getElementById("contact-email"),
    contactSubject: document.getElementById("contact-subject"),
    contactPlugin: document.getElementById("contact-plugin"),
    contactMessage: document.getElementById("contact-message"),
    errorName: document.getElementById("error-name"),
    errorEmail: document.getElementById("error-email"),
    errorMessage: document.getElementById("error-message"),
    formFeedback: document.getElementById("form-feedback"),
    footerYear: document.getElementById("footer-year"),
    // Modale
    modal: document.getElementById("plugin-modal"),
    modalClose: document.getElementById("modal-close"),
    modalImage: document.getElementById("modal-image"),
    modalPriceBadge: document.getElementById("modal-price-badge"),
    modalVersion: document.getElementById("modal-version"),
    modalCategory: document.getElementById("modal-category"),
    modalUpdated: document.getElementById("modal-updated"),
    modalFilesize: document.getElementById("modal-filesize"),
    modalTitle: document.getElementById("modal-title"),
    modalTagline: document.getElementById("modal-tagline"),
    modalDescription: document.getElementById("modal-description"),
    modalFeatures: document.getElementById("modal-features"),
    modalRequirements: document.getElementById("modal-requirements"),
    modalCompatibility: document.getElementById("modal-compatibility"),
    modalSupportBtn: document.getElementById("modal-support-btn"),
    modalDownloadBtn: document.getElementById("modal-download-btn"),
    modalDownloadLabel: document.getElementById("modal-download-label"),
    toastContainer: document.getElementById("toast-container")
  };

  /* --------------------------------------------------------------------------
     Initialisation
     -------------------------------------------------------------------------- */
  function init() {
    applyConfig();
    initTheme();
    initNavbar();
    renderFilters();
    renderPlugins();
    renderRoadmap();
    populateContactPlugins();
    bindEvents();
  }

  function applyConfig() {
    if (typeof SITE_CONFIG !== "undefined") {
      if (els.footerYear) {
        els.footerYear.textContent = String(SITE_CONFIG.copyrightYear || new Date().getFullYear());
      }
      if (els.contactEmailLink && SITE_CONFIG.contactEmail) {
        els.contactEmailLink.textContent = SITE_CONFIG.contactEmail;
        els.contactEmailLink.href = "mailto:" + SITE_CONFIG.contactEmail;
      }
    }
    if (els.statPluginsCount) {
      els.statPluginsCount.textContent = String(PLUGINS_DATA.length);
    }
  }

  /* --------------------------------------------------------------------------
     Thème Sombre / Clair
     -------------------------------------------------------------------------- */
  function initTheme() {
    let saved = null;
    try {
      saved = window.localStorage.getItem(THEME_STORAGE_KEY);
    } catch (_err) {
      saved = null;
    }
    const defaultTheme = (typeof SITE_CONFIG !== "undefined" && SITE_CONFIG.defaultTheme) || "dark";
    const initial = saved === "light" || saved === "dark" ? saved : defaultTheme;
    setTheme(initial, false);
  }

  function setTheme(theme, persist) {
    els.html.setAttribute("data-theme", theme);
    const metaTheme = document.querySelector('meta[name="theme-color"]');
    if (metaTheme) {
      metaTheme.setAttribute("content", theme === "dark" ? "#060912" : "#F5F7FC");
    }
    if (els.themeLabel) {
      els.themeLabel.textContent = theme === "dark" ? "Clair" : "Sombre";
    }
    if (els.themeToggle) {
      const nextLabel = theme === "dark" ? "Activer le mode clair" : "Activer le mode sombre";
      els.themeToggle.setAttribute("aria-label", nextLabel);
      els.themeToggle.setAttribute("title", nextLabel);
    }
    if (persist) {
      try {
        window.localStorage.setItem(THEME_STORAGE_KEY, theme);
      } catch (_err) {
        // Ignoré si le stockage local est désactivé
      }
    }
  }

  function toggleTheme() {
    const current = els.html.getAttribute("data-theme") === "light" ? "light" : "dark";
    setTheme(current === "dark" ? "light" : "dark", true);
  }

  /* --------------------------------------------------------------------------
     Navigation & scroll spy
     -------------------------------------------------------------------------- */
  function initNavbar() {
    const onScroll = () => {
      if (window.scrollY > 12) {
        els.navbar.classList.add("scrolled");
      } else {
        els.navbar.classList.remove("scrolled");
      }
      updateActiveNavLink();
    };
    window.addEventListener("scroll", onScroll, { passive: true });
    onScroll();
  }

  function updateActiveNavLink() {
    const sections = ["accueil", "plugins", "a-propos", "contact"];
    const scrollPos = window.scrollY + 140;
    let currentId = "accueil";

    sections.forEach((id) => {
      const section = document.getElementById(id);
      if (section && section.offsetTop <= scrollPos) {
        currentId = id;
      }
    });

    const links = els.navLinks.querySelectorAll(".nav-link");
    links.forEach((link) => {
      const href = link.getAttribute("href");
      link.classList.toggle("active", href === "#" + currentId);
    });
  }

  function toggleMobileMenu(forceState) {
    const isOpen =
      typeof forceState === "boolean"
        ? forceState
        : els.mobileMenuToggle.getAttribute("aria-expanded") !== "true";
    els.mobileMenuToggle.setAttribute("aria-expanded", String(isOpen));
    els.mobileMenuToggle.setAttribute(
      "aria-label",
      isOpen ? "Fermer le menu de navigation" : "Ouvrir le menu de navigation"
    );
    els.navLinks.classList.toggle("open", isOpen);
  }

  /* --------------------------------------------------------------------------
     Filtres & Recherche
     -------------------------------------------------------------------------- */
  function countForFilter(filter) {
    if (filter.type === "all") return PLUGINS_DATA.length;
    if (filter.type === "category") {
      return PLUGINS_DATA.filter((p) => p.category === filter.id).length;
    }
    if (filter.id === "free") {
      return PLUGINS_DATA.filter((p) => !p.isPro).length;
    }
    if (filter.id === "pro") {
      return PLUGINS_DATA.filter((p) => p.isPro).length;
    }
    return 0;
  }

  function renderFilters() {
    els.filterBar.innerHTML = "";
    let dividerInserted = false;
    FILTER_OPTIONS.forEach((filter) => {
      // Séparateur visuel discret entre catégories et filtre tarifaire (Gratuit / Pro)
      if (!dividerInserted && filter.type === "pricing") {
        dividerInserted = true;
        const divider = document.createElement("span");
        divider.className = "filter-divider";
        divider.setAttribute("aria-hidden", "true");
        els.filterBar.appendChild(divider);
      }

      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "filter-btn" + (state.activeFilter === filter.id ? " active" : "");
      btn.dataset.filterId = filter.id;
      btn.setAttribute("role", "tab");
      btn.setAttribute("aria-selected", String(state.activeFilter === filter.id));

      const labelSpan = document.createElement("span");
      labelSpan.textContent = filter.label;

      const countSpan = document.createElement("span");
      countSpan.className = "filter-count";
      countSpan.textContent = String(countForFilter(filter));

      btn.appendChild(labelSpan);
      btn.appendChild(countSpan);

      btn.addEventListener("click", () => {
        state.activeFilter = filter.id;
        updateFilterButtons();
        renderPlugins();
      });

      els.filterBar.appendChild(btn);
    });
  }

  function updateFilterButtons() {
    const buttons = els.filterBar.querySelectorAll(".filter-btn");
    buttons.forEach((btn) => {
      const isActive = btn.dataset.filterId === state.activeFilter;
      btn.classList.toggle("active", isActive);
      btn.setAttribute("aria-selected", String(isActive));
    });
  }

  function normalizeText(value) {
    return String(value || "")
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "");
  }

  function getFilteredPlugins() {
    const query = normalizeText(state.searchQuery.trim());

    return PLUGINS_DATA.filter((plugin) => {
      // Filtre catégorie / tarif
      if (state.activeFilter !== "all") {
        if (state.activeFilter === "free" && plugin.isPro) return false;
        if (state.activeFilter === "pro" && !plugin.isPro) return false;
        if (
          state.activeFilter !== "free" &&
          state.activeFilter !== "pro" &&
          plugin.category !== state.activeFilter
        ) {
          return false;
        }
      }

      // Recherche en temps réel
      if (query) {
        const haystack = normalizeText(
          [
            plugin.name,
            plugin.tagline,
            plugin.category,
            plugin.pricing,
            plugin.version,
            plugin.compatibility,
            plugin.shortDescription,
            plugin.fullDescription,
            ...(plugin.features || [])
          ].join(" ")
        );
        return haystack.includes(query);
      }

      return true;
    });
  }

  /* --------------------------------------------------------------------------
     Rendu des cartes du catalogue
     -------------------------------------------------------------------------- */
  function renderPlugins() {
    const filtered = getFilteredPlugins();
    els.pluginsGrid.innerHTML = "";

    const countText =
      filtered.length <= 1
        ? filtered.length + " plugin affiché"
        : filtered.length + " plugins affichés";
    els.catalogCounter.textContent = countText;

    if (filtered.length === 0) {
      els.emptyState.hidden = false;
      return;
    }

    els.emptyState.hidden = true;

    filtered.forEach((plugin, index) => {
      const card = document.createElement("article");
      card.className = "plugin-card";
      card.style.animationDelay = Math.min(index * 45, 220) + "ms";
      card.tabIndex = 0;
      card.setAttribute("role", "button");
      card.setAttribute("aria-label", "Voir les détails de " + plugin.name);

      const badgeClass = plugin.isPro ? "badge badge-pro" : "badge badge-free";

      card.innerHTML = `
        <div class="card-media">
          <img src="${escapeAttr(plugin.image)}" alt="${escapeAttr(plugin.imageAlt || plugin.name)}" loading="lazy">
          <div class="card-media-badges">
            <span class="${badgeClass}">${escapeHtml(plugin.pricing)}</span>
            <span class="version-pill">${escapeHtml(plugin.version)}</span>
          </div>
        </div>
        <div class="card-body">
          <div class="card-meta">
            <span class="category-label">${escapeHtml(plugin.category)}</span>
            <span class="card-downloads" title="Nombre de téléchargements">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
                <polyline points="7 10 12 15 17 10"></polyline>
                <line x1="12" y1="15" x2="12" y2="3"></line>
              </svg>
              ${escapeHtml(plugin.downloads)}
            </span>
          </div>
          <h3 class="card-title">${escapeHtml(plugin.name)}</h3>
          <p class="card-description">${escapeHtml(plugin.shortDescription)}</p>
          <div class="card-footer">
            <span class="card-compat" title="${escapeAttr(plugin.compatibility)}">${escapeHtml(plugin.compatibility)}</span>
            <button type="button" class="card-details-btn" data-plugin-id="${escapeAttr(plugin.id)}">
              <span>Voir les détails</span>
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <path d="M5 12h14M12 5l7 7-7 7"></path>
              </svg>
            </button>
          </div>
        </div>
      `;

      // Ouvrir la modale au clic sur la carte ou le bouton
      card.addEventListener("click", (event) => {
        if (event.target.closest(".card-details-btn")) {
          event.stopPropagation();
        }
        openModal(plugin);
      });

      card.addEventListener("keydown", (event) => {
        if (event.key === "Enter" || event.key === " ") {
          event.preventDefault();
          openModal(plugin);
        }
      });

      els.pluginsGrid.appendChild(card);
    });
  }

  /* --------------------------------------------------------------------------
     Rendu de la feuille de route (Section Sur mesure / Pro)
     -------------------------------------------------------------------------- */
  function renderRoadmap() {
    if (!els.roadmapList || typeof UPCOMING_ROADMAP === "undefined") return;
    els.roadmapList.innerHTML = "";
    UPCOMING_ROADMAP.forEach((item) => {
      const el = document.createElement("div");
      el.className = "roadmap-item";
      el.innerHTML = `
        <div class="roadmap-item-top">
          <strong>${escapeHtml(item.name)}</strong>
          <span class="roadmap-eta">${escapeHtml(item.eta)}</span>
        </div>
        <p>${escapeHtml(item.summary)}</p>
      `;
      els.roadmapList.appendChild(el);
    });
  }

  function populateContactPlugins() {
    if (!els.contactPlugin) return;
    PLUGINS_DATA.forEach((plugin) => {
      const option = document.createElement("option");
      option.value = plugin.id;
      option.textContent = plugin.name + " (" + plugin.version + ")";
      els.contactPlugin.appendChild(option);
    });
  }

  /* --------------------------------------------------------------------------
     Fenêtre modale de détails
     -------------------------------------------------------------------------- */
  function openModal(plugin) {
    state.activePlugin = plugin;
    state.lastFocusedElement = document.activeElement;

    els.modalImage.src = plugin.image;
    els.modalImage.alt = plugin.imageAlt || plugin.name;
    els.modalPriceBadge.textContent = plugin.pricing;
    els.modalPriceBadge.className = plugin.isPro ? "badge badge-pro" : "badge badge-free";
    els.modalVersion.textContent = plugin.version;
    els.modalCategory.textContent = plugin.category;
    els.modalUpdated.textContent = "Mis à jour : " + plugin.updatedAt;
    els.modalFilesize.textContent = plugin.fileSize;
    els.modalTitle.textContent = plugin.name;
    els.modalTagline.textContent = plugin.tagline;
    els.modalDescription.textContent = plugin.fullDescription;
    els.modalCompatibility.textContent = plugin.compatibility;
    els.modalDownloadLabel.textContent = "Télécharger maintenant";

    // Fonctionnalités
    els.modalFeatures.innerHTML = "";
    (plugin.features || []).forEach((feat) => {
      const li = document.createElement("li");
      li.textContent = feat;
      els.modalFeatures.appendChild(li);
    });

    // Prérequis techniques
    els.modalRequirements.innerHTML = "";
    const reqLabels = [
      ["Système d'exploitation", plugin.requirements?.os],
      ["Logiciel hôte", plugin.requirements?.host],
      ["Mémoire recommandée", plugin.requirements?.memory],
      ["Dépendances", plugin.requirements?.dependencies]
    ];
    reqLabels.forEach(([label, value]) => {
      if (!value) return;
      const wrapper = document.createElement("div");
      wrapper.className = "req-row";
      const dt = document.createElement("dt");
      dt.textContent = label;
      const dd = document.createElement("dd");
      dd.textContent = value;
      wrapper.appendChild(dt);
      wrapper.appendChild(dd);
      els.modalRequirements.appendChild(wrapper);
    });

    els.modal.hidden = false;
    document.body.classList.add("modal-open");
    els.modalClose.focus();
  }

  function closeModal() {
    if (els.modal.hidden) return;
    els.modal.hidden = true;
    document.body.classList.remove("modal-open");
    state.activePlugin = null;
    if (state.lastFocusedElement && typeof state.lastFocusedElement.focus === "function") {
      state.lastFocusedElement.focus();
    }
  }

  function handleDownload(plugin) {
    if (!plugin) return;

    // Si une URL réelle est configurée dans plugins.js, on l'ouvre directement
    if (plugin.downloadUrl && plugin.downloadUrl.trim().length > 0) {
      window.open(plugin.downloadUrl, "_blank", "noopener,noreferrer");
      showToast(
        "Téléchargement lancé pour " + plugin.name + " (" + plugin.version + ").",
        "info"
      );
      return;
    }

    // Sinon : téléchargement factice propre (génère un petit fichier d'instructions)
    const content = [
      "========================================================",
      "  MODULA — Paquet de démonstration",
      "========================================================",
      "",
      "Plugin       : " + plugin.name,
      "Version      : " + plugin.version,
      "Catégorie    : " + plugin.category,
      "Statut       : " + plugin.pricing,
      "Compatibilité: " + plugin.compatibility,
      "",
      "Description :",
      plugin.fullDescription,
      "",
      "Pour configurer un vrai lien de téléchargement, éditez",
      "le champ downloadUrl de ce plugin dans le fichier plugins.js.",
      ""
    ].join("\n");

    const blob = new Blob([content], { type: "text/plain;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = plugin.downloadFilename || plugin.id + "-" + plugin.version + ".txt";
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);

    const statusNote = plugin.isPro
      ? "Aperçu de démonstration téléchargé — la version Pro complète arrive bientôt."
      : "Téléchargement factice de " + plugin.name + " (" + plugin.version + ") terminé.";
    showToast(statusNote, "success");
  }

  /* --------------------------------------------------------------------------
     Redirection intelligente vers le formulaire de contact
     -------------------------------------------------------------------------- */
  function scrollToContactWithPreset(subjectValue, pluginId, messageTemplate) {
    if (subjectValue && els.contactSubject) {
      els.contactSubject.value = subjectValue;
    }
    if (typeof pluginId === "string" && els.contactPlugin) {
      els.contactPlugin.value = pluginId;
    }
    if (messageTemplate && els.contactMessage && !els.contactMessage.value.trim()) {
      els.contactMessage.value = messageTemplate;
    }
    const contactSection = document.getElementById("contact");
    if (contactSection) {
      contactSection.scrollIntoView({ behavior: "smooth" });
      window.setTimeout(() => {
        els.contactName.focus({ preventScroll: true });
      }, 480);
    }
  }

  /* --------------------------------------------------------------------------
     Validation du formulaire de contact
     -------------------------------------------------------------------------- */
  function clearFormErrors() {
    els.errorName.textContent = "";
    els.errorEmail.textContent = "";
    els.errorMessage.textContent = "";
    els.contactName.classList.remove("invalid");
    els.contactEmail.classList.remove("invalid");
    els.contactMessage.classList.remove("invalid");
  }

  function handleContactSubmit(event) {
    event.preventDefault();
    clearFormErrors();
    els.formFeedback.hidden = true;

    const name = els.contactName.value.trim();
    const email = els.contactEmail.value.trim();
    const subject = els.contactSubject.value;
    const message = els.contactMessage.value.trim();
    let valid = true;

    if (name.length < 2) {
      els.errorName.textContent = "Veuillez indiquer votre nom (au moins 2 caractères).";
      els.contactName.classList.add("invalid");
      valid = false;
    }

    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (!emailRegex.test(email)) {
      els.errorEmail.textContent = "Veuillez saisir une adresse e-mail valide.";
      els.contactEmail.classList.add("invalid");
      valid = false;
    }

    if (message.length < 10) {
      els.errorMessage.textContent = "Merci de détailler votre message (10 caractères minimum).";
      els.contactMessage.classList.add("invalid");
      valid = false;
    }

    if (!valid) return;

    const subjectLabels = {
      bug: "Votre signalement de bug a bien été enregistré",
      question: "Votre question a bien été enregistrée",
      custom: "Votre demande de plugin sur mesure a bien été enregistrée",
      pro: "Votre inscription à l'accès anticipé Pro a bien été enregistrée"
    };

    els.formFeedback.textContent =
      "Merci " +
      name +
      " ! " +
      (subjectLabels[subject] || "Votre message a bien été enregistré") +
      " (envoi simulé). Une réponse vous sera adressée à " +
      email +
      ".";
    els.formFeedback.hidden = false;
    showToast("Message envoyé avec succès.", "success");
    els.contactForm.reset();
  }

  /* --------------------------------------------------------------------------
     Notifications Toast
     -------------------------------------------------------------------------- */
  function showToast(message, type) {
    if (!els.toastContainer) return;
    const toast = document.createElement("div");
    toast.className = "toast" + (type === "info" ? " toast-info" : "");

    const dot = document.createElement("span");
    dot.className = "toast-dot";
    dot.setAttribute("aria-hidden", "true");

    const text = document.createElement("span");
    text.textContent = message;

    toast.appendChild(dot);
    toast.appendChild(text);
    els.toastContainer.appendChild(toast);

    window.setTimeout(() => {
      toast.classList.add("leaving");
      window.setTimeout(() => toast.remove(), 260);
    }, 3600);
  }

  /* --------------------------------------------------------------------------
     Écouteurs d'événements
     -------------------------------------------------------------------------- */
  function bindEvents() {
    els.themeToggle.addEventListener("click", toggleTheme);

    els.mobileMenuToggle.addEventListener("click", () => toggleMobileMenu());

    els.navLinks.querySelectorAll("a").forEach((link) => {
      link.addEventListener("click", () => toggleMobileMenu(false));
    });

    // Recherche en temps réel
    els.searchInput.addEventListener("input", () => {
      state.searchQuery = els.searchInput.value;
      els.searchClear.hidden = state.searchQuery.length === 0;
      renderPlugins();
    });

    els.searchClear.addEventListener("click", () => {
      state.searchQuery = "";
      els.searchInput.value = "";
      els.searchClear.hidden = true;
      els.searchInput.focus();
      renderPlugins();
    });

    els.resetFiltersBtn.addEventListener("click", () => {
      state.activeFilter = "all";
      state.searchQuery = "";
      els.searchInput.value = "";
      els.searchClear.hidden = true;
      updateFilterButtons();
      renderPlugins();
    });

    // Boutons section Sur mesure / Bientôt Pro
    els.requestCustomBtn.addEventListener("click", () => {
      scrollToContactWithPreset(
        "custom",
        "",
        "Bonjour, je souhaite discuter de la création d'un plugin sur mesure pour..."
      );
    });

    els.notifyProBtn.addEventListener("click", () => {
      scrollToContactWithPreset(
        "pro",
        "",
        "Bonjour, merci de me prévenir dès la sortie des plugins exclusifs Pro."
      );
    });

    // Modale
    els.modalClose.addEventListener("click", closeModal);
    els.modal.addEventListener("click", (event) => {
      if (event.target === els.modal) closeModal();
    });
    els.modalDownloadBtn.addEventListener("click", () => handleDownload(state.activePlugin));
    els.modalSupportBtn.addEventListener("click", () => {
      const plugin = state.activePlugin;
      closeModal();
      if (plugin) {
        scrollToContactWithPreset("bug", plugin.id, "");
      }
    });

    // Fermeture clavier
    document.addEventListener("keydown", (event) => {
      if (event.key === "Escape") {
        if (!els.modal.hidden) {
          closeModal();
        } else if (els.navLinks.classList.contains("open")) {
          toggleMobileMenu(false);
        }
      }
    });

    // Formulaire de contact
    els.contactForm.addEventListener("submit", handleContactSubmit);
  }

  /* --------------------------------------------------------------------------
     Utilitaires d'échappement HTML
     -------------------------------------------------------------------------- */
  function escapeHtml(value) {
    return String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function escapeAttr(value) {
    return escapeHtml(value);
  }

  // Lancement dès que le DOM est prêt
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();

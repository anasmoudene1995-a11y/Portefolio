/* ============================================================
   Portfolio — Contrôleur Principal (Étape 2)
   - Authentification Multi-Utilisateurs + Empreinte + Auto-Lock
   - Stockage persistant IndexedDB par utilisateur
   - Tableau de bord calculé en temps réel (exacte logique finance.xlsx)
   - Onglet Postes 100 % modifiable (Ajouter / Renommer / Supprimer)
   - Fiche d'ajout rapide (+) avec postes en cascade & création à la volée
   ============================================================ */

(function () {
  const I18n = window.PortfolioI18n;
  const Calc = window.PortfolioCalc;
  const DB = window.PortfolioDB;
  const Auth = window.PortfolioAuth;
  const ExcelIO = window.PortfolioExcelIO;

  const now = new Date();
  const state = {
    year: now.getFullYear(),
    month: now.getMonth(), // 0-based
    scope: "month", // 'month' | 'year'
    chartMode: "category", // 'category' | 'poste'
    activeCatTab: "Dépenses fixes",
    activeReportFreq: "monthly",
    historyScopeAll: false,
    historyCat: "all",
    historyPoste: "all",
    historyStatus: "all",
    historySearch: "",
    confirmDeleteTxId: null,
    confirmDeleteTargetId: null,
    importMode: "merge",
    editingPoste: null,
    confirmDeletePoste: null,
    txCategory: "Dépenses fixes",
    txStatus: "paye",
    bioSupported: false,
    authView: "login",
    lastActivityAt: Date.now(),
    inactivityTimer: null,
    categories: null,
    transactions: [],
    targets: []
  };

  function showToast(msg) {
    const el = document.getElementById("toast");
    el.textContent = msg;
    el.classList.add("show");
    clearTimeout(showToast._t);
    showToast._t = setTimeout(() => el.classList.remove("show"), 2800);
  }

  function showError(id, msg) {
    const el = document.getElementById(id);
    if (!el) return;
    if (!msg) {
      el.hidden = true;
      el.textContent = "";
      return;
    }
    el.textContent = msg;
    el.hidden = false;
    const card = el.closest(".auth-card");
    if (card) {
      card.classList.remove("shake");
      void card.offsetWidth;
      card.classList.add("shake");
    }
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function getUserCurrency() {
    const user = Auth.getCurrentUser();
    return (user && user.currency) ? user.currency : "MAD";
  }

  function formatTodayDate() {
    const localeMap = {
      fr: "fr-FR", en: "en-US", ar: "ar-MA", ru: "ru-RU",
      zh: "zh-CN", ja: "ja-JP", es: "es-ES", de: "de-DE",
      pt: "pt-PT", tr: "tr-TR"
    };
    const loc = localeMap[I18n.getLang()] || "fr-FR";
    try {
      const formatted = new Intl.DateTimeFormat(loc, {
        weekday: "long",
        day: "numeric",
        month: "long",
        year: "numeric"
      }).format(new Date());
      return formatted.charAt(0).toUpperCase() + formatted.slice(1);
    } catch {
      return new Date().toLocaleDateString();
    }
  }

  function renderHeaderProfile() {
    const user = Auth.getCurrentUser();
    if (!user) return;
    const displayName = (user.fullName && user.fullName.trim())
      ? user.fullName.trim()
      : (user.username.charAt(0).toUpperCase() + user.username.slice(1));
    const cur = getUserCurrency();
    const titleEl = document.getElementById("headerUserTitle");
    const dateEl = document.getElementById("headerTodayDate");
    if (titleEl) {
      titleEl.innerHTML = `${escapeHtml(displayName)} <span class="brand-currency">(${escapeHtml(cur)})</span>`;
    }
    if (dateEl) {
      dateEl.textContent = formatTodayDate();
    }
    const badgeEl = document.getElementById("heroUserBadge");
    if (badgeEl) badgeEl.textContent = cur;
  }

  /* ==================== CHARGEMENT DONNÉES UTILISATEUR ==================== */
  async function loadUserData() {
    const user = Auth.getCurrentUser();
    if (!user) return;
    renderHeaderProfile();
    const [categories, transactions, targets] = await Promise.all([
      DB.getCategories(user.id),
      DB.getTransactions(user.id),
      DB.getTargets(user.id)
    ]);
    state.categories = categories;
    state.transactions = transactions;
    state.targets = targets;
    renderAll();
  }

  function renderAll() {
    renderHeaderProfile();
    renderPeriod();
    renderDashboard();
    renderHistoryView();
    renderPostesView();
    renderTargetsView();
    updateReportBanner();
  }

  /* ==================== AUTHENTIFICATION UI ==================== */
  function setLockedUI(locked) {
    const overlay = document.getElementById("authOverlay");
    const shell = document.getElementById("appShell");
    document.body.classList.toggle("is-locked", locked);
    overlay.classList.toggle("is-hidden", !locked);
    shell.setAttribute("aria-hidden", String(locked));
  }

  function setAuthView(view) {
    state.authView = view;
    const loginForm = document.getElementById("loginForm");
    const setupForm = document.getElementById("setupForm");
    const heading = document.getElementById("authHeading");
    showError("loginError", "");
    showError("setupError", "");

    if (view === "register") {
      heading.textContent = I18n.t("authSubtitleRegister");
      loginForm.hidden = true;
      setupForm.hidden = false;

      const bioRow = document.getElementById("setupBioRow");
      const bioCheck = document.getElementById("setupEnableBio");
      const bioHint = document.getElementById("setupBioHint");
      if (state.bioSupported) {
        bioRow.classList.remove("is-disabled");
        bioCheck.disabled = false;
        bioHint.textContent = I18n.t("enableBioHint");
      } else {
        bioRow.classList.add("is-disabled");
        bioCheck.disabled = true;
        bioCheck.checked = false;
        bioHint.textContent = I18n.t("enableBioUnsupported");
      }
    } else {
      heading.textContent = I18n.t("authSubtitleLogin");
      setupForm.hidden = true;
      loginForm.hidden = false;
      updateLoginBiometricState();
    }
  }

  function updateLoginBiometricState() {
    const typedUser = document.getElementById("loginUser").value.trim();
    const bioUser = Auth.hasAnyBiometricUser(typedUser);
    const bioBtn = document.getElementById("btnBiometricUnlock");
    const bioText = document.getElementById("btnBioText");
    const bioNote = document.getElementById("loginBioNote");

    if (!state.bioSupported) {
      bioBtn.disabled = true;
      bioText.textContent = I18n.t("btnBioUnavailable");
      bioNote.textContent = I18n.t("bioNoteUnavailable");
    } else if (bioUser) {
      bioBtn.disabled = false;
      bioText.textContent = I18n.t("btnBioUnlock");
      bioNote.textContent = I18n.t("bioNoteReady", { user: bioUser.username });
    } else {
      bioBtn.disabled = true;
      bioText.textContent = I18n.t("btnBioUnlock");
      bioNote.textContent = I18n.t("bioNoteInactive");
    }
  }

  async function refreshAuthScreen() {
    state.bioSupported = await Auth.isBiometricSupported();
    const currentUser = Auth.getCurrentUser();

    if (currentUser) {
      setLockedUI(false);
      updateSecuritySheet();
      resetInactivityTimer();
      await loadUserData();
      return;
    }

    clearInactivityTimer();
    setLockedUI(true);

    const lastUsername = Auth.getLastUsername();
    document.getElementById("loginUser").value = lastUsername || "";
    document.getElementById("loginPass").value = "";

    const usersCount = Auth.loadUsers().length;
    document.getElementById("loginWelcome").textContent = usersCount > 0
      ? I18n.t("loginWelcomeHasUsers")
      : I18n.t("loginWelcomeNew");

    setAuthView(state.authView === "register" ? "register" : "login");
  }

  function clearInactivityTimer() {
    if (state.inactivityTimer) {
      clearTimeout(state.inactivityTimer);
      state.inactivityTimer = null;
    }
  }

  async function triggerAutoLock() {
    if (!Auth.isUnlocked()) return;
    document.getElementById("securitySheet").hidden = true;
    document.getElementById("txSheet").hidden = true;
    state.authView = "login";
    Auth.lock();
    await refreshAuthScreen();
    showToast("Verrouillage automatique après inactivité.");
  }

  function resetInactivityTimer() {
    clearInactivityTimer();
    if (!Auth.isUnlocked()) return;
    const mins = Auth.getAutoLockMinutes();
    state.lastActivityAt = Date.now();
    if (mins <= 0) return;
    state.inactivityTimer = setTimeout(triggerAutoLock, mins * 60 * 1000);
  }

  function bindAutoLockWatchers() {
    const onUserActivity = () => {
      if (!Auth.isUnlocked()) return;
      const mins = Auth.getAutoLockMinutes();
      if (mins > 0 && Date.now() - state.lastActivityAt >= mins * 60 * 1000) {
        triggerAutoLock();
        return;
      }
      resetInactivityTimer();
    };

    ["pointerdown", "keydown", "touchstart", "click"].forEach((evt) => {
      document.addEventListener(evt, onUserActivity, { passive: true });
    });

    document.addEventListener("visibilitychange", () => {
      if (!Auth.isUnlocked()) return;
      if (document.visibilityState === "visible") {
        const mins = Auth.getAutoLockMinutes();
        if (mins > 0 && Date.now() - state.lastActivityAt >= mins * 60 * 1000) {
          triggerAutoLock();
        } else {
          resetInactivityTimer();
        }
      }
    });
  }

  function updateSecuritySheet() {
    const user = Auth.getCurrentUser();
    if (!user) return;
    document.getElementById("secUsername").textContent = user.fullName || user.username;
    document.getElementById("secEmail").textContent = user.email || "Aucun e-mail renseigné";
    const profName = document.getElementById("profFullName");
    const profCur = document.getElementById("profCurrency");
    if (profName) profName.value = user.fullName || user.username;
    if (profCur) profCur.value = user.currency || "MAD";
    const prefEmail = document.getElementById("prefEmail");
    const prefFreq = document.getElementById("prefReportFreq");
    if (prefEmail) prefEmail.value = user.email || "";
    if (prefFreq) prefFreq.value = user.reportFrequency || "monthly";
    const select = document.getElementById("autoLockSelect");
    if (select) select.value = String(Auth.getAutoLockMinutes());

    const btn = document.getElementById("btnToggleBio");
    const desc = document.getElementById("secBioDesc");
    const enabled = Boolean(user.biometric && user.biometric.enabled);

    if (!state.bioSupported) {
      btn.textContent = "Indisponible";
      btn.disabled = true;
      desc.textContent = "Aucun capteur biométrique détecté dans ce navigateur (actif sur Android).";
    } else if (enabled) {
      btn.textContent = "Désactiver";
      btn.disabled = false;
      desc.textContent = "Activée · Déverrouillage par empreinte prêt.";
    } else {
      btn.textContent = "Activer";
      btn.disabled = false;
      desc.textContent = "Utiliser l'empreinte digitale enregistrée sur ce téléphone.";
    }
  }

  function bindAuthEvents() {
    document.getElementById("btnGoRegister").addEventListener("click", () => {
      document.getElementById("setupForm").reset();
      setAuthView("register");
    });

    document.getElementById("btnGoLogin").addEventListener("click", () => {
      setAuthView("login");
    });

    document.getElementById("loginUser").addEventListener("input", updateLoginBiometricState);

    document.querySelectorAll("[data-toggle-pass]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const input = document.getElementById(btn.dataset.togglePass);
        if (input) input.type = input.type === "password" ? "text" : "password";
      });
    });

    document.getElementById("setupForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      showError("setupError", "");
      const fullName = document.getElementById("setupFullName").value;
      const user = document.getElementById("setupUser").value;
      const currency = document.getElementById("setupCurrency").value;
      const email = document.getElementById("setupEmail").value;
      const reportFrequency = document.getElementById("setupReportFreq").value;
      const pass = document.getElementById("setupPass").value;
      const confirm = document.getElementById("setupPassConfirm").value;
      const wantsBio = document.getElementById("setupEnableBio").checked;

      if (pass !== confirm) {
        showError("setupError", "Les deux mots de passe ne correspondent pas.");
        return;
      }

      try {
        const created = await Auth.createAccount(user, pass, { fullName, currency, email, reportFrequency });
        state.authView = "login";
        if (wantsBio && state.bioSupported) {
          try {
            await Auth.registerBiometric(created.id);
            showToast(`Bienvenue ${created.username} ! Empreinte activée.`);
          } catch {
            showToast(`Compte créé pour ${created.username} (empreinte activable dans ⚙️).`);
          }
        } else {
          showToast(`Bienvenue ${created.username} !`);
        }
        await refreshAuthScreen();
      } catch (err) {
        showError("setupError", err.message || "Erreur lors de la création.");
      }
    });

    document.getElementById("loginForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      showError("loginError", "");
      const user = document.getElementById("loginUser").value;
      const pass = document.getElementById("loginPass").value;

      try {
        const logged = await Auth.loginWithPassword(user, pass);
        await refreshAuthScreen();
        showToast(`Bienvenue ${logged.username} !`);
      } catch (err) {
        showError("loginError", err.message || "Connexion impossible.");
      }
    });

    document.getElementById("btnBiometricUnlock").addEventListener("click", async () => {
      showError("loginError", "");
      const preferred = document.getElementById("loginUser").value.trim();
      try {
        const logged = await Auth.verifyBiometric(preferred);
        await refreshAuthScreen();
        showToast(`Bon retour ${logged.username} !`);
      } catch (err) {
        showError("loginError", err.message || "Vérification par empreinte annulée.");
      }
    });

    const lockNow = async () => {
      document.getElementById("securitySheet").hidden = true;
      document.getElementById("txSheet").hidden = true;
      state.authView = "login";
      Auth.lock();
      await refreshAuthScreen();
      showToast("Portefolio verrouillé.");
    };
    document.getElementById("btnLockApp").addEventListener("click", lockNow);
    document.getElementById("btnSheetLock").addEventListener("click", lockNow);

    const sheet = document.getElementById("securitySheet");
    const resetBtn = document.getElementById("btnResetAccount");
    const clearResetConfirm = () => {
      resetBtn.dataset.confirm = "";
      resetBtn.classList.remove("confirming");
      resetBtn.textContent = "Supprimer ce compte";
    };

    document.getElementById("btnSettings").addEventListener("click", () => {
      updateSecuritySheet();
      clearResetConfirm();
      showError("changePassError", "");
      document.getElementById("changePassForm").reset();
      sheet.hidden = false;
    });
    document.getElementById("closeSecuritySheet").addEventListener("click", () => {
      clearResetConfirm();
      sheet.hidden = true;
    });
    sheet.addEventListener("click", (e) => {
      if (e.target === sheet) {
        clearResetConfirm();
        sheet.hidden = true;
      }
    });

    resetBtn.addEventListener("click", async () => {
      if (resetBtn.dataset.confirm !== "1") {
        resetBtn.dataset.confirm = "1";
        resetBtn.classList.add("confirming");
        resetBtn.textContent = "Cliquez encore pour supprimer ce compte";
        return;
      }
      const user = Auth.getCurrentUser();
      clearResetConfirm();
      sheet.hidden = true;
      state.authView = "login";
      if (user) {
        await DB.deleteAllUserData(user.id);
      }
      Auth.deleteCurrentAccount();
      document.getElementById("setupForm").reset();
      await refreshAuthScreen();
      showToast("Compte supprimé.");
    });

    document.getElementById("btnToggleBio").addEventListener("click", async () => {
      const user = Auth.getCurrentUser();
      if (!user) return;
      if (user.biometric && user.biometric.enabled) {
        Auth.disableBiometric();
        updateSecuritySheet();
        showToast("Empreinte digitale désactivée.");
      } else {
        try {
          await Auth.registerBiometric(user.id);
          updateSecuritySheet();
          showToast("Empreinte digitale activée !");
        } catch (err) {
          showToast(err.message || "Activation biométrique annulée.");
        }
      }
    });

    document.getElementById("autoLockSelect").addEventListener("change", (e) => {
      const mins = Number(e.target.value);
      Auth.setAutoLockMinutes(mins);
      resetInactivityTimer();
      showToast(mins > 0 ? `Verrouillage auto fixé à ${mins} min.` : "Verrouillage automatique désactivé.");
    });

    document.getElementById("profileForm").addEventListener("submit", (e) => {
      e.preventDefault();
      const name = document.getElementById("profFullName").value;
      const cur = document.getElementById("profCurrency").value;
      try {
        Auth.updateProfile(name, cur);
        updateSecuritySheet();
        renderAll();
        showToast("Profil mis à jour !");
      } catch (err) {
        showToast(err.message);
      }
    });

    document.getElementById("changePassForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      showError("changePassError", "");
      const cur = document.getElementById("curPass").value;
      const next = document.getElementById("newPass").value;
      try {
        await Auth.updatePassword(cur, next);
        document.getElementById("changePassForm").reset();
        sheet.hidden = true;
        showToast("Mot de passe mis à jour !");
      } catch (err) {
        showError("changePassError", err.message);
      }
    });
  }

  /* ==================== RAPPORTS FINANCIERS BREFS ==================== */
  function updateReportBanner() {
    const banner = document.getElementById("reportDueBanner");
    const sub = document.getElementById("reportBannerSub");
    const user = Auth.getCurrentUser();
    if (!banner || !user) return;
    if (Auth.isReportDue()) {
      const labels = { weekly: "hebdomadaire", monthly: "mensuel", quarterly: "trimestriel" };
      sub.textContent = `Statut ${labels[user.reportFrequency] || "périodique"} prêt pour ${user.email}`;
      banner.hidden = false;
    } else {
      banner.hidden = true;
    }
  }

  function renderReportSheet(freq) {
    const user = Auth.getCurrentUser();
    if (!user) return;
    const effectiveFreq = ["weekly", "monthly", "quarterly"].includes(freq) ? freq : "monthly";
    state.activeReportFreq = effectiveFreq;

    document.querySelectorAll("[data-report-tab]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.reportTab === effectiveFreq);
    });

    const report = Calc.computePeriodReport(state.transactions, effectiveFreq);
    document.getElementById("reportSheetTitle").textContent = report.title;
    document.getElementById("reportSheetSub").textContent = report.periodLabel;

    const debtStr = new Intl.NumberFormat("fr-FR", { maximumFractionDigits: 1 }).format(report.debtRatio);
    const topHtml = report.topPostes.length
      ? report.topPostes.map((p, i) => `
          <div class="report-kv">
            <span>${i + 1}. ${escapeHtml(p.name)}</span>
            <strong>${Calc.formatMAD(p.amount)} MAD</strong>
          </div>
        `).join("")
      : `<div class="report-kv"><span>Aucune dépense sur cette période</span><strong>0 MAD</strong></div>`;

    document.getElementById("reportSummaryBody").innerHTML = `
      <div class="report-kv"><span>Solde actuel (réel)</span><strong>${Calc.formatMAD(report.realBalanceEnd)} MAD</strong></div>
      <div class="report-kv"><span>Solde prévisionnel</span><strong>${Calc.formatMAD(report.forecastBalanceEnd)} MAD</strong></div>
      <div class="report-kv"><span>Revenus période</span><strong class="text-success">+${Calc.formatMAD(report.income)} MAD</strong></div>
      <div class="report-kv"><span>Total charges</span><strong>${Calc.formatMAD(report.totalCharges)} MAD</strong></div>
      <div class="report-kv"><span>Reste à payer</span><strong class="text-danger">${Calc.formatMAD(report.remainingDue)} MAD</strong></div>
      <div class="report-kv"><span>Épargne période</span><strong>${Calc.formatSignedMAD(report.periodSavings)}</strong></div>
      <div class="report-kv"><span>Taux d'endettement</span><strong>${debtStr} %</strong></div>
      <div class="report-top-box">
        <h4>Top postes de dépenses</h4>
        ${topHtml}
      </div>
    `;

    const noteEl = document.getElementById("reportRecipientNote");
    noteEl.textContent = user.email
      ? `Destinataire : ${user.email} · Fréquence choisie : ${report.freqLabel}`
      : "Ajoutez votre adresse e-mail dans Compte & Sécurité pour envoyer ce rapport.";
  }

  function openReportSheet(freq) {
    const user = Auth.getCurrentUser();
    if (!user) return;
    document.getElementById("securitySheet").hidden = true;
    const chosen = freq || (user.reportFrequency && user.reportFrequency !== "none" ? user.reportFrequency : "monthly");
    renderReportSheet(chosen);
    document.getElementById("reportSheet").hidden = false;
  }

  function bindReportEvents() {
    const reportSheet = document.getElementById("reportSheet");

    document.getElementById("reportPrefForm").addEventListener("submit", (e) => {
      e.preventDefault();
      const email = document.getElementById("prefEmail").value;
      const freq = document.getElementById("prefReportFreq").value;
      try {
        Auth.updateReportSettings(email, freq);
        updateSecuritySheet();
        updateReportBanner();
        showToast("Préférences de rapport enregistrées !");
      } catch (err) {
        showToast(err.message);
      }
    });

    document.getElementById("btnPreviewReport").addEventListener("click", () => openReportSheet());
    document.getElementById("btnOpenDueReport").addEventListener("click", () => openReportSheet());
    document.getElementById("closeReportSheet").addEventListener("click", () => { reportSheet.hidden = true; });
    reportSheet.addEventListener("click", (e) => {
      if (e.target === reportSheet) reportSheet.hidden = true;
    });

    document.querySelectorAll("[data-report-tab]").forEach((btn) => {
      btn.addEventListener("click", () => renderReportSheet(btn.dataset.reportTab));
    });

    document.getElementById("btnSendReportMail").addEventListener("click", () => {
      const user = Auth.getCurrentUser();
      if (!user || !user.email) {
        showToast("Veuillez d'abord renseigner votre adresse e-mail.");
        return;
      }
      const report = Calc.computePeriodReport(state.transactions, state.activeReportFreq);
      const subject = encodeURIComponent(`[Portefolio] ${report.title}`);
      const body = encodeURIComponent(Calc.formatReportEmailText(user, report));
      Auth.markReportSent();
      updateReportBanner();
      window.location.href = `mailto:${encodeURIComponent(user.email)}?subject=${subject}&body=${body}`;
      showToast(`Rapport prêt dans votre messagerie (${user.email}).`);
    });

    document.getElementById("btnCopyReport").addEventListener("click", async () => {
      const user = Auth.getCurrentUser();
      if (!user) return;
      const report = Calc.computePeriodReport(state.transactions, state.activeReportFreq);
      const text = Calc.formatReportEmailText(user, report);
      try {
        if (navigator.share) {
          await navigator.share({ title: `[Portefolio] ${report.title}`, text });
          Auth.markReportSent();
          updateReportBanner();
          return;
        }
      } catch {}
      try {
        await navigator.clipboard.writeText(text);
        showToast("Rapport copié dans le presse-papiers !");
      } catch {
        showToast("Rapport prêt à être envoyé par e-mail.");
      }
    });
  }

  /* ==================== TABLEAU DE BORD (DONNÉES RÉELLES) ==================== */
  function renderPeriod() {
    const labelEl = document.getElementById("periodLabel");
    const scopeBtn = document.getElementById("toggleScope");
    if (state.scope === "month") {
      labelEl.textContent = `${I18n.getMonthFull(state.month)} ${state.year}`;
      scopeBtn.textContent = I18n.t("scopeMonth");
    } else {
      labelEl.textContent = `${I18n.t("yearPrefix")} ${state.year}`;
      scopeBtn.textContent = I18n.t("scopeYear");
    }
  }

  function renderDashboard() {
    const data = Calc.computeDashboard(state.transactions, state.year, state.month, state.scope);
    const cur = getUserCurrency();

    document.getElementById("kpiBalance").innerHTML = `${Calc.formatMAD(data.realBalanceEnd)} <span class="currency">${escapeHtml(cur)}</span>`;
    document.getElementById("kpiForecastBalance").textContent = `${Calc.formatMAD(data.forecastBalanceEnd)} ${cur}`;

    const savEl = document.getElementById("kpiPeriodSavings");
    const savPrefix = data.periodSavings > 0 ? "+" : "";
    savEl.textContent = `${savPrefix}${Calc.formatMAD(data.periodSavings)} ${cur}`;
    savEl.classList.toggle("positive", data.periodSavings >= 0);

    document.getElementById("kpiTotalCharges").innerHTML = `${Calc.formatMAD(data.totalCharges)} <small>${escapeHtml(cur)}</small>`;
    document.getElementById("kpiChargesSplit").textContent = `Fixes ${Calc.formatMAD(data.periodFixedAll)} · Var. ${Calc.formatMAD(data.periodVariableAll)}`;

    document.getElementById("kpiRemainingDue").innerHTML = `${Calc.formatMAD(data.periodRemainingDue)} <small>${escapeHtml(cur)}</small>`;
    document.getElementById("kpiRemainingMeta").textContent = data.periodRemainingCount > 0
      ? `${data.periodRemainingCount} ${I18n.getLang() === "en" ? "pending" : (I18n.getLang() === "ar" ? "معلّقة" : (data.periodRemainingCount > 1 ? "charges en attente" : "charge en attente"))}`
      : I18n.t("kpiAllPaid");

    document.getElementById("kpiIncome").innerHTML = `${Calc.formatMAD(data.periodIncomeAll)} <small>${escapeHtml(cur)}</small>`;
    document.getElementById("kpiIncomeMeta").textContent = `${I18n.getLang() === "en" ? "Received" : (I18n.getLang() === "ar" ? "المستلم" : "Encaissés")} : ${Calc.formatMAD(data.periodIncomeReal)} ${cur}`;

    const debtStr = new Intl.NumberFormat("fr-FR", { maximumFractionDigits: 1 }).format(data.debtRatio);
    document.getElementById("kpiDebtRatio").innerHTML = `${debtStr} <small>%</small>`;
    document.getElementById("kpiDebtMeta").textContent = data.debtRatio > 33 ? I18n.t("kpiDebtWarn") : I18n.t("kpiDebtHealthy");

    document.getElementById("kpiBudgetPct").textContent = `${data.budgetRatio} %`;
    document.getElementById("kpiBudgetBar").style.width = `${data.budgetRatio}%`;

    renderDonut(state.chartMode === "category" ? data.categoryBreakdown : data.posteBreakdown, data.totalCharges);
    renderTrendChart(data.monthlyBalances);
    renderDueList(data.dueItems);
  }

  function renderTrendChart(monthlyBalances) {
    const wrap = document.getElementById("trendChartWrap");
    const sub = document.getElementById("trendSubtitle");
    if (!wrap) return;
    if (sub) sub.textContent = `Soldes fin de mois · ${state.year}`;

    const pts = (monthlyBalances || []).filter((p) => p.value !== null);
    if (!pts.length) {
      wrap.innerHTML = `<div class="empty-state-mini">${I18n.t("emptyCharges")}</div>`;
      return;
    }

    const W = 340;
    const H = 148;
    const padL = 12;
    const padR = 12;
    const padT = 18;
    const padB = 24;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;

    const vals = pts.map((p) => p.value);
    let minV = Math.min(...vals, 0);
    let maxV = Math.max(...vals, 100);
    if (maxV === minV) maxV = minV + 1000;

    const xOf = (mIdx) => padL + (mIdx / 11) * plotW;
    const yOf = (val) => padT + plotH - ((val - minV) / (maxV - minV)) * plotH;

    const coords = pts.map((p) => ({ x: xOf(p.month), y: yOf(p.value), m: p.month, v: p.value }));
    const linePath = coords.map((c, i) => `${i === 0 ? "M" : "L"}${c.x.toFixed(1)},${c.y.toFixed(1)}`).join(" ");
    const areaPath = `${linePath} L${coords[coords.length - 1].x.toFixed(1)},${(padT + plotH).toFixed(1)} L${coords[0].x.toFixed(1)},${(padT + plotH).toFixed(1)} Z`;

    const isDark = I18n.getTheme() === "dark";
    const gridCol = isDark ? "rgba(164,178,240,0.12)" : "rgba(23,37,90,0.08)";
    const labelCol = isDark ? "#8E99C2" : "#64748B";
    const lastPt = coords[coords.length - 1];

    const monthLabels = [0, 2, 5, 8, 11].map((mIdx) => {
      const x = xOf(mIdx);
      return `<text x="${x.toFixed(1)}" y="${H - 5}" text-anchor="middle" fill="${labelCol}" font-size="9.5" font-weight="600">${I18n.getMonthShort(mIdx)}</text>`;
    }).join("");

    const dots = coords.map((c) => {
      const isSelected = c.m === state.month;
      const r = isSelected ? 4.5 : 2.6;
      const fill = isSelected ? "#F07438" : "#8B7CFF";
      return `<circle cx="${c.x.toFixed(1)}" cy="${c.y.toFixed(1)}" r="${r}" fill="${fill}" stroke="${isDark ? "#141A36" : "#FFFFFF"}" stroke-width="1.6" />`;
    }).join("");

    wrap.innerHTML = `
      <svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Soldes fin de mois ${state.year}">
        <defs>
          <linearGradient id="trendGrad" x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stop-color="#7C3AED" stop-opacity="0.34"/>
            <stop offset="100%" stop-color="#7C3AED" stop-opacity="0.02"/>
          </linearGradient>
        </defs>
        <line x1="${padL}" y1="${padT}" x2="${W - padR}" y2="${padT}" stroke="${gridCol}" stroke-dasharray="3 3" />
        <line x1="${padL}" y1="${(padT + plotH / 2).toFixed(1)}" x2="${W - padR}" y2="${(padT + plotH / 2).toFixed(1)}" stroke="${gridCol}" stroke-dasharray="3 3" />
        <line x1="${padL}" y1="${(padT + plotH).toFixed(1)}" x2="${W - padR}" y2="${(padT + plotH).toFixed(1)}" stroke="${gridCol}" />
        <path d="${areaPath}" fill="url(#trendGrad)" />
        <path d="${linePath}" fill="none" stroke="#7C3AED" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" />
        ${dots}
        <text x="${Math.min(W - 44, Math.max(36, lastPt.x)).toFixed(1)}" y="${Math.max(12, lastPt.y - 8).toFixed(1)}" text-anchor="middle" fill="${isDark ? "#F1F5FF" : "#131836"}" font-size="10" font-weight="800">${Calc.formatMAD(lastPt.v)}</text>
        ${monthLabels}
      </svg>
    `;
  }

  function renderDonut(items, total) {
    const wrap = document.getElementById("donutChartWrap");
    const legend = document.getElementById("donutLegend");

    const size = 140;
    const cx = 70;
    const cy = 70;
    const r = 52;
    const strokeWidth = 18;
    const circumference = 2 * Math.PI * r;

    let offset = 0;
    const segments = items.map((it) => {
      const pct = total > 0 ? it.value / total : 0;
      const dash = pct * circumference;
      const gap = circumference - dash;
      const circle = `<circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${it.color}" stroke-width="${strokeWidth}" stroke-dasharray="${dash.toFixed(2)} ${gap.toFixed(2)}" stroke-dashoffset="${(-offset).toFixed(2)}" transform="rotate(-90 ${cx} ${cy})" stroke-linecap="butt" />`;
      offset += dash;
      return circle;
    }).join("");

    const isDark = I18n.getTheme() === "dark";
    const trackColor = isDark ? "#232D5A" : "#E2E8F0";
    const mainTextColor = isDark ? "#F1F5FF" : "#131836";
    const subTextColor = isDark ? "#A2ADD1" : "#5B6484";

    wrap.innerHTML = `
      <svg viewBox="0 0 ${size} ${size}" role="img" aria-label="Total ${Calc.formatMAD(total)} MAD">
        <circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${trackColor}" stroke-width="${strokeWidth}" />
        ${segments}
        <text x="${cx}" y="${cy - 4}" text-anchor="middle" fill="${mainTextColor}" font-size="15" font-weight="800">${Calc.formatMAD(total)}</text>
        <text x="${cx}" y="${cy + 13}" text-anchor="middle" fill="${subTextColor}" font-size="10" font-weight="600">MAD</text>
      </svg>
    `;

    if (items.length === 0) {
      legend.innerHTML = `<li class="empty-state-mini">${I18n.t("emptyCharges")}</li>`;
      return;
    }

    legend.innerHTML = items.map((it) => {
      const pct = total > 0 ? Math.round((it.value / total) * 100) : 0;
      return `
        <li class="legend-item">
          <div class="legend-left">
            <span class="legend-swatch" style="background:${it.color}"></span>
            <span class="legend-name">${escapeHtml(it.label)}</span>
          </div>
          <div class="legend-right">
            <span class="legend-val">${Calc.formatMAD(it.value)} MAD</span>
            <span class="legend-pct">${pct} %</span>
          </div>
        </li>
      `;
    }).join("");
  }

  function renderDueList(dueItems) {
    const list = document.getElementById("dueList");
    if (!dueItems.length) {
      list.innerHTML = `<li class="empty-state-mini">${I18n.t("emptyDue")}</li>`;
      return;
    }

    list.innerHTML = dueItems.map((tx) => {
      const typeClass = tx.category === "Dépenses fixes" ? "fixed" : "variable";
      const initials = (tx.poste || "CH").slice(0, 2).toUpperCase();
      return `
        <li class="tx-item">
          <div class="tx-left">
            <div class="tx-icon ${typeClass}">${escapeHtml(initials)}</div>
            <div class="tx-info">
              <div class="tx-title">${escapeHtml(tx.poste || tx.category)}</div>
              <div class="tx-meta">${escapeHtml(tx.label || tx.category)} · ${Calc.formatShortDate(tx.date)}</div>
            </div>
          </div>
          <div class="tx-right">
            <div class="tx-amount">-${Calc.formatMAD(tx.amount)} MAD</div>
            <button type="button" class="btn-pay-now" data-pay-id="${tx.id}">${I18n.t("btnPayNow")}</button>
          </div>
        </li>
      `;
    }).join("");
  }

  /* ==================== ONGLET HISTORIQUE & FILTRES (ÉTAPE 3) ==================== */
  function populateHistoryPosteSelect() {
    const sel = document.getElementById("historyPosteFilter");
    if (!sel) return;
    const posteSet = new Set();
    if (state.categories) {
      if (state.historyCat === "all") {
        Object.values(state.categories).forEach((arr) => arr.forEach((p) => posteSet.add(p)));
      } else {
        (state.categories[state.historyCat] || []).forEach((p) => posteSet.add(p));
      }
    }
    state.transactions.forEach((t) => {
      if (state.historyCat === "all" || t.category === state.historyCat) {
        if (t.poste) posteSet.add(t.poste);
      }
    });
    const sorted = Array.from(posteSet).sort((a, b) => a.localeCompare(b, "fr"));
    const prevVal = state.historyPoste;
    sel.innerHTML = `<option value="all">${escapeHtml(I18n.t("allPostes"))}</option>` +
      sorted.map((p) => `<option value="${escapeHtml(p)}">${escapeHtml(p)}</option>`).join("");
    if (prevVal !== "all" && sorted.includes(prevVal)) {
      sel.value = prevVal;
    } else {
      state.historyPoste = "all";
      sel.value = "all";
    }
  }

  function getFilteredHistory() {
    const query = (state.historySearch || "").trim().toLowerCase();
    let start = null;
    let end = null;
    if (!state.historyScopeAll) {
      if (state.scope === "year") {
        start = `${state.year}-01-01`;
        end = `${state.year}-12-31`;
      } else {
        const m = state.month + 1;
        const lastDay = new Date(state.year, m, 0).getDate();
        const mm = String(m).padStart(2, "0");
        start = `${state.year}-${mm}-01`;
        end = `${state.year}-${mm}-${String(lastDay).padStart(2, "0")}`;
      }
    }

    return state.transactions.filter((tx) => {
      if (start && (tx.date < start || tx.date > end)) return false;
      if (state.historyCat !== "all" && tx.category !== state.historyCat) return false;
      if (state.historyPoste !== "all" && tx.poste !== state.historyPoste) return false;
      if (state.historyStatus !== "all") {
        const st = tx.status === "a_payer" ? "a_payer" : "paye";
        if (st !== state.historyStatus) return false;
      }
      if (query) {
        const hay = `${tx.poste} ${tx.label} ${tx.category} ${tx.amount} ${tx.date}`.toLowerCase();
        if (!hay.includes(query)) return false;
      }
      return true;
    });
  }

  function renderHistoryView() {
    const listEl = document.getElementById("historyList");
    if (!listEl) return;

    populateHistoryPosteSelect();

    const scopeBtn = document.getElementById("btnHistoryAllDates");
    const periodNote = document.getElementById("historyPeriodNote");
    if (state.historyScopeAll) {
      scopeBtn.textContent = I18n.t("histScopeAll");
      scopeBtn.classList.add("is-all");
      periodNote.textContent = I18n.t("histScopeAll");
    } else {
      scopeBtn.textContent = I18n.t("histScopePeriod");
      scopeBtn.classList.remove("is-all");
      periodNote.textContent = state.scope === "month"
        ? `${I18n.getMonthFull(state.month)} ${state.year}`
        : `${I18n.t("yearPrefix")} ${state.year}`;
    }

    document.querySelectorAll("[data-hcat]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.hcat === state.historyCat);
    });

    const filtered = getFilteredHistory();
    const cur = getUserCurrency();

    let sumIn = 0;
    let sumOut = 0;
    filtered.forEach((tx) => {
      if (tx.category === "Revenus") sumIn += tx.amount;
      else sumOut += tx.amount;
    });

    const countEl = document.getElementById("historyCountLabel");
    countEl.textContent = `${filtered.length} ${filtered.length > 1 ? "opérations" : "opération"}`;
    document.getElementById("historySumIn").textContent = `+${Calc.formatMAD(sumIn)} ${cur}`;
    document.getElementById("historySumOut").textContent = `-${Calc.formatMAD(sumOut)} ${cur}`;

    if (!filtered.length) {
      listEl.innerHTML = `<li class="empty-state-mini">${escapeHtml(I18n.t("emptyHistory"))}</li>`;
      return;
    }

    listEl.innerHTML = filtered.map((tx) => {
      const isIncome = tx.category === "Revenus";
      const isDue = tx.status === "a_payer";
      const typeClass = isIncome ? "income" : (tx.category === "Dépenses fixes" ? "fixed" : "variable");
      const initials = (tx.poste || tx.category || "OP").slice(0, 2).toUpperCase();
      const sign = isIncome ? "+" : "-";
      const statusText = isIncome
        ? (isDue ? I18n.t("statusPending") : I18n.t("statusReceived"))
        : (isDue ? I18n.t("statusDue") : I18n.t("statusPaid"));
      const isConfirmDel = state.confirmDeleteTxId === tx.id;
      const parts = Calc.parseDateParts(tx.date);
      const datePretty = `${String(parts.day).padStart(2, "0")} ${I18n.getMonthShort(parts.month - 1)} ${parts.year}`;

      return `
        <li class="history-item" data-tx-id="${escapeHtml(tx.id)}">
          <div class="history-top">
            <div class="tx-left">
              <div class="tx-icon ${typeClass}">${escapeHtml(initials)}</div>
              <div class="tx-info">
                <div class="tx-title">${escapeHtml(tx.poste || tx.category)}</div>
                <div class="tx-meta">${escapeHtml(tx.label || tx.category)} · ${escapeHtml(datePretty)}</div>
              </div>
            </div>
            <div class="history-amount ${isIncome ? "is-income" : ""}">${sign}${Calc.formatMAD(tx.amount)} ${escapeHtml(cur)}</div>
          </div>
          <div class="history-bottom">
            <button type="button" class="status-toggle-chip ${isDue ? "is-due" : "is-paid"}" data-hist-action="toggle-status" data-id="${escapeHtml(tx.id)}">${escapeHtml(statusText)}</button>
            <div class="history-actions">
              <button type="button" class="mini-action-btn" data-hist-action="edit" data-id="${escapeHtml(tx.id)}">${escapeHtml(I18n.t("btnEdit"))}</button>
              <button type="button" class="mini-action-btn danger" data-hist-action="delete" data-id="${escapeHtml(tx.id)}">${escapeHtml(isConfirmDel ? I18n.t("btnConfirm") : I18n.t("btnDelete"))}</button>
            </div>
          </div>
        </li>
      `;
    }).join("");
  }

  function bindHistoryEvents() {
    const searchInput = document.getElementById("historySearch");
    const clearBtn = document.getElementById("btnClearSearch");

    searchInput.addEventListener("input", () => {
      state.historySearch = searchInput.value;
      clearBtn.hidden = !state.historySearch;
      renderHistoryView();
    });

    clearBtn.addEventListener("click", () => {
      searchInput.value = "";
      state.historySearch = "";
      clearBtn.hidden = true;
      renderHistoryView();
    });

    document.getElementById("btnHistoryAllDates").addEventListener("click", () => {
      state.historyScopeAll = !state.historyScopeAll;
      renderHistoryView();
    });

    document.querySelectorAll("[data-hcat]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.historyCat = btn.dataset.hcat;
        state.historyPoste = "all";
        renderHistoryView();
      });
    });

    document.getElementById("historyPosteFilter").addEventListener("change", (e) => {
      state.historyPoste = e.target.value;
      renderHistoryView();
    });

    document.getElementById("historyStatusFilter").addEventListener("change", (e) => {
      state.historyStatus = e.target.value;
      renderHistoryView();
    });

    document.getElementById("historyList").addEventListener("click", async (e) => {
      const btn = e.target.closest("[data-hist-action]");
      if (!btn) return;
      const user = Auth.getCurrentUser();
      if (!user) return;
      const id = btn.dataset.id;
      const action = btn.dataset.histAction;
      const tx = state.transactions.find((t) => t.id === id);
      if (!tx) return;

      if (action === "toggle-status") {
        const nextStatus = tx.status === "a_payer" ? "paye" : "a_payer";
        await DB.saveTransaction(user.id, { ...tx, status: nextStatus });
        state.transactions = await DB.getTransactions(user.id);
        state.confirmDeleteTxId = null;
        renderAll();
        showToast(nextStatus === "paye" ? `« ${tx.poste} » marqué réglé ✓` : `« ${tx.poste} » remis en attente ⏳`);
      } else if (action === "edit") {
        state.confirmDeleteTxId = null;
        openTxSheet(tx);
      } else if (action === "delete") {
        if (state.confirmDeleteTxId !== id) {
          state.confirmDeleteTxId = id;
          renderHistoryView();
          return;
        }
        await DB.deleteTransaction(id);
        state.confirmDeleteTxId = null;
        state.transactions = await DB.getTransactions(user.id);
        renderAll();
        showToast("Opération supprimée.");
      }
    });
  }

  /* ==================== ONGLET POSTES PERSONNALISABLES ==================== */
  function renderPostesView() {
    if (!state.categories) return;
    document.getElementById("countFixed").textContent = (state.categories["Dépenses fixes"] || []).length;
    document.getElementById("countVariable").textContent = (state.categories["Dépenses variables"] || []).length;
    document.getElementById("countIncome").textContent = (state.categories["Revenus"] || []).length;

    document.querySelectorAll("[data-cat-tab]").forEach((btn) => {
      const active = btn.dataset.catTab === state.activeCatTab;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-selected", String(active));
    });

    const listEl = document.getElementById("posteList");
    const items = state.categories[state.activeCatTab] || [];

    if (!items.length) {
      listEl.innerHTML = `<li class="empty-state-mini">Aucun poste dans cette catégorie. Ajoutez-en un ci-dessus.</li>`;
      return;
    }

    listEl.innerHTML = items.map((name) => {
      const isEditing = state.editingPoste === name;
      const isConfirmDel = state.confirmDeletePoste === name;
      if (isEditing) {
        return `
          <li class="poste-item" data-poste="${escapeHtml(name)}">
            <input type="text" class="poste-edit-input" id="posteEditInput" value="${escapeHtml(name)}" aria-label="Nouveau nom du poste" />
            <div class="poste-actions">
              <button type="button" class="mini-action-btn save" data-poste-action="save-edit" data-poste="${escapeHtml(name)}">OK</button>
              <button type="button" class="mini-action-btn" data-poste-action="cancel-edit">✕</button>
            </div>
          </li>
        `;
      }
      return `
        <li class="poste-item" data-poste="${escapeHtml(name)}">
          <span class="poste-name">${escapeHtml(name)}</span>
          <div class="poste-actions">
            <button type="button" class="mini-action-btn" data-poste-action="edit" data-poste="${escapeHtml(name)}">${I18n.t("btnEdit")}</button>
            <button type="button" class="mini-action-btn danger" data-poste-action="delete" data-poste="${escapeHtml(name)}">${isConfirmDel ? I18n.t("btnConfirm") : I18n.t("btnDelete")}</button>
          </div>
        </li>
      `;
    }).join("");

    if (state.editingPoste) {
      const inp = document.getElementById("posteEditInput");
      if (inp) { inp.focus(); inp.select(); }
    }
  }

  function bindPostesEvents() {
    document.querySelectorAll("[data-cat-tab]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.activeCatTab = btn.dataset.catTab;
        state.editingPoste = null;
        state.confirmDeletePoste = null;
        renderPostesView();
      });
    });

    document.getElementById("addPosteForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      const user = Auth.getCurrentUser();
      if (!user) return;
      const input = document.getElementById("newPosteInput");
      try {
        state.categories = await DB.addPoste(user.id, state.activeCatTab, input.value);
        input.value = "";
        renderPostesView();
        showToast(`Poste ajouté dans ${state.activeCatTab}.`);
      } catch (err) {
        showToast(err.message);
      }
    });

    document.getElementById("posteList").addEventListener("click", async (e) => {
      const btn = e.target.closest("[data-poste-action]");
      if (!btn) return;
      const user = Auth.getCurrentUser();
      if (!user) return;
      const action = btn.dataset.posteAction;
      const poste = btn.dataset.poste;

      if (action === "edit") {
        state.editingPoste = poste;
        state.confirmDeletePoste = null;
        renderPostesView();
      } else if (action === "cancel-edit") {
        state.editingPoste = null;
        renderPostesView();
      } else if (action === "save-edit") {
        const inp = document.getElementById("posteEditInput");
        try {
          state.categories = await DB.renamePoste(user.id, state.activeCatTab, poste, inp ? inp.value : "");
          state.transactions = await DB.getTransactions(user.id);
          state.editingPoste = null;
          renderAll();
          showToast("Poste renommé !");
        } catch (err) {
          showToast(err.message);
        }
      } else if (action === "delete") {
        if (state.confirmDeletePoste !== poste) {
          state.confirmDeletePoste = poste;
          state.editingPoste = null;
          renderPostesView();
          return;
        }
        state.categories = await DB.deletePoste(user.id, state.activeCatTab, poste);
        state.confirmDeletePoste = null;
        renderPostesView();
        showToast(`Poste « ${poste} » supprimé.`);
      }
    });

    let resetCatConfirm = false;
    const resetCatBtn = document.getElementById("btnResetCategories");
    resetCatBtn.addEventListener("click", async () => {
      const user = Auth.getCurrentUser();
      if (!user) return;
      if (!resetCatConfirm) {
        resetCatConfirm = true;
        resetCatBtn.textContent = "Confirmer ?";
        setTimeout(() => { resetCatConfirm = false; resetCatBtn.textContent = "Par défaut"; }, 3500);
        return;
      }
      resetCatConfirm = false;
      resetCatBtn.textContent = "Par défaut";
      state.categories = await DB.resetCategories(user.id);
      renderPostesView();
      showToast("Liste des postes restaurée.");
    });
  }

  /* ==================== FICHE AJOUT RAPIDE (+) ==================== */
  function populateTxPosteSelect(selectedPoste) {
    const select = document.getElementById("txPoste");
    const list = (state.categories && state.categories[state.txCategory]) || [];
    if (!list.length) {
      select.innerHTML = `<option value="">— Créez un poste ci-dessus —</option>`;
      return;
    }
    select.innerHTML = list.map((p) => `<option value="${escapeHtml(p)}">${escapeHtml(p)}</option>`).join("");
    if (selectedPoste && list.includes(selectedPoste)) {
      select.value = selectedPoste;
    }
  }

  function updateTxCategoryUI(cat) {
    state.txCategory = cat;
    document.querySelectorAll("[data-cat-value]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.catValue === cat);
    });

    // Adapte les libellés de statut pour Revenus vs Charges
    const paidPill = document.getElementById("statusPillPaid");
    const duePill = document.getElementById("statusPillDue");
    if (cat === "Revenus") {
      paidPill.textContent = I18n.t("statusReceived");
      duePill.textContent = I18n.t("statusPending");
    } else {
      paidPill.textContent = I18n.t("statusPaid");
      duePill.textContent = I18n.t("statusDue");
    }
    populateTxPosteSelect();
  }

  function updateTxStatusUI(status) {
    state.txStatus = status;
    document.querySelectorAll("[data-status-value]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.statusValue === status);
    });
  }

  function openTxSheet(existingTx) {
    document.getElementById("txForm").reset();
    document.getElementById("quickPosteBox").hidden = true;
    showError("txError", "");

    if (existingTx && existingTx.id) {
      document.getElementById("txId").value = existingTx.id;
      document.getElementById("txSheetTitle").textContent = I18n.t("txEditTitle");
      document.getElementById("btnSubmitTx").textContent = I18n.t("btnUpdateTx");
      document.getElementById("txAmount").value = existingTx.amount;
      document.getElementById("txDate").value = existingTx.date;
      document.getElementById("txLabel").value = existingTx.label || "";
      updateTxCategoryUI(existingTx.category || "Dépenses fixes");
      // S'assure que le poste historique figure bien dans le select même s'il a été supprimé des postes
      const select = document.getElementById("txPoste");
      if (existingTx.poste && !Array.from(select.options).some((o) => o.value === existingTx.poste)) {
        const opt = document.createElement("option");
        opt.value = existingTx.poste;
        opt.textContent = existingTx.poste;
        select.appendChild(opt);
      }
      if (existingTx.poste) select.value = existingTx.poste;
      updateTxStatusUI(existingTx.status === "a_payer" ? "a_payer" : "paye");
      document.getElementById("txSheet").hidden = false;
      return;
    }

    document.getElementById("txId").value = "";
    document.getElementById("txSheetTitle").textContent = I18n.t("txNewTitle");
    document.getElementById("btnSubmitTx").textContent = I18n.t("btnSaveTx");

    // Date par défaut : aujourd'hui si même mois/année, sinon 1er du mois consulté
    const today = new Date();
    let defaultDate;
    if (state.scope === "month" && (state.year !== today.getFullYear() || state.month !== today.getMonth())) {
      defaultDate = `${state.year}-${String(state.month + 1).padStart(2, "0")}-01`;
    } else {
      defaultDate = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, "0")}-${String(today.getDate()).padStart(2, "0")}`;
    }
    document.getElementById("txDate").value = defaultDate;

    updateTxCategoryUI("Dépenses fixes");
    updateTxStatusUI("paye");
    document.getElementById("txSheet").hidden = false;
    setTimeout(() => document.getElementById("txAmount").focus(), 60);
  }

  function bindTxSheetEvents() {
    const sheet = document.getElementById("txSheet");

    document.getElementById("fabAdd").addEventListener("click", () => openTxSheet(null));
    document.getElementById("closeTxSheet").addEventListener("click", () => { sheet.hidden = true; });
    sheet.addEventListener("click", (e) => {
      if (e.target === sheet) sheet.hidden = true;
    });

    document.querySelectorAll("[data-cat-value]").forEach((btn) => {
      btn.addEventListener("click", () => updateTxCategoryUI(btn.dataset.catValue));
    });

    document.querySelectorAll("[data-status-value]").forEach((btn) => {
      btn.addEventListener("click", () => updateTxStatusUI(btn.dataset.statusValue));
    });

    // Création rapide d'un nouveau poste sans quitter la fiche d'ajout !
    const quickBox = document.getElementById("quickPosteBox");
    const quickInput = document.getElementById("quickPosteInput");
    document.getElementById("btnQuickNewPoste").addEventListener("click", () => {
      quickBox.hidden = !quickBox.hidden;
      if (!quickBox.hidden) { quickInput.value = ""; quickInput.focus(); }
    });

    document.getElementById("btnConfirmQuickPoste").addEventListener("click", async () => {
      const user = Auth.getCurrentUser();
      if (!user) return;
      const val = quickInput.value.trim();
      try {
        state.categories = await DB.addPoste(user.id, state.txCategory, val);
        populateTxPosteSelect(val);
        renderPostesView();
        quickBox.hidden = true;
        quickInput.value = "";
        showToast(`Poste « ${val} » créé !`);
      } catch (err) {
        showError("txError", err.message);
      }
    });

    // Soumission de l'opération
    document.getElementById("txForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      showError("txError", "");
      const user = Auth.getCurrentUser();
      if (!user) return;

      const amount = Number(document.getElementById("txAmount").value);
      const date = document.getElementById("txDate").value;
      const poste = document.getElementById("txPoste").value;
      const label = document.getElementById("txLabel").value.trim();
      const id = document.getElementById("txId").value || undefined;

      if (!amount || amount <= 0) {
        showError("txError", "Veuillez saisir un montant supérieur à 0 MAD.");
        return;
      }
      if (!date) {
        showError("txError", "Veuillez choisir une date.");
        return;
      }
      if (!poste) {
        showError("txError", "Veuillez choisir ou créer un poste.");
        return;
      }

      const saved = await DB.saveTransaction(user.id, {
        id,
        date,
        category: state.txCategory,
        poste,
        label,
        amount,
        status: state.txStatus
      });

      // Aligne la période affichée si l'utilisateur ajoute sur un autre mois
      const parts = Calc.parseDateParts(saved.date);
      state.year = parts.year;
      state.month = parts.month - 1;

      state.transactions = await DB.getTransactions(user.id);
      sheet.hidden = true;
      renderAll();
      showToast("Opération enregistrée !");
    });

    // Bouton rapide "✓ Payer" sur le Dashboard
    document.getElementById("dueList").addEventListener("click", async (e) => {
      const btn = e.target.closest("[data-pay-id]");
      if (!btn) return;
      const user = Auth.getCurrentUser();
      if (!user) return;
      const tx = state.transactions.find((t) => t.id === btn.dataset.payId);
      if (!tx) return;
      await DB.saveTransaction(user.id, { ...tx, status: "paye" });
      state.transactions = await DB.getTransactions(user.id);
      renderAll();
      showToast(`« ${tx.poste} » marqué comme payé ✓`);
    });
  }

  /* ==================== ONGLET OBJECTIFS, DETTES & EXCEL/CSV (ÉTAPE 4) ==================== */
  function renderTargetsView() {
    const listEl = document.getElementById("targetList");
    if (!listEl) return;

    const cur = getUserCurrency();
    const summary = Calc.computeTargetsSummary(state.transactions, state.targets);

    document.getElementById("targetsTotalAmount").innerHTML = `${Calc.formatMAD(summary.totalTarget)} <span class="currency">${escapeHtml(cur)}</span>`;
    document.getElementById("targetsOverallPct").textContent = `${summary.overallPct} %`;
    document.getElementById("targetsOverallBar").style.width = `${summary.overallPct}%`;
    document.getElementById("targetsSavedTotal").textContent = `${Calc.formatMAD(summary.totalAvailableSavings)} ${cur}`;
    document.getElementById("targetsUnallocated").textContent = `${Calc.formatMAD(summary.unallocatedSavings)} ${cur}`;

    if (!summary.items.length) {
      listEl.innerHTML = `<li class="empty-state-mini">Aucun objectif défini. Appuyez sur <strong>+ Objectif</strong> pour en créer un.</li>`;
    } else {
      listEl.innerHTML = summary.items.map((tg) => {
        const isConfirmDel = state.confirmDeleteTargetId === tg.id;
        return `
          <li class="target-item" data-target-id="${escapeHtml(tg.id)}">
            <div class="target-row-top">
              <span class="target-name">${escapeHtml(tg.name)}</span>
              <span class="target-pct-pill">${tg.achievedPct} %</span>
            </div>
            <div class="target-bar-track">
              <div class="target-bar-fill" style="width:${tg.achievedPct}%"></div>
            </div>
            <div class="target-amounts">
              <span>Épargné : <strong>${Calc.formatMAD(tg.savedAmount)} ${escapeHtml(cur)}</strong></span>
              <span>Cible : <strong>${Calc.formatMAD(tg.targetAmount)} ${escapeHtml(cur)}</strong></span>
            </div>
            <div class="target-actions">
              <span class="target-rem-text">Reste : ${Calc.formatMAD(tg.remaining)} ${escapeHtml(cur)}</span>
              <div class="history-actions">
                <button type="button" class="mini-action-btn" data-tg-action="edit" data-id="${escapeHtml(tg.id)}">${escapeHtml(I18n.t("btnEdit"))}</button>
                <button type="button" class="mini-action-btn danger" data-tg-action="delete" data-id="${escapeHtml(tg.id)}">${escapeHtml(isConfirmDel ? I18n.t("btnConfirm") : I18n.t("btnDelete"))}</button>
              </div>
            </div>
          </li>
        `;
      }).join("");
    }

    // Dettes & Créances
    const dc = Calc.computeDebtsAndReceivables(state.transactions);
    document.getElementById("totalDebtsVal").textContent = `${Calc.formatMAD(dc.totalDebts)} ${cur}`;
    document.getElementById("totalReceivablesVal").textContent = `${Calc.formatMAD(dc.totalReceivables)} ${cur}`;

    const detailEl = document.getElementById("debtDetailList");
    const combined = [
      ...dc.debtItems.map((x) => ({ ...x, kind: "debt" })),
      ...dc.receivableItems.map((x) => ({ ...x, kind: "rec" }))
    ];
    if (!combined.length) {
      detailEl.innerHTML = `<li class="empty-state-mini">Aucun mouvement Crédit, Leasing ou Créance détecté pour le moment.</li>`;
    } else {
      detailEl.innerHTML = combined.map((item) => `
        <li class="debt-detail-row">
          <div>
            <strong>${escapeHtml(item.poste)}</strong>
            <span class="debt-tag ${item.kind === "debt" ? "is-debt" : "is-rec"}">${item.kind === "debt" ? "Dette" : "Créance"}</span>
          </div>
          <strong>${Calc.formatMAD(item.amount)} ${escapeHtml(cur)}</strong>
        </li>
      `).join("");
    }
  }

  function openTargetSheet(existing) {
    const sheet = document.getElementById("targetSheet");
    document.getElementById("targetForm").reset();
    showError("targetError", "");

    if (existing && existing.id) {
      document.getElementById("targetId").value = existing.id;
      document.getElementById("targetSheetTitle").textContent = I18n.t("targetEditTitle");
      document.getElementById("targetName").value = existing.name;
      document.getElementById("targetAmount").value = existing.targetAmount;
      document.getElementById("targetSaved").value = existing.savedAmount || 0;
    } else {
      document.getElementById("targetId").value = "";
      document.getElementById("targetSheetTitle").textContent = I18n.t("targetNewTitle");
      document.getElementById("targetSaved").value = 0;
    }
    sheet.hidden = false;
    setTimeout(() => document.getElementById("targetName").focus(), 60);
  }

  function bindTargetsAndExcelEvents() {
    const sheet = document.getElementById("targetSheet");

    document.getElementById("btnAddTarget").addEventListener("click", () => openTargetSheet(null));
    document.getElementById("closeTargetSheet").addEventListener("click", () => { sheet.hidden = true; });
    sheet.addEventListener("click", (e) => {
      if (e.target === sheet) sheet.hidden = true;
    });

    document.getElementById("targetForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      showError("targetError", "");
      const user = Auth.getCurrentUser();
      if (!user) return;
      const id = document.getElementById("targetId").value || undefined;
      const name = document.getElementById("targetName").value;
      const targetAmount = Number(document.getElementById("targetAmount").value);
      const savedAmount = Number(document.getElementById("targetSaved").value || 0);
      const prev = id ? state.targets.find((t) => t.id === id) : null;

      try {
        await DB.saveTarget(user.id, {
          id,
          name,
          targetAmount,
          savedAmount,
          order: prev ? prev.order : undefined
        });
        state.targets = await DB.getTargets(user.id);
        sheet.hidden = true;
        renderTargetsView();
        showToast(id ? "Objectif mis à jour ✓" : "Nouvel objectif ajouté ✓");
      } catch (err) {
        showError("targetError", err.message);
      }
    });

    document.getElementById("targetList").addEventListener("click", async (e) => {
      const btn = e.target.closest("[data-tg-action]");
      if (!btn) return;
      const user = Auth.getCurrentUser();
      if (!user) return;
      const id = btn.dataset.id;
      const action = btn.dataset.tgAction;
      const tg = state.targets.find((t) => t.id === id);
      if (!tg) return;

      if (action === "edit") {
        state.confirmDeleteTargetId = null;
        openTargetSheet(tg);
      } else if (action === "delete") {
        if (state.confirmDeleteTargetId !== id) {
          state.confirmDeleteTargetId = id;
          renderTargetsView();
          return;
        }
        await DB.deleteTarget(id);
        state.confirmDeleteTargetId = null;
        state.targets = await DB.getTargets(user.id);
        renderTargetsView();
        showToast(`Objectif « ${tg.name} » supprimé.`);
      }
    });

    // Mode d'import (Fusionner / Remplacer)
    document.querySelectorAll("[data-import-mode]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.importMode = btn.dataset.importMode;
        document.querySelectorAll("[data-import-mode]").forEach((b) => {
          b.classList.toggle("active", b === btn);
        });
      });
    });

    // Import Excel (.xlsx) / CSV
    document.getElementById("importExcelInput").addEventListener("change", async (e) => {
      const file = e.target.files && e.target.files[0];
      const user = Auth.getCurrentUser();
      if (!file || !user) return;
      try {
        const parsed = await ExcelIO.parseImportFile(file);
        const res = await DB.importUserData(user.id, parsed, state.importMode);
        await loadUserData();
        showToast(`Import réussi : ${res.importedTxCount} opération(s), ${res.importedTargetsCount} objectif(s) ✓`);
      } catch (err) {
        showToast(err.message || "Erreur lors de l'import du fichier.");
      } finally {
        e.target.value = "";
      }
    });

    // Export Excel (.xlsx)
    document.getElementById("btnExportXlsx").addEventListener("click", () => {
      try {
        ExcelIO.exportToExcel(state.transactions, state.categories, state.targets);
        showToast("Export Excel (.xlsx) téléchargé ✓");
      } catch (err) {
        showToast(err.message || "Erreur export Excel.");
      }
    });

    // Export CSV (.csv)
    document.getElementById("btnExportCsv").addEventListener("click", () => {
      try {
        ExcelIO.exportToCsv(state.transactions);
        showToast("Export CSV téléchargé ✓");
      } catch (err) {
        showToast(err.message || "Erreur export CSV.");
      }
    });
  }

  /* ==================== NAVIGATION & PÉRIODE ==================== */
  function switchTab(tabName) {
    document.querySelectorAll(".tab-view").forEach((v) => {
      v.classList.toggle("active", v.id === `view-${tabName}`);
    });
    document.querySelectorAll(".nav-item").forEach((btn) => {
      const active = btn.dataset.tab === tabName;
      btn.classList.toggle("active", active);
      if (active) btn.setAttribute("aria-current", "page");
      else btn.removeAttribute("aria-current");
    });
  }

  function bindNavEvents() {
    document.querySelectorAll(".nav-item").forEach((btn) => {
      btn.addEventListener("click", () => switchTab(btn.dataset.tab));
    });

    document.querySelectorAll("[data-go-tab]").forEach((btn) => {
      btn.addEventListener("click", () => switchTab(btn.dataset.goTab));
    });

    document.querySelectorAll("[data-chart-mode]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.chartMode = btn.dataset.chartMode;
        document.querySelectorAll("[data-chart-mode]").forEach((b) => {
          const isActive = b === btn;
          b.classList.toggle("active", isActive);
          b.setAttribute("aria-selected", String(isActive));
        });
        renderDashboard();
      });
    });

    document.getElementById("prevMonth").addEventListener("click", () => {
      if (state.scope === "month") {
        state.month--;
        if (state.month < 0) { state.month = 11; state.year--; }
      } else {
        state.year--;
      }
      renderPeriod();
      renderDashboard();
      renderHistoryView();
    });

    document.getElementById("nextMonth").addEventListener("click", () => {
      if (state.scope === "month") {
        state.month++;
        if (state.month > 11) { state.month = 0; state.year++; }
      } else {
        state.year++;
      }
      renderPeriod();
      renderDashboard();
      renderHistoryView();
    });

    document.getElementById("toggleScope").addEventListener("click", () => {
      state.scope = state.scope === "month" ? "year" : "month";
      renderPeriod();
      renderDashboard();
      renderHistoryView();
    });
  }

  /* ==================== PRÉFÉRENCES (LANGUE, PACKS & THÈME) ==================== */
  function renderLangPacksList() {
    const list = document.getElementById("langPackList");
    if (!list) return;
    list.innerHTML = I18n.DOWNLOADABLE_CATALOG.map((item) => {
      const installed = I18n.isLanguageInstalled(item.code);
      return `
        <li class="lang-pack-row">
          <div class="lang-pack-info">
            <strong>${escapeHtml(item.name)}</strong>
            <small>${escapeHtml(item.region)}</small>
          </div>
          ${installed
            ? `<span class="pack-installed-badge">${I18n.t("packInstalled")}</span>`
            : `<button type="button" class="btn-outline-sm" data-download-lang="${item.code}">${I18n.t("btnDownloadPack")}</button>`
          }
        </li>
      `;
    }).join("");
  }

  function refreshLanguageUI() {
    setAuthView(state.authView);
    renderLangPacksList();
    if (Auth.isUnlocked()) renderAll();
  }

  function bindPrefsEvents() {
    const prefsSheet = document.getElementById("prefsSheet");
    const packsDrawer = document.getElementById("langPacksDrawer");
    const toggleBtn = document.getElementById("btnToggleLangPacks");

    document.getElementById("btnAuthPrefs").addEventListener("click", () => {
      renderLangPacksList();
      prefsSheet.hidden = false;
    });
    document.getElementById("closePrefsSheet").addEventListener("click", () => {
      prefsSheet.hidden = true;
    });
    prefsSheet.addEventListener("click", (e) => {
      if (e.target === prefsSheet) prefsSheet.hidden = true;
    });

    document.getElementById("btnOpenLangPacksFromSettings").addEventListener("click", () => {
      document.getElementById("securitySheet").hidden = true;
      renderLangPacksList();
      packsDrawer.hidden = false;
      toggleBtn.textContent = I18n.t("btnHideMoreLangs");
      prefsSheet.hidden = false;
    });

    toggleBtn.addEventListener("click", () => {
      packsDrawer.hidden = !packsDrawer.hidden;
      toggleBtn.textContent = packsDrawer.hidden ? I18n.t("btnMoreLangs") : I18n.t("btnHideMoreLangs");
      if (!packsDrawer.hidden) renderLangPacksList();
    });

    document.getElementById("langPackList").addEventListener("click", async (e) => {
      const btn = e.target.closest("[data-download-lang]");
      if (!btn) return;
      const code = btn.dataset.downloadLang;
      btn.disabled = true;
      btn.textContent = "...";
      try {
        const pack = await I18n.downloadLanguagePack(code);
        I18n.applyLanguage(pack.code);
        refreshLanguageUI();
        showToast(`${pack.name} téléchargé et activé (hors ligne) ✓`);
      } catch (err) {
        btn.disabled = false;
        btn.textContent = I18n.t("btnDownloadPack");
        showToast(err.message || "Erreur de téléchargement.");
      }
    });

    document.getElementById("importLangFile").addEventListener("change", async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        const text = await file.text();
        const json = JSON.parse(text);
        const pack = I18n.registerPackObject(json);
        I18n.applyLanguage(pack.code);
        refreshLanguageUI();
        showToast(`Module « ${pack.name} » importé et activé ✓`);
      } catch (err) {
        showToast(err.message || "Fichier JSON de langue invalide.");
      } finally {
        e.target.value = "";
      }
    });

    document.querySelectorAll("[data-theme-choice]").forEach((btn) => {
      btn.addEventListener("click", () => {
        I18n.applyTheme(btn.dataset.themeChoice);
        if (Auth.isUnlocked()) renderDashboard();
      });
    });

    document.querySelectorAll("[data-lang-select]").forEach((sel) => {
      sel.addEventListener("change", () => {
        I18n.applyLanguage(sel.value);
        refreshLanguageUI();
      });
    });
  }

  function registerServiceWorker() {
    if ("serviceWorker" in navigator) {
      window.addEventListener("load", () => {
        navigator.serviceWorker.register("./sw.js").catch(() => {});
      });
    }
  }

  I18n.init();
  registerServiceWorker();
  bindPrefsEvents();
  bindNavEvents();
  bindAuthEvents();
  bindAutoLockWatchers();
  bindPostesEvents();
  bindHistoryEvents();
  bindTargetsAndExcelEvents();
  bindTxSheetEvents();
  bindReportEvents();
  refreshAuthScreen();
})();

/* ============================================================
   Portfolio — Moteur de Calcul Fidèle à finance.xlsx
   Reproduit exactement :
   - BaseRelevé : Solde (+Revenus / -Dépenses), Année, Mois, Mois lettre
   - Dashboard / à ne pas toucher :
     * Solde fin de période (réel / payé & prévisionnel)
     * Épargne de la période (N5 - N4 - Epargne)
     * Charges du mois (Fixes + Variables) & Reste à payer
     * Taux d'endettement (-Somme Crédits / Revenus)
     * Répartition Donut (Catégories & Top 5 Postes + Autre)
   ============================================================ */

(function (global) {
  const MONTHS_SHORT_FR = [
    "Janv", "Févr", "Mars", "Avr", "Mai", "Juin",
    "Juil", "Août", "Sept", "Oct", "Nov", "Déc"
  ];

  const MONTHS_FULL_FR = [
    "Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
    "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"
  ];

  const DONUT_PALETTE = [
    "#2B3A99", "#6E1E9C", "#E3642B", "#F59E0B", "#4F46E5", "#94A3B8"
  ];

  function parseDateParts(dateStr) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec((dateStr || "").trim());
    if (!m) {
      const now = new Date();
      return {
        year: now.getFullYear(),
        month: now.getMonth() + 1,
        day: now.getDate(),
        iso: `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`
      };
    }
    return {
      year: Number(m[1]),
      month: Number(m[2]),
      day: Number(m[3]),
      iso: `${m[1]}-${m[2]}-${m[3]}`
    };
  }

  function buildTransaction(raw) {
    const parts = parseDateParts(raw.date);
    const amount = Math.abs(Number(raw.amount) || 0);
    const category = raw.category || "Dépenses variables";
    // Formule Excel Base!G : =IF(catégorie="Revenus", Montant, -Montant)
    const solde = category === "Revenus" ? amount : -amount;
    const status = raw.status === "a_payer" ? "a_payer" : "paye";

    return {
      id: raw.id,
      userId: raw.userId,
      date: parts.iso,
      category,
      poste: (raw.poste || "").trim(),
      label: (raw.label || "").trim(),
      amount,
      status,
      solde,
      year: parts.year,
      month: parts.month,
      monthLabel: MONTHS_SHORT_FR[parts.month - 1] || "",
      createdAt: raw.createdAt || new Date().toISOString()
    };
  }

  function getPeriodBounds(year, monthZeroBased, scope) {
    if (scope === "year") {
      return {
        start: `${year}-01-01`,
        end: `${year}-12-31`
      };
    }
    const m = monthZeroBased + 1;
    const lastDay = new Date(year, m, 0).getDate();
    const mm = String(m).padStart(2, "0");
    return {
      start: `${year}-${mm}-01`,
      end: `${year}-${mm}-${String(lastDay).padStart(2, "0")}`
    };
  }

  function isDebtPoste(poste) {
    const s = (poste || "").toLowerCase();
    return s.includes("crédit") || s.includes("credit") || s.includes("leasing") || s.includes("dette");
  }

  function isSavingsPoste(poste) {
    const s = (poste || "").toLowerCase().trim();
    return s === "epargne" || s === "épargne";
  }

  function computeDashboard(transactions, year, monthZeroBased, scope) {
    const { start, end } = getPeriodBounds(year, monthZeroBased, scope);

    // Soldes cumulés (exactement comme SUMIF(Base!B:B, "<"&DateMin / "<="&DateMax, Base!G:G))
    let realBalanceStart = 0;
    let realBalanceEnd = 0;
    let forecastBalanceEnd = 0;

    // Agrégats de la période sélectionnée
    let periodIncomeReal = 0;
    let periodIncomeAll = 0;
    let periodFixedAll = 0;
    let periodVariableAll = 0;
    let periodRemainingDue = 0;
    let periodRemainingCount = 0;
    let periodDebtExpenses = 0;
    let periodSavingsPosteSolde = 0;

    const posteTotals = new Map();
    const dueItems = [];

    for (const tx of transactions) {
      const solde = tx.category === "Revenus" ? tx.amount : -tx.amount;
      const isPaid = tx.status !== "a_payer";
      const inPeriod = tx.date >= start && tx.date <= end;

      if (tx.date < start && isPaid) {
        realBalanceStart += solde;
      }
      if (tx.date <= end) {
        forecastBalanceEnd += solde;
        if (isPaid) realBalanceEnd += solde;
      }

      if (!inPeriod) continue;

      if (tx.category === "Revenus") {
        periodIncomeAll += tx.amount;
        if (isPaid) periodIncomeReal += tx.amount;
      } else {
        if (tx.category === "Dépenses fixes") periodFixedAll += tx.amount;
        else periodVariableAll += tx.amount;

        if (!isPaid) {
          periodRemainingDue += tx.amount;
          periodRemainingCount += 1;
          dueItems.push(tx);
        }

        if (isDebtPoste(tx.poste)) {
          periodDebtExpenses += tx.amount;
        }

        const key = tx.poste || "Autre";
        posteTotals.set(key, (posteTotals.get(key) || 0) + tx.amount);
      }

      if (isSavingsPoste(tx.poste) && isPaid) {
        periodSavingsPosteSolde += solde;
      }
    }

    // Formule Excel 'à ne pas toucher'!N6 : SoldeFin - SoldeDebut - Somme(Poste="Epargne")
    const periodSavings = realBalanceEnd - realBalanceStart - periodSavingsPosteSolde;
    const totalCharges = periodFixedAll + periodVariableAll;

    // Formule Excel 'à ne pas toucher'!Q18 : Crédits / Revenus
    const debtRatio = periodIncomeAll > 0 ? (periodDebtExpenses / periodIncomeAll) * 100 : 0;

    // Graphique Donut — Mode Catégories
    const categoryBreakdown = [];
    if (periodFixedAll > 0) {
      categoryBreakdown.push({ label: "Dépenses fixes", value: periodFixedAll, color: "#2B3A99" });
    }
    if (periodVariableAll > 0) {
      categoryBreakdown.push({ label: "Dépenses variables", value: periodVariableAll, color: "#E3642B" });
    }

    // Graphique Donut — Mode Postes (Top 5 + Autres postes, fidèle à Excel)
    const sortedPostes = Array.from(posteTotals.entries())
      .map(([label, value]) => ({ label, value }))
      .sort((a, b) => b.value - a.value);

    const posteBreakdown = [];
    const top5 = sortedPostes.slice(0, 5);
    top5.forEach((item, i) => {
      posteBreakdown.push({
        label: item.label,
        value: item.value,
        color: DONUT_PALETTE[i] || "#4F46E5"
      });
    });
    if (sortedPostes.length > 5) {
      const otherSum = sortedPostes.slice(5).reduce((s, x) => s + x.value, 0);
      if (otherSum > 0) {
        posteBreakdown.push({
          label: "Autres postes",
          value: otherSum,
          color: DONUT_PALETTE[5]
        });
      }
    }

    // Trie les charges à payer par date croissante (les plus urgentes en premier)
    dueItems.sort((a, b) => a.date.localeCompare(b.date));

    // Courbe "Soldes fin de mois" Jan -> Déc pour l'année sélectionnée (chart1 de finance.xlsx)
    const monthlyBalances = [];
    const maxTxDate = transactions.reduce((max, t) => (t.date > max ? t.date : max), "");
    const todayIso = formatIsoDate(new Date());
    const cutoffIso = maxTxDate > todayIso ? maxTxDate : todayIso;

    for (let mIdx = 0; mIdx < 12; mIdx++) {
      const lastDay = new Date(year, mIdx + 1, 0).getDate();
      const monthEnd = `${year}-${String(mIdx + 1).padStart(2, "0")}-${String(lastDay).padStart(2, "0")}`;
      if (monthEnd > cutoffIso && mIdx > monthZeroBased) {
        monthlyBalances.push({ month: mIdx, value: null });
        continue;
      }
      let cum = 0;
      for (const tx of transactions) {
        if (tx.status !== "a_payer" && tx.date <= monthEnd) {
          cum += tx.category === "Revenus" ? tx.amount : -tx.amount;
        }
      }
      monthlyBalances.push({ month: mIdx, value: cum });
    }

    const budgetRatio = periodIncomeAll > 0 ? Math.min(100, Math.round((totalCharges / periodIncomeAll) * 100)) : (totalCharges > 0 ? 100 : 0);

    return {
      realBalanceEnd,
      forecastBalanceEnd,
      periodSavings,
      totalCharges,
      periodFixedAll,
      periodVariableAll,
      periodRemainingDue,
      periodRemainingCount,
      periodIncomeAll,
      periodIncomeReal,
      debtRatio,
      budgetRatio,
      categoryBreakdown,
      posteBreakdown,
      dueItems,
      monthlyBalances
    };
  }

  function formatMAD(num) {
    return new Intl.NumberFormat("fr-FR", { maximumFractionDigits: 2 }).format(num || 0);
  }

  function formatSignedMAD(num) {
    const val = num || 0;
    const prefix = val > 0 ? "+" : "";
    return `${prefix}${formatMAD(val)} MAD`;
  }

  function formatShortDate(iso) {
    const p = parseDateParts(iso);
    return `${String(p.day).padStart(2, "0")} ${MONTHS_SHORT_FR[p.month - 1]}`;
  }

  function formatIsoDate(d) {
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }

  function computeRangeSummary(transactions, start, end) {
    let realBalanceStart = 0;
    let realBalanceEnd = 0;
    let forecastBalanceEnd = 0;
    let income = 0;
    let fixed = 0;
    let variable = 0;
    let remainingDue = 0;
    let remainingCount = 0;
    let debtExpenses = 0;
    const posteTotals = new Map();

    for (const tx of transactions) {
      const solde = tx.category === "Revenus" ? tx.amount : -tx.amount;
      const isPaid = tx.status !== "a_payer";
      if (tx.date < start && isPaid) realBalanceStart += solde;
      if (tx.date <= end) {
        forecastBalanceEnd += solde;
        if (isPaid) realBalanceEnd += solde;
      }
      if (tx.date < start || tx.date > end) continue;

      if (tx.category === "Revenus") {
        income += tx.amount;
      } else {
        if (tx.category === "Dépenses fixes") fixed += tx.amount;
        else variable += tx.amount;
        if (!isPaid) {
          remainingDue += tx.amount;
          remainingCount += 1;
        }
        if (isDebtPoste(tx.poste)) debtExpenses += tx.amount;
        const key = tx.poste || "Autre";
        posteTotals.set(key, (posteTotals.get(key) || 0) + tx.amount);
      }
    }

    const totalCharges = fixed + variable;
    const topPostes = Array.from(posteTotals.entries())
      .map(([name, amount]) => ({ name, amount }))
      .sort((a, b) => b.amount - a.amount)
      .slice(0, 3);

    return {
      start,
      end,
      realBalanceEnd,
      forecastBalanceEnd,
      periodSavings: realBalanceEnd - realBalanceStart,
      income,
      fixed,
      variable,
      totalCharges,
      remainingDue,
      remainingCount,
      debtRatio: income > 0 ? (debtExpenses / income) * 100 : 0,
      topPostes
    };
  }

  function computePeriodReport(transactions, frequency) {
    const today = new Date();
    const y = today.getFullYear();
    const m = today.getMonth();
    let start;
    let end;
    let title;
    let periodLabel;
    let freqLabel;

    if (frequency === "weekly") {
      // Semaine en cours (Lundi -> Dimanche)
      const dayOfWeek = (today.getDay() + 6) % 7; // 0 = Lundi
      const monday = new Date(y, m, today.getDate() - dayOfWeek);
      const sunday = new Date(y, m, today.getDate() - dayOfWeek + 6);
      start = formatIsoDate(monday);
      end = formatIsoDate(sunday);
      freqLabel = "Hebdomadaire";
      title = "Rapport financier hebdomadaire";
      periodLabel = `Du ${formatShortDate(start)} au ${formatShortDate(end)} ${y}`;
    } else if (frequency === "quarterly") {
      const q = Math.floor(m / 3); // 0..3
      const qStartMonth = q * 3;
      const qEndDate = new Date(y, qStartMonth + 3, 0);
      start = `${y}-${String(qStartMonth + 1).padStart(2, "0")}-01`;
      end = formatIsoDate(qEndDate);
      freqLabel = "Trimestriel";
      title = `Rapport financier — T${q + 1} ${y}`;
      periodLabel = `${MONTHS_FULL_FR[qStartMonth]} à ${MONTHS_FULL_FR[qStartMonth + 2]} ${y}`;
    } else {
      const lastDay = new Date(y, m + 1, 0).getDate();
      const mm = String(m + 1).padStart(2, "0");
      start = `${y}-${mm}-01`;
      end = `${y}-${mm}-${String(lastDay).padStart(2, "0")}`;
      freqLabel = "Mensuel";
      title = `Rapport financier — ${MONTHS_FULL_FR[m]} ${y}`;
      periodLabel = `${MONTHS_FULL_FR[m]} ${y}`;
    }

    return {
      frequency: frequency === "none" ? "monthly" : frequency,
      freqLabel,
      title,
      periodLabel,
      ...computeRangeSummary(transactions, start, end)
    };
  }

  function formatReportEmailText(user, report) {
    const topLines = report.topPostes.length
      ? report.topPostes.map((p, i) => `  ${i + 1}. ${p.name} : ${formatMAD(p.amount)} MAD`).join("\n")
      : "  Aucune dépense enregistrée sur cette période.";

    const debtStr = new Intl.NumberFormat("fr-FR", { maximumFractionDigits: 1 }).format(report.debtRatio);

    return [
      `Bonjour ${user.username},`,
      ``,
      `Voici votre bref statut financier Portefolio (${report.freqLabel} — ${report.periodLabel}) :`,
      ``,
      `• Solde actuel (réel) : ${formatMAD(report.realBalanceEnd)} MAD`,
      `• Solde prévisionnel : ${formatMAD(report.forecastBalanceEnd)} MAD`,
      `• Revenus de la période : ${formatMAD(report.income)} MAD`,
      `• Total des charges : ${formatMAD(report.totalCharges)} MAD (Fixes : ${formatMAD(report.fixed)} MAD | Variables : ${formatMAD(report.variable)} MAD)`,
      `• Reste à payer : ${formatMAD(report.remainingDue)} MAD (${report.remainingCount} charge${report.remainingCount > 1 ? "s" : ""})`,
      `• Épargne de la période : ${formatSignedMAD(report.periodSavings)}`,
      `• Taux d'endettement : ${debtStr} %`,
      ``,
      `Top postes de dépenses :`,
      topLines,
      ``,
      `— Généré hors ligne par Portefolio`
    ].join("\n");
  }

  function isReceivablePoste(poste) {
    const s = (poste || "").toLowerCase();
    return s.includes("créance") || s.includes("creance");
  }

  function computeTargetsSummary(transactions, targets) {
    // Reproduit Targets!D10 = SUM(Base!G:G) pour les opérations réglées
    let totalAvailableSavings = 0;
    for (const tx of (transactions || [])) {
      if (tx.status !== "a_payer") {
        totalAvailableSavings += tx.category === "Revenus" ? tx.amount : -tx.amount;
      }
    }

    let totalTarget = 0;
    let allocatedSavings = 0;
    const enriched = (targets || []).map((tg) => {
      const targetAmount = Math.max(0, Number(tg.targetAmount) || 0);
      const savedAmount = Math.max(0, Number(tg.savedAmount) || 0);
      const remaining = Math.max(0, targetAmount - savedAmount);
      const achievedPct = targetAmount > 0 ? Math.min(100, Math.round((savedAmount / targetAmount) * 100)) : 0;
      totalTarget += targetAmount;
      allocatedSavings += savedAmount;
      return {
        ...tg,
        targetAmount,
        savedAmount,
        remaining,
        achievedPct,
        remainingPct: Math.max(0, 100 - achievedPct)
      };
    });

    // Exactement Targets!D2 = D10 - SUM(D4:D9)
    const unallocatedSavings = totalAvailableSavings - allocatedSavings;
    const remainingTotal = Math.max(0, totalTarget - totalAvailableSavings);
    const overallPct = totalTarget > 0 ? Math.min(100, Math.max(0, Math.round((totalAvailableSavings / totalTarget) * 100))) : 0;

    return {
      totalTarget,
      totalAvailableSavings,
      allocatedSavings,
      unallocatedSavings,
      remainingTotal,
      overallPct,
      items: enriched
    };
  }

  function computeDebtsAndReceivables(transactions) {
    // Reproduit la feuille 'Dettes & Créances' (*Crédit* / *Créance*)
    const debtMap = new Map();
    const recMap = new Map();

    for (const tx of (transactions || [])) {
      const solde = tx.category === "Revenus" ? tx.amount : -tx.amount;
      const poste = tx.poste || "";
      if (isDebtPoste(poste)) {
        debtMap.set(poste, (debtMap.get(poste) || 0) + solde);
      }
      if (isReceivablePoste(poste)) {
        recMap.set(poste, (recMap.get(poste) || 0) + solde);
      }
    }

    const debtItems = Array.from(debtMap.entries())
      .map(([poste, net]) => ({ poste, amount: Math.abs(net), net }))
      .sort((a, b) => b.amount - a.amount);

    const receivableItems = Array.from(recMap.entries())
      .map(([poste, net]) => ({ poste, amount: Math.abs(net), net }))
      .sort((a, b) => b.amount - a.amount);

    const totalDebts = debtItems.reduce((s, x) => s + x.amount, 0);
    const totalReceivables = receivableItems.reduce((s, x) => s + x.amount, 0);

    return { totalDebts, totalReceivables, debtItems, receivableItems };
  }

  global.PortfolioCalc = {
    MONTHS_SHORT_FR,
    MONTHS_FULL_FR,
    parseDateParts,
    buildTransaction,
    computeDashboard,
    computeTargetsSummary,
    computeDebtsAndReceivables,
    computePeriodReport,
    formatReportEmailText,
    formatMAD,
    formatSignedMAD,
    formatShortDate
  };
})(window);

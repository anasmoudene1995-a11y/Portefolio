/* ============================================================
   Portfolio / Portefolio — Import & Export Excel (.xlsx) & CSV
   - 100 % hors ligne via SheetJS local (vendor/xlsx.full.min.js)
   - Import natif compatible avec finance.xlsx (Base, Liste des catégories, Targets)
   - Export multi-feuilles .xlsx fidèle à finance.xlsx + Export .csv UTF-8 BOM
   ============================================================ */

(function (global) {
  function normalizeHeader(str) {
    return String(str || "")
      .trim()
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "");
  }

  function toIsoDate(val) {
    if (!val && val !== 0) return null;
    if (val instanceof Date && !isNaN(val.getTime())) {
      const y = val.getFullYear();
      const m = String(val.getMonth() + 1).padStart(2, "0");
      const d = String(val.getDate()).padStart(2, "0");
      return `${y}-${m}-${d}`;
    }
    if (typeof val === "number" && val > 20000 && val < 90000) {
      // Numéro de série Excel (base 1899-12-30)
      const utcDays = Math.floor(val - 25569);
      const dt = new Date(utcDays * 86400 * 1000);
      if (!isNaN(dt.getTime())) {
        return dt.toISOString().slice(0, 10);
      }
    }
    const s = String(val).trim();
    const iso = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/.exec(s);
    if (iso) {
      return `${iso[1]}-${String(iso[2]).padStart(2, "0")}-${String(iso[3]).padStart(2, "0")}`;
    }
    const dmy = /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/.exec(s);
    if (dmy) {
      return `${dmy[3]}-${String(dmy[2]).padStart(2, "0")}-${String(dmy[1]).padStart(2, "0")}`;
    }
    return null;
  }

  function parseNumber(val) {
    if (typeof val === "number") return isFinite(val) ? val : 0;
    const cleaned = String(val || "")
      .replace(/\s|\u00A0|\u202F/g, "")
      .replace(/MAD|DH|EUR|USD|€/gi, "")
      .replace(",", ".");
    const n = Number(cleaned);
    return isFinite(n) ? n : 0;
  }

  function normalizeCategory(raw) {
    const n = normalizeHeader(raw);
    if (n.includes("revenu") || n.includes("income") || n.includes("entree")) return "Revenus";
    if (n.includes("fixe") || n.includes("fixed")) return "Dépenses fixes";
    if (n.includes("variable")) return "Dépenses variables";
    return "Dépenses variables";
  }

  function normalizeStatus(raw) {
    const n = normalizeHeader(raw);
    if (n.includes("a payer") || n.includes("a_payer") || n.includes("attente") || n.includes("unpaid") || n.includes("pending")) {
      return "a_payer";
    }
    return "paye";
  }

  function cleanPosteName(raw) {
    const s = String(raw || "").trim();
    if (s === "Eaux &") return "Eau & Électricité";
    return s;
  }

  function sheetToMatrix(ws) {
    return global.XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
  }

  function parseBaseSheet(matrix) {
    // Trouve la ligne d'en-tête contenant Date + Montant (même si décalée en B2 comme dans finance.xlsx)
    let headerIdx = -1;
    let colMap = {};
    for (let r = 0; r < Math.min(matrix.length, 15); r++) {
      const row = matrix[r] || [];
      const norms = row.map(normalizeHeader);
      const dateCol = norms.findIndex((c) => c === "date");
      const amountCol = norms.findIndex((c) => c === "montant" || c === "amount");
      if (dateCol !== -1 && amountCol !== -1) {
        headerIdx = r;
        colMap = {
          date: dateCol,
          category: norms.findIndex((c) => c.startsWith("categor")),
          poste: norms.findIndex((c) => c === "poste" || c === "type" || c === "item"),
          label: norms.findIndex((c) => c.startsWith("libell") || c === "description" || c === "note"),
          amount: amountCol,
          status: norms.findIndex((c) => c.startsWith("statu"))
        };
        break;
      }
    }

    if (headerIdx === -1) return [];

    const rows = [];
    for (let r = headerIdx + 1; r < matrix.length; r++) {
      const row = matrix[r] || [];
      const dateIso = toIsoDate(row[colMap.date]);
      const amount = Math.abs(parseNumber(row[colMap.amount]));
      if (!dateIso || amount <= 0) continue;

      const cat = colMap.category !== -1 ? normalizeCategory(row[colMap.category]) : "Dépenses variables";
      const poste = colMap.poste !== -1 ? cleanPosteName(row[colMap.poste]) : "";
      const label = colMap.label !== -1 ? String(row[colMap.label] || "").trim() : "";
      const status = colMap.status !== -1 ? normalizeStatus(row[colMap.status]) : "paye";

      rows.push({ date: dateIso, category: cat, poste: poste || "Autre", label, amount, status });
    }
    return rows;
  }

  function parseCategoriesSheet(matrix) {
    let headerIdx = -1;
    let cols = { rev: -1, fix: -1, vari: -1 };

    for (let r = 0; r < Math.min(matrix.length, 10); r++) {
      const norms = (matrix[r] || []).map(normalizeHeader);
      const rev = norms.findIndex((c) => c === "revenus");
      const fix = norms.findIndex((c) => c.includes("depenses fixes") || c === "fixes");
      const vari = norms.findIndex((c) => c.includes("depenses variables") || c === "variables");
      if (rev !== -1 || fix !== -1 || vari !== -1) {
        headerIdx = r;
        cols = { rev, fix, vari };
        break;
      }
    }
    if (headerIdx === -1) return null;

    const result = {
      "Revenus": [],
      "Dépenses fixes": [],
      "Dépenses variables": []
    };

    const pushUnique = (cat, val) => {
      const clean = cleanPosteName(val);
      if (!clean) return;
      if (!result[cat].some((x) => x.toLowerCase() === clean.toLowerCase())) {
        result[cat].push(clean);
      }
    };

    for (let r = headerIdx + 1; r < matrix.length; r++) {
      const row = matrix[r] || [];
      if (cols.rev !== -1) pushUnique("Revenus", row[cols.rev]);
      if (cols.fix !== -1) pushUnique("Dépenses fixes", row[cols.fix]);
      if (cols.vari !== -1) pushUnique("Dépenses variables", row[cols.vari]);
    }
    return result;
  }

  function parseTargetsSheet(matrix) {
    let headerIdx = -1;
    let cols = { name: -1, target: -1, saved: -1 };

    for (let r = 0; r < Math.min(matrix.length, 10); r++) {
      const norms = (matrix[r] || []).map(normalizeHeader);
      const name = norms.findIndex((c) => c.includes("nom du projet") || c === "projet" || c === "objectif" || c === "target");
      const target = norms.findIndex((c) => c === "montant" || c.includes("cible") || c === "target amount");
      if (name !== -1 && target !== -1) {
        headerIdx = r;
        cols = {
          name,
          target,
          saved: norms.findIndex((c) => c.includes("epargne") && !c.includes("reste"))
        };
        break;
      }
    }
    if (headerIdx === -1) return [];

    const targets = [];
    for (let r = headerIdx + 1; r < matrix.length; r++) {
      const row = matrix[r] || [];
      const name = String(row[cols.name] || "").trim();
      if (!name || normalizeHeader(name) === "total") continue;
      const targetAmount = Math.abs(parseNumber(row[cols.target]));
      if (targetAmount <= 0) continue;
      const savedAmount = cols.saved !== -1 ? Math.max(0, parseNumber(row[cols.saved])) : 0;
      targets.push({ name, targetAmount, savedAmount });
    }
    return targets;
  }

  async function parseImportFile(file) {
    if (!global.XLSX) {
      throw new Error("Module Excel (SheetJS) non chargé.");
    }
    const ext = (file.name || "").toLowerCase();
    let wb;

    if (ext.endsWith(".csv")) {
      const text = await file.text();
      wb = global.XLSX.read(text, { type: "string", raw: false });
    } else {
      const buf = await file.arrayBuffer();
      wb = global.XLSX.read(buf, { type: "array", cellDates: true });
    }

    const sheetNames = wb.SheetNames || [];
    const findSheet = (predicates) => {
      for (const pred of predicates) {
        const found = sheetNames.find((n) => normalizeHeader(n).includes(pred));
        if (found) return wb.Sheets[found];
      }
      return null;
    };

    const baseWs = findSheet(["base", "releve", "historique", "operations"]) || wb.Sheets[sheetNames[0]];
    const catWs = findSheet(["categorie", "liste des cat"]);
    const targetWs = findSheet(["target", "objectif"]);

    const transactions = baseWs ? parseBaseSheet(sheetToMatrix(baseWs)) : [];
    const categories = catWs ? parseCategoriesSheet(sheetToMatrix(catWs)) : null;
    const targets = targetWs ? parseTargetsSheet(sheetToMatrix(targetWs)) : [];

    if (!transactions.length && !targets.length && !categories) {
      throw new Error("Aucune donnée reconnue. Vérifiez que le fichier contient des colonnes Date et Montant (format finance.xlsx ou CSV).");
    }

    return { transactions, categories, targets };
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 100);
  }

  function todayTag() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }

  function exportToExcel(transactions, categories, targets) {
    if (!global.XLSX) {
      throw new Error("Module Excel (SheetJS) non chargé.");
    }
    const XLSX = global.XLSX;
    const wb = XLSX.utils.book_new();

    // Feuille 1 : Base (exactement les colonnes de BaseRelevé + Statut)
    const baseAoA = [
      ["Date", "catégorie", "Poste", "Libellé", "Montant", "Solde", "Année", "Mois", "Mois lettre", "Statut"]
    ];
    const sortedTx = [...transactions].sort((a, b) => a.date.localeCompare(b.date));
    sortedTx.forEach((tx) => {
      baseAoA.push([
        tx.date,
        tx.category,
        tx.poste,
        tx.label || "",
        tx.amount,
        tx.category === "Revenus" ? tx.amount : -tx.amount,
        tx.year,
        tx.month,
        tx.monthLabel,
        tx.status === "a_payer" ? "À payer" : "Payé"
      ]);
    });
    const wsBase = XLSX.utils.aoa_to_sheet(baseAoA);
    wsBase["!cols"] = [
      { wch: 12 }, { wch: 18 }, { wch: 24 }, { wch: 26 }, { wch: 12 },
      { wch: 12 }, { wch: 8 }, { wch: 6 }, { wch: 11 }, { wch: 10 }
    ];
    XLSX.utils.book_append_sheet(wb, wsBase, "Base");

    // Feuille 2 : Targets
    const targetsAoA = [
      ["Nom du projet", "Montant", "Montant épargné", "Reste à épargner", "% restant"]
    ];
    let sumTarget = 0;
    let sumSaved = 0;
    (targets || []).forEach((tg) => {
      const rem = Math.max(0, tg.targetAmount - tg.savedAmount);
      const pct = tg.targetAmount > 0 ? Math.round((rem / tg.targetAmount) * 100) : 0;
      sumTarget += tg.targetAmount;
      sumSaved += tg.savedAmount;
      targetsAoA.push([tg.name, tg.targetAmount, tg.savedAmount, rem, `${pct}%`]);
    });
    const totalRem = Math.max(0, sumTarget - sumSaved);
    const totalPct = sumTarget > 0 ? Math.round((totalRem / sumTarget) * 100) : 0;
    targetsAoA.push(["Total", sumTarget, sumSaved, totalRem, `${totalPct}%`]);
    const wsTargets = XLSX.utils.aoa_to_sheet(targetsAoA);
    wsTargets["!cols"] = [{ wch: 22 }, { wch: 14 }, { wch: 16 }, { wch: 16 }, { wch: 12 }];
    XLSX.utils.book_append_sheet(wb, wsTargets, "Targets");

    // Feuille 3 : Liste des catégories
    const rev = (categories && categories["Revenus"]) || [];
    const fix = (categories && categories["Dépenses fixes"]) || [];
    const vari = (categories && categories["Dépenses variables"]) || [];
    const maxLen = Math.max(rev.length, fix.length, vari.length, 1);
    const catAoA = [["Revenus", "Dépenses fixes", "Dépenses variables"]];
    for (let i = 0; i < maxLen; i++) {
      catAoA.push([rev[i] || "", fix[i] || "", vari[i] || ""]);
    }
    const wsCat = XLSX.utils.aoa_to_sheet(catAoA);
    wsCat["!cols"] = [{ wch: 24 }, { wch: 28 }, { wch: 26 }];
    XLSX.utils.book_append_sheet(wb, wsCat, "Liste des catégories");

    const wbOut = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const blob = new Blob([wbOut], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    triggerDownload(blob, `Portefolio_${todayTag()}.xlsx`);
  }

  function exportToCsv(transactions) {
    const headers = ["Date", "Catégorie", "Poste", "Libellé", "Montant", "Solde", "Année", "Mois", "Mois lettre", "Statut"];
    const escapeCsv = (v) => {
      const s = String(v === undefined || v === null ? "" : v);
      if (s.includes(";") || s.includes('"') || s.includes("\n")) {
        return `"${s.replace(/"/g, '""')}"`;
      }
      return s;
    };

    const sortedTx = [...transactions].sort((a, b) => a.date.localeCompare(b.date));
    const lines = [headers.join(";")];
    sortedTx.forEach((tx) => {
      lines.push([
        tx.date,
        tx.category,
        tx.poste,
        tx.label || "",
        tx.amount,
        tx.category === "Revenus" ? tx.amount : -tx.amount,
        tx.year,
        tx.month,
        tx.monthLabel,
        tx.status === "a_payer" ? "À payer" : "Payé"
      ].map(escapeCsv).join(";"));
    });

    const blob = new Blob(["\uFEFF" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
    triggerDownload(blob, `Portefolio_${todayTag()}.csv`);
  }

  global.PortfolioExcelIO = {
    parseImportFile,
    exportToExcel,
    exportToCsv
  };
})(window);

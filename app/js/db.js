/* ============================================================
   Portfolio — Stockage Local Persistant (IndexedDB par utilisateur)
   - Base : PortfolioDB (v1)
   - Stores : categories, transactions, targets
   - Isolation stricte par userId (multi-utilisateurs)
   - Pré-remplissage fidèle au fichier finance.xlsx
   ============================================================ */

(function (global) {
  const DB_NAME = "PortfolioDB";
  const DB_VERSION = 1;

  const DEFAULT_CATEGORIES = {
    "Revenus": [
      "Honoraires",
      "Les créances",
      "Solde précedent"
    ],
    "Dépenses fixes": [
      "Loyer maison",
      "Assurance Maison",
      "Eau & Électricité",
      "Eaux & Électricité (Parents)",
      "Leasing Geely",
      "Carburant",
      "Wifi IAM",
      "Téléphone",
      "Besoins des parents",
      "Courses",
      "Électricité Geely"
    ],
    "Dépenses variables": [
      "Retrait Espèce",
      "Coiffeur",
      "Vacances",
      "Sorties",
      "Vêtements",
      "Activités",
      "Maison",
      "Soins & hygiène",
      "Cadeaux",
      "Restaurants",
      "Administration",
      "Petits trucs",
      "LCA",
      "Investissement",
      "Frais bancaire"
    ]
  };

  const DEFAULT_TARGETS = [
    { name: "Voiture", targetAmount: 60000, savedAmount: 0 },
    { name: "Formation", targetAmount: 50000, savedAmount: 0 },
    { name: "La bourse", targetAmount: 90000, savedAmount: 0 },
    { name: "Dar", targetAmount: 300000, savedAmount: 0 }
  ];

  let dbPromise = null;
  const seedPromises = new Map();

  function generateId(prefix) {
    if (global.crypto && crypto.randomUUID) return `${prefix}_${crypto.randomUUID()}`;
    return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
  }

  function openDB() {
    if (dbPromise) return dbPromise;
    dbPromise = new Promise((resolve, reject) => {
      if (!global.indexedDB) {
        reject(new Error("IndexedDB indisponible dans ce navigateur."));
        return;
      }
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = (e) => {
        const db = e.target.result;
        if (!db.objectStoreNames.contains("categories")) {
          db.createObjectStore("categories", { keyPath: "userId" });
        }
        if (!db.objectStoreNames.contains("transactions")) {
          const txStore = db.createObjectStore("transactions", { keyPath: "id" });
          txStore.createIndex("by_user", "userId", { unique: false });
          txStore.createIndex("by_user_date", ["userId", "date"], { unique: false });
        }
        if (!db.objectStoreNames.contains("targets")) {
          const tgStore = db.createObjectStore("targets", { keyPath: "id" });
          tgStore.createIndex("by_user", "userId", { unique: false });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error || new Error("Erreur ouverture IndexedDB."));
    });
    return dbPromise;
  }

  function runTx(storeName, mode, fn) {
    return openDB().then((db) => new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, mode);
      const store = tx.objectStore(storeName);
      let result;
      try {
        result = fn(store);
      } catch (err) {
        reject(err);
        return;
      }
      tx.oncomplete = () => resolve(result && "result" in result ? result.result : result);
      tx.onerror = () => reject(tx.error || new Error("Erreur transaction IndexedDB."));
    }));
  }

  function cloneDefaults() {
    return {
      "Revenus": [...DEFAULT_CATEGORIES["Revenus"]],
      "Dépenses fixes": [...DEFAULT_CATEGORIES["Dépenses fixes"]],
      "Dépenses variables": [...DEFAULT_CATEGORIES["Dépenses variables"]]
    };
  }

  async function ensureUserSeeded(userId) {
    if (seedPromises.has(userId)) {
      return seedPromises.get(userId);
    }
    const p = (async () => {
      const existingCats = await runTx("categories", "readonly", (s) => s.get(userId));
      if (!existingCats) {
        await runTx("categories", "readwrite", (s) => {
          s.put({ userId, items: cloneDefaults(), updatedAt: new Date().toISOString() });
        });

        // Écriture initiale de finance.xlsx (id déterministe = 100 % idempotent)
        const calc = global.PortfolioCalc;
        const seedRow = calc.buildTransaction({
          id: `seed_${userId}_init`,
          userId,
          date: "2025-01-31",
          category: "Revenus",
          poste: "Solde précedent",
          label: "Épargne existante",
          amount: 20000,
          status: "paye"
        });
        await runTx("transactions", "readwrite", (s) => { s.put(seedRow); });

        // Objectifs initiaux de finance.xlsx (Targets)
        await runTx("targets", "readwrite", (s) => {
          DEFAULT_TARGETS.forEach((t, idx) => {
            s.put({
              id: `seed_${userId}_tg_${idx}`,
              userId,
              name: t.name,
              targetAmount: t.targetAmount,
              savedAmount: t.savedAmount,
              order: idx
            });
          });
        });
      }
    })().finally(() => {
      seedPromises.delete(userId);
    });

    seedPromises.set(userId, p);
    return p;
  }

  /* ==================== CATEGORIES / POSTES ==================== */
  async function getCategories(userId) {
    await ensureUserSeeded(userId);
    const rec = await runTx("categories", "readonly", (s) => s.get(userId));
    return rec && rec.items ? rec.items : cloneDefaults();
  }

  async function saveCategories(userId, items) {
    await runTx("categories", "readwrite", (s) => {
      s.put({ userId, items, updatedAt: new Date().toISOString() });
    });
    return items;
  }

  async function addPoste(userId, category, posteName) {
    const clean = (posteName || "").trim();
    if (!clean) throw new Error("Veuillez saisir un nom de poste.");
    const items = await getCategories(userId);
    if (!items[category]) items[category] = [];
    const exists = items[category].some((p) => p.toLowerCase() === clean.toLowerCase());
    if (exists) throw new Error(`Le poste « ${clean} » existe déjà dans ${category}.`);
    items[category].push(clean);
    await saveCategories(userId, items);
    return items;
  }

  async function renamePoste(userId, category, oldName, newName) {
    const clean = (newName || "").trim();
    if (!clean) throw new Error("Le nom du poste ne peut pas être vide.");
    const items = await getCategories(userId);
    const list = items[category] || [];
    const idx = list.indexOf(oldName);
    if (idx === -1) throw new Error("Poste introuvable.");
    const duplicate = list.some((p, i) => i !== idx && p.toLowerCase() === clean.toLowerCase());
    if (duplicate) throw new Error(`Le poste « ${clean} » existe déjà.`);
    list[idx] = clean;
    await saveCategories(userId, items);

    // Met aussi à jour les transactions de cet utilisateur ayant l'ancien nom dans cette catégorie
    const txs = await getTransactions(userId);
    const toUpdate = txs.filter((t) => t.category === category && t.poste === oldName);
    if (toUpdate.length > 0) {
      await runTx("transactions", "readwrite", (s) => {
        toUpdate.forEach((t) => {
          t.poste = clean;
          s.put(t);
        });
      });
    }
    return items;
  }

  async function deletePoste(userId, category, posteName) {
    const items = await getCategories(userId);
    if (!items[category]) return items;
    items[category] = items[category].filter((p) => p !== posteName);
    await saveCategories(userId, items);
    return items;
  }

  async function resetCategories(userId) {
    const fresh = cloneDefaults();
    await saveCategories(userId, fresh);
    return fresh;
  }

  /* ==================== TRANSACTIONS ==================== */
  async function getTransactions(userId) {
    await ensureUserSeeded(userId);
    return openDB().then((db) => new Promise((resolve, reject) => {
      const tx = db.transaction("transactions", "readonly");
      const idx = tx.objectStore("transactions").index("by_user");
      const req = idx.getAll(userId);
      req.onsuccess = () => {
        const list = (req.result || []).sort((a, b) => {
          if (a.date !== b.date) return b.date.localeCompare(a.date);
          return (b.createdAt || "").localeCompare(a.createdAt || "");
        });
        resolve(list);
      };
      req.onerror = () => reject(req.error);
    }));
  }

  async function saveTransaction(userId, rawData) {
    const calc = global.PortfolioCalc;
    const txObj = calc.buildTransaction({
      ...rawData,
      id: rawData.id || generateId("tx"),
      userId
    });
    await runTx("transactions", "readwrite", (s) => { s.put(txObj); });
    return txObj;
  }

  async function deleteTransaction(id) {
    await runTx("transactions", "readwrite", (s) => { s.delete(id); });
  }

  /* ==================== TARGETS (OBJECTIFS D'ÉPARGNE) ==================== */
  async function getTargets(userId) {
    await ensureUserSeeded(userId);
    return openDB().then((db) => new Promise((resolve, reject) => {
      const tx = db.transaction("targets", "readonly");
      const idx = tx.objectStore("targets").index("by_user");
      const req = idx.getAll(userId);
      req.onsuccess = () => {
        const list = (req.result || []).sort((a, b) => (a.order ?? 999) - (b.order ?? 999));
        resolve(list);
      };
      req.onerror = () => reject(req.error);
    }));
  }

  async function saveTarget(userId, raw) {
    const cleanName = (raw.name || "").trim();
    if (!cleanName) throw new Error("Veuillez saisir le nom du projet.");
    const targetAmount = Math.abs(Number(raw.targetAmount) || 0);
    if (targetAmount <= 0) throw new Error("Le montant objectif doit être supérieur à 0.");
    const savedAmount = Math.max(0, Number(raw.savedAmount) || 0);

    const existing = await getTargets(userId);
    const obj = {
      id: raw.id || generateId("tg"),
      userId,
      name: cleanName,
      targetAmount,
      savedAmount,
      order: typeof raw.order === "number" ? raw.order : existing.length
    };
    await runTx("targets", "readwrite", (s) => { s.put(obj); });
    return obj;
  }

  async function deleteTarget(id) {
    await runTx("targets", "readwrite", (s) => { s.delete(id); });
  }

  /* ==================== IMPORT EXCEL / CSV ==================== */
  async function importUserData(userId, payload, mode) {
    await ensureUserSeeded(userId);
    const isReplace = mode === "replace";
    const calc = global.PortfolioCalc;

    // 1. Catégories / Postes
    const currentCats = await getCategories(userId);
    const mergedCats = {
      "Revenus": [...(currentCats["Revenus"] || [])],
      "Dépenses fixes": [...(currentCats["Dépenses fixes"] || [])],
      "Dépenses variables": [...(currentCats["Dépenses variables"] || [])]
    };
    const ensurePoste = (cat, poste) => {
      const p = (poste || "").trim();
      if (!p || !mergedCats[cat]) return;
      if (!mergedCats[cat].some((x) => x.toLowerCase() === p.toLowerCase())) {
        mergedCats[cat].push(p);
      }
    };

    if (payload.categories) {
      ["Revenus", "Dépenses fixes", "Dépenses variables"].forEach((cat) => {
        if (isReplace && payload.categories[cat] && payload.categories[cat].length) {
          mergedCats[cat] = [];
        }
        (payload.categories[cat] || []).forEach((p) => ensurePoste(cat, p));
      });
    }
    (payload.transactions || []).forEach((tx) => ensurePoste(tx.category, tx.poste));
    await saveCategories(userId, mergedCats);

    // 2. Transactions
    const existingTxs = await getTransactions(userId);
    if (isReplace && (payload.transactions || []).length > 0) {
      await runTx("transactions", "readwrite", (s) => {
        existingTxs.forEach((t) => s.delete(t.id));
      });
    }

    const normKey = (s) => String(s || "").trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
    const txSig = (t) => `${t.date}|${normKey(t.category)}|${normKey(t.poste)}|${t.amount}`;

    const existingSigs = new Set((isReplace ? [] : existingTxs).map(txSig));

    let importedTxCount = 0;
    const toInsert = [];
    for (const rawTx of (payload.transactions || [])) {
      const sig = txSig(rawTx);
      if (existingSigs.has(sig)) continue;
      existingSigs.add(sig);
      toInsert.push(calc.buildTransaction({
        ...rawTx,
        id: generateId("tx"),
        userId
      }));
      importedTxCount++;
    }
    if (toInsert.length) {
      await runTx("transactions", "readwrite", (s) => {
        toInsert.forEach((t) => s.put(t));
      });
    }

    // 3. Targets
    let importedTargetsCount = 0;
    if ((payload.targets || []).length > 0) {
      const existingTargets = await getTargets(userId);
      if (isReplace) {
        await runTx("targets", "readwrite", (s) => {
          existingTargets.forEach((t) => s.delete(t.id));
        });
      }
      const existingNames = new Set((isReplace ? [] : existingTargets).map((t) => t.name.toLowerCase()));
      let order = isReplace ? 0 : existingTargets.length;
      const newTargets = [];
      for (const tg of payload.targets) {
        if (existingNames.has(tg.name.toLowerCase())) continue;
        existingNames.add(tg.name.toLowerCase());
        newTargets.push({
          id: generateId("tg"),
          userId,
          name: tg.name,
          targetAmount: tg.targetAmount,
          savedAmount: tg.savedAmount || 0,
          order: order++
        });
        importedTargetsCount++;
      }
      if (newTargets.length) {
        await runTx("targets", "readwrite", (s) => {
          newTargets.forEach((t) => s.put(t));
        });
      }
    }

    return { importedTxCount, importedTargetsCount };
  }

  async function deleteAllUserData(userId) {
    const txs = await openDB().then((db) => new Promise((resolve) => {
      const tx = db.transaction("transactions", "readonly");
      const req = tx.objectStore("transactions").index("by_user").getAllKeys(userId);
      req.onsuccess = () => resolve(req.result || []);
      req.onerror = () => resolve([]);
    }));
    const tgs = await openDB().then((db) => new Promise((resolve) => {
      const tx = db.transaction("targets", "readonly");
      const req = tx.objectStore("targets").index("by_user").getAllKeys(userId);
      req.onsuccess = () => resolve(req.result || []);
      req.onerror = () => resolve([]);
    }));

    await runTx("categories", "readwrite", (s) => { s.delete(userId); });
    if (txs.length) {
      await runTx("transactions", "readwrite", (s) => { txs.forEach((k) => s.delete(k)); });
    }
    if (tgs.length) {
      await runTx("targets", "readwrite", (s) => { tgs.forEach((k) => s.delete(k)); });
    }
  }

  global.PortfolioDB = {
    DEFAULT_CATEGORIES,
    ensureUserSeeded,
    getCategories,
    saveCategories,
    addPoste,
    renamePoste,
    deletePoste,
    resetCategories,
    getTransactions,
    saveTransaction,
    deleteTransaction,
    getTargets,
    saveTarget,
    deleteTarget,
    importUserData,
    deleteAllUserData
  };
})(window);

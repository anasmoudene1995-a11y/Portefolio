/* ============================================================
   Portfolio — Authentification Multi-Utilisateurs Locale
   - Comptes locaux multiples (chaque utilisateur aura ses propres données)
   - Hash mot de passe : Web Crypto PBKDF2 (SHA-256, 100k itér.)
   - Empreinte digitale : WebAuthn Platform Authenticator (Android / Windows Hello)
   - Verrouillage automatique après inactivité
   - 100 % hors ligne
   ============================================================ */

(function (global) {
  const USERS_KEY = "portfolio_users_v2";
  const LAST_USER_KEY = "portfolio_last_user_v2";
  const SESSION_USER_KEY = "portfolio_session_user_v2";

  function bufToBase64(buffer) {
    const bytes = new Uint8Array(buffer);
    let binary = "";
    for (let i = 0; i < bytes.byteLength; i++) {
      binary += String.fromCharCode(bytes[i]);
    }
    return btoa(binary);
  }

  function base64ToBuf(base64) {
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return bytes.buffer;
  }

  function randomBytes(length) {
    const arr = new Uint8Array(length);
    crypto.getRandomValues(arr);
    return arr;
  }

  function generateId() {
    if (global.crypto && crypto.randomUUID) return crypto.randomUUID();
    return "u_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 8);
  }

  async function hashPassword(password, saltB64) {
    const enc = new TextEncoder();
    const salt = saltB64 ? new Uint8Array(base64ToBuf(saltB64)) : randomBytes(16);

    if (global.crypto && global.crypto.subtle) {
      const keyMaterial = await crypto.subtle.importKey(
        "raw",
        enc.encode(password),
        { name: "PBKDF2" },
        false,
        ["deriveBits"]
      );
      const bits = await crypto.subtle.deriveBits(
        { name: "PBKDF2", salt, iterations: 100000, hash: "SHA-256" },
        keyMaterial,
        256
      );
      return {
        hash: bufToBase64(bits),
        salt: bufToBase64(salt.buffer),
        algo: "PBKDF2-SHA256"
      };
    }

    let acc = 2166136261;
    const combined = `${bufToBase64(salt.buffer)}:${password}`;
    for (let i = 0; i < combined.length; i++) {
      acc ^= combined.charCodeAt(i);
      acc = Math.imul(acc, 16777619);
    }
    return {
      hash: (acc >>> 0).toString(16),
      salt: bufToBase64(salt.buffer),
      algo: "FALLBACK"
    };
  }

  function loadUsers() {
    try {
      const raw = localStorage.getItem(USERS_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed)) return parsed;
      }
    } catch {}
    return [];
  }

  function saveUsers(users) {
    localStorage.setItem(USERS_KEY, JSON.stringify(users));
  }

  function findUserByUsername(username) {
    const needle = (username || "").trim().toLowerCase();
    if (!needle) return null;
    return loadUsers().find((u) => u.username.toLowerCase() === needle) || null;
  }

  function findUserById(id) {
    if (!id) return null;
    return loadUsers().find((u) => u.id === id) || null;
  }

  function updateUserRecord(updatedUser) {
    const users = loadUsers();
    const idx = users.findIndex((u) => u.id === updatedUser.id);
    if (idx !== -1) {
      users[idx] = updatedUser;
      saveUsers(users);
    }
  }

  function getLastUsername() {
    return localStorage.getItem(LAST_USER_KEY) || "";
  }

  function setLastUsername(username) {
    if (username) localStorage.setItem(LAST_USER_KEY, username);
    else localStorage.removeItem(LAST_USER_KEY);
  }

  function getCurrentUser() {
    const id = sessionStorage.getItem(SESSION_USER_KEY);
    return findUserById(id);
  }

  function isUnlocked() {
    return Boolean(getCurrentUser());
  }

  function setSessionUser(user) {
    if (user) {
      sessionStorage.setItem(SESSION_USER_KEY, user.id);
      setLastUsername(user.username);
    } else {
      sessionStorage.removeItem(SESSION_USER_KEY);
    }
  }

  async function isBiometricSupported() {
    if (!global.isSecureContext) return false;
    if (!global.PublicKeyCredential || !navigator.credentials) return false;
    try {
      return await PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable();
    } catch {
      return false;
    }
  }

  async function registerBiometric(userId) {
    const user = userId ? findUserById(userId) : getCurrentUser();
    if (!user) throw new Error("Utilisateur introuvable.");
    const supported = await isBiometricSupported();
    if (!supported) {
      throw new Error("Capteur d'empreinte non disponible sur cet appareil ou hors HTTPS.");
    }

    const challenge = randomBytes(32);
    const enc = new TextEncoder();
    const rpId = location.hostname || "localhost";

    const credential = await navigator.credentials.create({
      publicKey: {
        challenge,
        rp: { name: "Portefolio", id: rpId },
        user: {
          id: enc.encode(user.id),
          name: user.username,
          displayName: user.username
        },
        pubKeyCredParams: [
          { type: "public-key", alg: -7 },
          { type: "public-key", alg: -257 }
        ],
        authenticatorSelection: {
          authenticatorAttachment: "platform",
          userVerification: "required",
          residentKey: "preferred"
        },
        timeout: 60000,
        attestation: "none"
      }
    });

    if (!credential || !credential.rawId) {
      throw new Error("Enregistrement de l'empreinte annulé.");
    }

    user.biometric = {
      enabled: true,
      credentialId: bufToBase64(credential.rawId),
      createdAt: new Date().toISOString()
    };
    updateUserRecord(user);
    return true;
  }

  async function verifyBiometric(preferredUsername) {
    const users = loadUsers();
    let target = preferredUsername ? findUserByUsername(preferredUsername) : null;
    if (!target || !target.biometric || !target.biometric.enabled) {
      target = users.find((u) => u.biometric && u.biometric.enabled && u.biometric.credentialId) || null;
    }
    if (!target) {
      throw new Error("Aucune empreinte digitale n'est encore activée. Connectez-vous d'abord par mot de passe.");
    }

    const supported = await isBiometricSupported();
    if (!supported) {
      throw new Error("Capteur d'empreinte indisponible sur cet appareil.");
    }

    const challenge = randomBytes(32);
    const rpId = location.hostname || "localhost";

    const assertion = await navigator.credentials.get({
      publicKey: {
        challenge,
        rpId,
        allowCredentials: [
          {
            type: "public-key",
            id: base64ToBuf(target.biometric.credentialId),
            transports: ["internal"]
          }
        ],
        userVerification: "required",
        timeout: 60000
      }
    });

    if (!assertion) {
      throw new Error("Vérification biométrique annulée.");
    }

    setSessionUser(target);
    return target;
  }

  function disableBiometric() {
    const user = getCurrentUser();
    if (!user) return;
    user.biometric = { enabled: false, credentialId: null };
    updateUserRecord(user);
  }

  const REPORT_INTERVAL_DAYS = {
    weekly: 7,
    monthly: 30,
    quarterly: 90
  };

  function isValidEmail(email) {
    return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test((email || "").trim());
  }

  async function createAccount(username, password, options) {
    const opts = options || {};
    const cleanUser = (username || "").trim();
    const cleanFullName = (opts.fullName || "").trim() || cleanUser;
    const cleanCurrency = (opts.currency || "MAD").trim().toUpperCase();
    const cleanEmail = (opts.email || "").trim();
    const frequency = ["weekly", "monthly", "quarterly", "none"].includes(opts.reportFrequency)
      ? opts.reportFrequency
      : "monthly";

    if (cleanUser.length < 3) {
      throw new Error("L'identifiant doit contenir au moins 3 caractères.");
    }
    if (!isValidEmail(cleanEmail)) {
      throw new Error("Veuillez saisir une adresse e-mail valide.");
    }
    if (password.length < 4) {
      throw new Error("Le mot de passe doit contenir au moins 4 caractères.");
    }
    if (findUserByUsername(cleanUser)) {
      throw new Error("Cet identifiant existe déjà. Choisissez-en un autre ou connectez-vous.");
    }

    const hashed = await hashPassword(password);
    const user = {
      id: generateId(),
      username: cleanUser,
      fullName: cleanFullName,
      currency: cleanCurrency,
      email: cleanEmail,
      reportFrequency: frequency,
      lastReportSentAt: null,
      passwordHash: hashed.hash,
      salt: hashed.salt,
      algo: hashed.algo,
      biometric: { enabled: false, credentialId: null },
      autoLockMinutes: 2,
      createdAt: new Date().toISOString()
    };

    const users = loadUsers();
    users.push(user);
    saveUsers(users);
    setSessionUser(user);
    return user;
  }

  async function loginWithPassword(username, password) {
    const cleanUser = (username || "").trim();
    if (!cleanUser || !password) {
      throw new Error("Veuillez saisir votre identifiant et votre mot de passe.");
    }
    const user = findUserByUsername(cleanUser);
    if (!user) {
      throw new Error("Identifiant ou mot de passe incorrect.");
    }
    const hashed = await hashPassword(password, user.salt);
    if (hashed.hash !== user.passwordHash) {
      throw new Error("Identifiant ou mot de passe incorrect.");
    }
    setSessionUser(user);
    return user;
  }

  async function updatePassword(currentPassword, newPassword) {
    const user = getCurrentUser();
    if (!user) throw new Error("Aucun utilisateur connecté.");
    const check = await hashPassword(currentPassword, user.salt);
    if (check.hash !== user.passwordHash) {
      throw new Error("Le mot de passe actuel est incorrect.");
    }
    if (newPassword.length < 4) {
      throw new Error("Le nouveau mot de passe doit contenir au moins 4 caractères.");
    }
    const hashed = await hashPassword(newPassword);
    user.passwordHash = hashed.hash;
    user.salt = hashed.salt;
    user.algo = hashed.algo;
    updateUserRecord(user);
    return true;
  }

  function getAutoLockMinutes() {
    const user = getCurrentUser();
    if (!user || typeof user.autoLockMinutes !== "number") return 2;
    return user.autoLockMinutes;
  }

  function setAutoLockMinutes(minutes) {
    const user = getCurrentUser();
    if (!user) return;
    user.autoLockMinutes = Number(minutes) || 0;
    updateUserRecord(user);
  }

  function hasAnyBiometricUser(preferredUsername) {
    const target = preferredUsername ? findUserByUsername(preferredUsername) : null;
    if (target && target.biometric && target.biometric.enabled) return target;
    return loadUsers().find((u) => u.biometric && u.biometric.enabled) || null;
  }

  function updateProfile(fullName, currency) {
    const user = getCurrentUser();
    if (!user) throw new Error("Aucun utilisateur connecté.");
    const cleanName = (fullName || "").trim();
    if (cleanName.length < 2) throw new Error("Veuillez saisir votre nom et prénom.");
    user.fullName = cleanName;
    if (currency) user.currency = String(currency).trim().toUpperCase();
    updateUserRecord(user);
    return user;
  }

  function updateReportSettings(email, reportFrequency) {
    const user = getCurrentUser();
    if (!user) throw new Error("Aucun utilisateur connecté.");
    const cleanEmail = (email || "").trim();
    if (!isValidEmail(cleanEmail)) {
      throw new Error("Veuillez saisir une adresse e-mail valide.");
    }
    const freq = ["weekly", "monthly", "quarterly", "none"].includes(reportFrequency)
      ? reportFrequency
      : "monthly";
    user.email = cleanEmail;
    user.reportFrequency = freq;
    updateUserRecord(user);
    return user;
  }

  function markReportSent() {
    const user = getCurrentUser();
    if (!user) return;
    user.lastReportSentAt = new Date().toISOString();
    updateUserRecord(user);
  }

  function isReportDue() {
    const user = getCurrentUser();
    if (!user || !user.email || !user.reportFrequency || user.reportFrequency === "none") {
      return false;
    }
    const days = REPORT_INTERVAL_DAYS[user.reportFrequency];
    if (!days) return false;
    const refDate = user.lastReportSentAt || user.createdAt;
    if (!refDate) return true;
    const elapsedDays = (Date.now() - new Date(refDate).getTime()) / (1000 * 60 * 60 * 24);
    return elapsedDays >= days;
  }

  function lock() {
    setSessionUser(null);
  }

  function deleteCurrentAccount() {
    const current = getCurrentUser();
    if (!current) return;
    const remaining = loadUsers().filter((u) => u.id !== current.id);
    saveUsers(remaining);
    setSessionUser(null);
    setLastUsername(remaining[0] ? remaining[0].username : "");
  }

  global.PortfolioAuth = {
    loadUsers,
    getCurrentUser,
    getLastUsername,
    isUnlocked,
    isBiometricSupported,
    hasAnyBiometricUser,
    createAccount,
    loginWithPassword,
    registerBiometric,
    verifyBiometric,
    disableBiometric,
    updatePassword,
    updateProfile,
    updateReportSettings,
    markReportSent,
    isReportDue,
    getAutoLockMinutes,
    setAutoLockMinutes,
    lock,
    deleteCurrentAccount
  };
})(window);

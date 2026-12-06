# Portefolio — Suivi Financier Mobile (PWA Hors Ligne)

Application Web Progressive (PWA) mobile-first optimisée pour smartphone Android, utilisable **100 % hors ligne**, inspirée du classeur `finance.xlsx`.

## Fonctionnalités
- **Accès sécurisé multi-utilisateurs (hors ligne)** : identifiant + mot de passe haché localement (`PBKDF2 SHA-256`), déverrouillage par **empreinte digitale** (`WebAuthn`), verrouillage automatique après inactivité.
- **Tableau de bord en temps réel** : solde réel & prévisionnel, jauge *Revenus consommés*, 4 KPIs (Charges, Reste à payer, Revenus, Taux d'endettement), graphique Donut interactif (*Catégories* / *Top 5 Postes*), courbe *Soldes fin de mois*, validation rapide `✓ Payer`.
- **Historique & Filtres** : recherche instantanée, filtres combinables (période / tout l'historique, catégorie, poste, statut), bascule rapide `Payé ↔ À payer`, modification et suppression.
- **Postes 100 % personnalisables** : chaque utilisateur ajoute, renomme ou supprime librement ses types de charges fixes, variables et revenus.
- **Objectifs (`Targets`) & Dettes / Créances** : suivi des projets d'épargne avec calcul automatique de l'épargne non affectée et des postes Crédit / Leasing / Créance.
- **Import / Export Excel (`.xlsx`) & CSV 100 % hors ligne** via SheetJS local, directement compatible avec `finance.xlsx`.
- **Rapports financiers brefs** (hebdomadaire / mensuel / trimestriel) prêts à envoyer par e-mail ou à partager.
- **Thème Clair / Sombre** + **6 langues intégrées** (FR, EN, AR RTL, RU, ZH, JA) + **packs téléchargeables hors ligne** (ES, DE, PT, TR + import `.json`).

## Lancer en local (Windows)
Double-cliquez sur `lancer-app.bat` puis ouvrez `http://localhost:8080/`.

## Déployer gratuitement sur Cloudflare Pages
1. Dans [Cloudflare Dashboard](https://dash.cloudflare.com) → **Workers & Pages** → **Créer** → **Pages** → **Connect to Git**.
2. Sélectionnez ce dépôt `Portefolio`.
3. Laissez **Build command** vide et mettez **Build output directory** : `app`.
4. Déployez → ouvrez l'URL HTTPS dans **Chrome sur Android** → **Installer l'application**.

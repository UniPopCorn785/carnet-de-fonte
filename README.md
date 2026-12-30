# Carnet de fonte (PWA)

Application mobile-first de suivi de musculation avec :
- **Coaching auto par profil d'exercice** (polyarticulaires, isolations petits muscles, machines à paliers, garde-fou tendinite)
- **Repères de charges (benchmarks)** calibrés selon le poids de corps
- **Bibliothèque de 61 exercices** avec remplacement en 1 clic (`⇄`) selon le matériel disponible
- **Synchronisation Google Sheets** via Google Apps Script (aucune donnée personnelle stockée dans ce dépôt)

## Connexion à Google Sheets
1. Ouvrir le Google Sheet `Carnet de fonte` → **Extensions → Apps Script**.
2. Coller le contenu de `google-apps-script.gs` et enregistrer.
3. Cliquer **Déployer → Nouveau déploiement → Application Web** (*Exécuter en tant que : Moi*, *Qui a accès : Tout le monde*).
4. Dans l'app (**Programme → Synchronisation Google Sheets**), coller l'URL du déploiement et le jeton `api_token` présent dans l'onglet `Reglages` du Google Sheet.

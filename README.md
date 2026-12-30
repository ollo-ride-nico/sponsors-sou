# Sponsors – Sou des écoles

Petite application pour se répartir les demandes de dons aux sponsors, sans que deux bénévoles aillent voir le même.

- Serveur Node.js 22 sans dépendance, base SQLite intégrée (volume `/data`).
- **Bénévoles** : un lien avec une clé secrète (`/?cle=…`), sans compte. La clé est vérifiée à chaque lecture et écriture.
- **Bureau** (`/bureau`) : comptes avec mot de passe. Correction, suppression, historique, export et import Excel, changement de clé, nouvelle campagne, sauvegardes.
- Aucune donnée dans ce dépôt : les sponsors se chargent depuis la page bureau.

## Mise en ligne avec Coolify

1. Projet « Sou des écoles » → **New → Public Repository** → adresse de ce dépôt.
2. **Build Pack : Docker Compose**.
3. Service `sponsors`, champ **Domains** : `https://sponsors.sou.dirollo-apps.fr:3000`.
4. **Deploy**, puis ouvrir aussitôt `/bureau` pour créer le premier accès.

Les données sont dans le volume `sponsors-data` et survivent aux mises à jour. Une copie est faite chaque jour dans `/data/sauvegardes` (40 gardées).

## Lancer en local

```
DATA_DIR=./data node server.js     # Node 22.13 ou plus, puis http://localhost:3000/bureau
```

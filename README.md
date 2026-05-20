# routines-v2 — Email Priority Analyzer

Analyse automatique des e-mails chaque matin à 8h. Génère un briefing exécutif classé par priorité avec actions, deadlines et brouillons de réponses.

---

## Fonctionnement

Chaque matin à 8h (UTC+2 en été → cron `0 6 * * *`), le pipeline :

1. Se connecte à Gmail et récupère tous les e-mails des 24 dernières heures
2. Envoie le tout à Claude Opus pour analyse intelligente
3. Génère un rapport structuré au format Markdown
4. Crée un brouillon Gmail avec le briefing (optionnel)
5. Sauvegarde le rapport comme artefact GitHub Actions (30 jours)

---

## Format du rapport généré

```
# BRIEFING MATINAL — DD/MM/YYYY

## RÉSUMÉ EXÉCUTIF
🔴 Urgent: N  |  🟠 Important: N  |  🟡 À traiter: N  |  🔵 Info: N

### 3 SUJETS CRITIQUES DU JOUR
### RISQUES / BLOCAGES
### RECOMMANDATIONS

## TABLEAU DES E-MAILS PRIORITAIRES
  [URGENT] Objet — Résumé, Actions, Deadline, Brouillon de réponse

## TO-DO LIST PRIORISÉE
## POINTS EN ATTENTE
```

---

## Installation

### 1. Créer un projet Google Cloud

1. Aller sur [console.cloud.google.com](https://console.cloud.google.com)
2. Créer un projet → activer l'**API Gmail**
3. Credentials → **OAuth 2.0 Client ID** (type: Desktop app)
4. Télécharger `client_secret.json`

### 2. Générer le token Gmail (une seule fois, en local)

```bash
pip install -r requirements.txt
python src/setup_gmail_token.py --credentials /path/to/client_secret.json
```

Copier le JSON affiché — c'est votre `GMAIL_TOKEN_JSON`.

### 3. Configurer les secrets GitHub

Dans **Settings → Secrets and variables → Actions** :

| Secret | Description |
|--------|-------------|
| `ANTHROPIC_API_KEY` | Clé API Anthropic (claude.ai/settings) |
| `GMAIL_TOKEN_JSON` | JSON généré à l'étape 2 |
| `SUMMARY_RECIPIENT_EMAIL` | (optionnel) Email destinataire du brouillon |

### 4. Ajuster le fuseau horaire

Dans `.github/workflows/daily_email_briefing.yml`, modifier le cron :
- `0 6 * * *` = 08h00 Paris (été, UTC+2)
- `0 7 * * *` = 08h00 Paris (hiver, UTC+1)

---

## Test manuel

```bash
cp .env.example .env
# Remplir .env avec vos vraies valeurs
pip install -r requirements.txt
python src/email_analyzer.py
```

---

## Catégories de priorité

| Niveau | Critère |
|--------|---------|
| URGENT | Action requise aujourd'hui |
| IMPORTANT | A traiter dans la journée |
| A TRAITER | Peut attendre 2-3 jours |
| INFO | FYI, aucune action |
| SPAM | A ignorer |

Détection automatique : contrats, factures, RH, clients, projets, conflits, sensibilité juridique.

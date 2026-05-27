# DSCP O'Rizon — Outil de pilotage mensuel

> Bâtiment tertiaire ~50 M€ · Site Orano Tricastin · PMO MOA

---

## Démarrage rapide

```bash
pip install openpyxl pandas

# Recalcul complet (génère DSCP_ORIZON_updated.xlsx)
python dscp_update.py DSCP_ORIZON.xlsx

# + Snapshot mensuel (ligne dans l'onglet Historique)
python dscp_update.py DSCP_ORIZON.xlsx --snapshot

# Étalement en courbe en S au lieu de linéaire
python dscp_update.py DSCP_ORIZON.xlsx --etalement S

# Diagnostic seul (lecture seule, aucune écriture)
python dscp_update.py DSCP_ORIZON.xlsx --check
```

Le fichier de sortie est toujours `DSCP_ORIZON_updated.xlsx` (le fichier source n'est jamais modifié).

---

## Saisir de nouvelles lignes

Dans l'onglet **C. Achats** :

| Colonne | Ce qu'il faut renseigner |
|---------|--------------------------|
| **A** (Projet) | `ORIZON` |
| **B** (Phase) | `FAISA`, `APD`, `EXE` ou `REAL` |
| **C** (Lot) | `MOA`, `AMOA`, `M&T`, `MEE`, `RI`, `RNI` ou `MR` |
| **D** (EOTP) | Ex. `15E.TI34891.20.02` |
| **E** (Description) | Libellé du livrable |
| **F** (Société) | Titulaire du marché |
| **H** (BV) | Budget en vigueur (€) |
| **I** (Engagé) | Montant engagé cumulé (€) — déclenchera l'étalement auto |
| **M** (RàF Total) | RàF Total (calculé = K+L, ou saisi) |
| **N** (CPT) | Coût à terminaison |
| **X** (début) | Date début de la prestation `jj/mm/aaaa` |
| **Y** (fin) | Date fin de la prestation `jj/mm/aaaa` |

**Important** : renseignez X et Y pour activer l'étalement automatique de la chronique.

---

## Ajuster la date de coupure

### Via la ligne de commande
```bash
python dscp_update.py DSCP_ORIZON.xlsx --coupure 2026-06-30
```

### Via le Tableau de Bord Excel
Après ouverture du fichier `*_updated.xlsx`, modifiez la cellule **T4** de l'onglet *Tableau de Bord* (fond jaune = cellule de saisie). Tous les KPI et graphiques recalculent automatiquement.

---

## Ajouter un EOTP

1. Dans **C. Achats**, insérez une nouvelle ligne avec le format EOTP : `15E.TI34891.XX.YY`
2. Dans **DSCP**, ajoutez la ligne correspondante avec Phase et Lot
3. Relancez `python dscp_update.py DSCP_ORIZON.xlsx` — les formules SUMIFS sont régénérées

Les phases reconnues et leur EOTP racine :

| Phase | EOTP racine |
|-------|-------------|
| FAISA | `15E.TA34891.10` |
| APD | `15E.TI34891.10` |
| EXE | `15E.TI34891.20` |
| REAL | `15E.TI34891.30` |

---

## Exporter en PDF

### Depuis Excel
Fichier → Exporter → Créer un document PDF/XPS  
Zone d'impression configurée : **A1:T48**, paysage A3, mise à l'échelle automatique.

### Depuis LibreOffice (en ligne de commande)
```bash
libreoffice --headless --convert-to pdf DSCP_ORIZON_updated.xlsx
```

---

## Lancer les tests

```bash
pip install pytest
pytest tests/test_dscp.py -v
```

---

## Architecture des onglets

```
DSCP_ORIZON_updated.xlsx
├── Tableau de Bord   ← position 1, dashboard A3 paysage
├── DSCP              ← agrégations Phase × Lot (formules SUMIFS)
├── C. Achats         ← lignes + chroniques AA:DQ + diagnostics DR
└── Historique        ← snapshots mensuels (--snapshot)
```

## Paramètres CLI

| Option | Défaut | Description |
|--------|--------|-------------|
| `--coupure YYYY-MM-DD` | Aujourd'hui | Date d'arrêté |
| `--debut YYYY-MM-DD` | `2025-01-01` | Date début projet |
| `--fin YYYY-MM-DD` | `2029-12-31` | Date fin projet |
| `--tolerance-bv N` | `5` | Bande ±N% sur la courbe BV |
| `--etalement linear\|S` | `linear` | Mode étalement chroniques |
| `--alea-mode uniform\|end` | `uniform` | Provisions aléas |
| `--snapshot` | — | Ajoute une ligne dans Historique |
| `--check` | — | Diagnostic seul, aucune écriture |

## Codes diagnostics (colonne DR de C. Achats)

| Code | Signification |
|------|--------------|
| `OK` | Étalement cohérent |
| `OK (aléa)` | Ligne aléas traitée sans dates |
| `OK (pas de dates)` | Chronique laissée inchangée |
| `WARNING dates manquantes` | CPT > 0 mais X/Y non renseignés |
| `ERREUR date (fin < début)` | Incohérence bloquante |
| `ERREUR montant réel` | Somme chronique ≠ Engagé |
| `ERREUR montant prév` | Somme chronique ≠ RàF |

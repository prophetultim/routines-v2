#!/usr/bin/env python3
"""
DSCP O'Rizon — Script de mise à jour et pilotage mensuel
=========================================================
Usage:
    python dscp_update.py DSCP.xlsx                   # recalcule tout
    python dscp_update.py DSCP.xlsx --snapshot        # recalcule + snapshot historique
    python dscp_update.py DSCP.xlsx --etalement S     # courbe en S au lieu de linéaire
    python dscp_update.py DSCP.xlsx --check           # diagnostic seul, sans écriture

Auteur  : PMO O'Rizon (généré par script)
Version : 2.0.0
"""
from __future__ import annotations

import argparse
import copy
import math
import sys
import warnings
from datetime import date, datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.styles import (
    Alignment, Border, Font, GradientFill, PatternFill, Side,
)
from openpyxl.styles.numbers import FORMAT_PERCENTAGE_00
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string

warnings.filterwarnings("ignore", category=UserWarning)

# ═══════════════════════════════════════════════════════════════════════
# CONSTANTES
# ═══════════════════════════════════════════════════════════════════════

# Palette couleurs
C_BLEU      = "1F2A44"
C_ORANGE    = "F37021"
C_FOND      = "F5F5F7"
C_BORD      = "D1D5DB"
C_TXT_GRIS  = "6B7280"
C_VERT      = "16A34A"
C_ROUGE     = "DC2626"
C_BLEU_CL   = "DBEAFE"
C_ORANGE_CL = "FED7AA"
C_BLANC     = "FFFFFF"
C_GRIS_MED  = "9CA3AF"

# Colonnes C. Achats (1-indexed)
CA_PROJET   = 1   # A
CA_PHASE    = 2   # B
CA_LOT      = 3   # C
CA_EOTP     = 4   # D
CA_DESC     = 5   # E
CA_SOC      = 6   # F
CA_BI       = 7   # G  Budget Initial
CA_BV       = 8   # H  Budget en Vigueur
CA_ENG      = 9   # I  Montant engagé
CA_RECP     = 10  # J  Montant réceptionné
CA_RAF_ID   = 11  # K  RàF Identifié
CA_RAF_EST  = 12  # L  RàF Estimé
CA_RAF_TOT  = 13  # M  RàF Total
CA_CPT      = 14  # N  CPT
CA_CPT1     = 15  # O  CPT-1
CA_ECART_P  = 16  # P  Écart CPT-CPT-1
CA_ETAT     = 17  # Q  État
CA_COMM     = 20  # T  Commentaires
CA_DA       = 21  # U  Dem Achat
CA_CDE      = 22  # V  Commande
CA_POSTE    = 23  # W  Poste
CA_DEBUT    = 24  # X  date début
CA_FIN      = 25  # Y  date fin

# Chronique réelle: AA=27 → BV=74 (Jan 2026 → Déc 2029, 48 mois)
CR_COL1 = 27
CR_COLN = 74
CR_M0   = date(2026, 1, 1)
CR_NB   = 48

# Chronique prévisionnelle: BX=76 → DQ=121 (Mar 2026 → Déc 2029, 46 mois)
CP_COL1 = 76
CP_COLN = 121
CP_M0   = date(2026, 3, 1)
CP_NB   = 46

# Colonne diagnostics DR = 122
DIAG_COL = 122

# Lignes C. Achats
CA_HDR_ROW  = 3
CA_DATA_ROW1 = 4
CA_LOOKUP_ROW1 = 60  # Table de lookup État

# Colonnes DSCP (1-indexed)
DS_PROJET    = 1
DS_PHASE     = 2
DS_LOT       = 3
DS_EOTP      = 4
DS_DESC      = 5
DS_BI        = 6   # F  Budget Initial
DS_BV        = 7   # G  Budget en Vigueur
DS_AVCT      = 8   # H  Avct financier
DS_ENG       = 9   # I  Engagé
DS_RECP      = 10  # J  Réceptionné
DS_RAF_ID    = 11  # K  RàF Identifié
DS_RAF_EST   = 12  # L  RàF Estimé
DS_RAF_TOT   = 13  # M  RàF Provisionné
DS_CPT       = 14  # N  CPT
DS_CPT1      = 15  # O  CPT-1
DS_ECART_P   = 16  # P  Écart CPT-CPT-1
DS_ECART_Q   = 17  # Q  Écart CPT-BV
DS_PROV_RAF  = 18  # R  Provisions/RAF

# Paramètres projet (valeurs par défaut)
DEFAULT_DATE_COUPURE = date(2026, 5, 27)
DEFAULT_DATE_DEBUT   = date(2025, 1, 1)
DEFAULT_DATE_FIN     = date(2029, 12, 31)
DEFAULT_TOLERANCE_BV = 5   # %

ALEA_LOTS = {"RI", "RNI", "MR"}

# ═══════════════════════════════════════════════════════════════════════
# HELPERS — dates et mois
# ═══════════════════════════════════════════════════════════════════════

def _months_list(start: date, n: int) -> List[date]:
    """Retourne une liste de n premiers-du-mois à partir de start."""
    result = []
    y, m = start.year, start.month
    for _ in range(n):
        result.append(date(y, m, 1))
        m += 1
        if m > 12:
            m = 1
            y += 1
    return result

CHRON_REEL_MONTHS  = _months_list(CR_M0,  CR_NB)   # Jan-2026 … Déc-2029
CHRON_PREV_MONTHS  = _months_list(CP_M0,  CP_NB)   # Mar-2026 … Déc-2029

def _months_between(d1: date, d2: date) -> int:
    """Nombre de mois complets [d1, d2] inclus (par 1er du mois)."""
    if d1 > d2:
        return 0
    y1, m1 = d1.year, d1.month
    y2, m2 = d2.year, d2.month
    return (y2 - y1) * 12 + (m2 - m1) + 1

def _add_months(d: date, n: int) -> date:
    m = d.month + n
    y = d.year + (m - 1) // 12
    m = (m - 1) % 12 + 1
    return date(y, m, 1)

def _ceil_month(d: date) -> date:
    """Premier jour du mois courant."""
    return date(d.year, d.month, 1)

def _as_date(val) -> Optional[date]:
    """Convertit une valeur openpyxl (date, datetime, None) en date."""
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, (int, float)):
        # Numéro de série Excel (jours depuis 1899-12-30)
        try:
            from datetime import timedelta
            return (date(1899, 12, 30) + timedelta(days=int(val)))
        except Exception:
            return None
    return None

def _num(val) -> float:
    """Convertit une valeur openpyxl en float (0 si None/formule/vide)."""
    if val is None:
        return 0.0
    if isinstance(val, str):
        return 0.0
    try:
        return float(val)
    except (TypeError, ValueError):
        return 0.0

# ═══════════════════════════════════════════════════════════════════════
# ÉTALEMENT (Bloc 2)
# ═══════════════════════════════════════════════════════════════════════

def _sigmoid_weights(n: int, steepness: float = 6.0) -> List[float]:
    """
    Poids sigmoïde sur n mois, somme = 1.
    steepness contrôle la raideur (défaut 6 = courbe S modérée).
    """
    if n <= 1:
        return [1.0]
    xs = [2 * i / (n - 1) - 1 for i in range(n)]   # -1 … +1
    raw = [1 / (1 + math.exp(-steepness * x)) for x in xs]
    # transformer en poids différentiels (dérivée de la sigmoïde)
    diffs = [raw[0]] + [raw[i] - raw[i - 1] for i in range(1, n)]
    s = sum(diffs)
    return [d / s for d in diffs]

def _linear_weights(n: int) -> List[float]:
    if n <= 0:
        return []
    return [1.0 / n] * n

def compute_spread(
    amount: float,
    start: date,
    end: date,
    months: List[date],
    mode: str = "linear",
) -> List[float]:
    """
    Répartit `amount` sur la liste de mois `months` entre start et end.
    Retourne une liste de même longueur que `months`.
    """
    if amount == 0 or start is None or end is None or start > end:
        return [0.0] * len(months)

    active = [m for m in months if start <= m <= end]
    n = len(active)
    if n == 0:
        return [0.0] * len(months)

    if mode == "S":
        weights = _sigmoid_weights(n)
    else:
        weights = _linear_weights(n)

    # Construire le vecteur complet
    spread: Dict[date, float] = {m: 0.0 for m in months}
    for m, w in zip(active, weights):
        spread[m] = round(amount * w, 2)

    # Corriger l'arrondi pour garantir somme = amount
    vals = [spread[m] for m in months]
    diff = round(amount - sum(vals), 2)
    # Ajouter le résidu sur le dernier mois actif
    if active:
        spread[active[-1]] = round(spread[active[-1]] + diff, 2)

    return [spread[m] for m in months]


# ═══════════════════════════════════════════════════════════════════════
# DÉTECTION DES LIGNES FEUILLES (C. Achats)
# ═══════════════════════════════════════════════════════════════════════

def _is_formula(val) -> bool:
    return isinstance(val, str) and val.startswith("=")

def _is_subtotal_formula(val) -> bool:
    return _is_formula(val) and "SUBTOTAL" in val.upper()

def is_leaf_row(ws, row: int) -> bool:
    """
    Ligne feuille = ORIZON + Phase + Lot renseignés
                    ET col I (Engagé) NE contient PAS SUBTOTAL.
    """
    projet = ws.cell(row=row, column=CA_PROJET).value
    phase  = ws.cell(row=row, column=CA_PHASE).value
    lot    = ws.cell(row=row, column=CA_LOT).value
    eng    = ws.cell(row=row, column=CA_ENG).value

    if projet != "ORIZON" or not phase or not lot:
        return False
    if _is_subtotal_formula(eng):
        return False
    return True

def get_leaf_rows(ws) -> List[int]:
    max_row = ws.max_row
    return [r for r in range(CA_DATA_ROW1, max_row + 1) if is_leaf_row(ws, r)]

def get_last_data_row(ws) -> int:
    """Dernière ligne avec du contenu avant la table de lookup."""
    for r in range(CA_LOOKUP_ROW1, CA_DATA_ROW1, -1):
        val = ws.cell(row=r, column=CA_PROJET).value
        if val == "ORIZON":
            return r
    return CA_LOOKUP_ROW1 - 1


# ═══════════════════════════════════════════════════════════════════════
# CORRECTION DES ANOMALIES
# ═══════════════════════════════════════════════════════════════════════

def fix_anomalies(ws_ca) -> List[str]:
    """
    Corrige les anomalies connues du fichier.
    Retourne la liste des corrections appliquées.
    """
    corrections = []
    last = get_last_data_row(ws_ca)

    for r in range(CA_DATA_ROW1, last + 1):
        eotp  = ws_ca.cell(row=r, column=CA_EOTP).value
        phase = ws_ca.cell(row=r, column=CA_PHASE).value
        lot   = ws_ca.cell(row=r, column=CA_LOT).value

        # Rows 38-39 : EOTP REAL mais Phase=APD → corriger Phase=REAL
        if (
            eotp == "15E.TI34891.30.03"
            and phase == "APD"
            and lot == "M&T"
        ):
            ws_ca.cell(row=r, column=CA_PHASE).value = "REAL"
            corrections.append(f"  Ligne {r} : Phase APD → REAL (EOTP REAL détecté)")

    return corrections


# ═══════════════════════════════════════════════════════════════════════
# BLOC 2 — MISE À JOUR DES CHRONIQUES
# ═══════════════════════════════════════════════════════════════════════

def update_chroniques(
    ws_ca,
    date_coupure: date,
    date_fin: date,
    mode: str = "linear",
    alea_mode: str = "uniform",  # "uniform" ou "end"
) -> List[str]:
    """
    Pour chaque ligne feuille :
    - Chronique réelle (AA:BV)  : étale col I (Engagé) entre X et Y
    - Chronique prévisionnelle (BX:DQ) : étale col M (RàF) entre max(X,coupure) et Y
    - Aléas (RI/RNI/MR)         : étale col M de date_coupure à date_fin
    Retourne la liste des diagnostics.
    """
    diags = []
    last = get_last_data_row(ws_ca)

    # Écrire l'entête diagnostics si absent
    if not ws_ca.cell(row=CA_HDR_ROW, column=DIAG_COL).value:
        ws_ca.cell(row=CA_HDR_ROW, column=DIAG_COL).value = "Diagnostic"

    for r in range(CA_DATA_ROW1, last + 1):
        if not is_leaf_row(ws_ca, r):
            continue

        lot     = ws_ca.cell(row=r, column=CA_LOT).value
        phase   = ws_ca.cell(row=r, column=CA_PHASE).value
        eng_val = ws_ca.cell(row=r, column=CA_ENG).value
        raf_val = ws_ca.cell(row=r, column=CA_RAF_TOT).value
        cpt_val = ws_ca.cell(row=r, column=CA_CPT).value
        debut   = _as_date(ws_ca.cell(row=r, column=CA_DEBUT).value)
        fin_d   = _as_date(ws_ca.cell(row=r, column=CA_FIN).value)

        eng = _num(eng_val) if not _is_formula(eng_val) else 0.0
        raf = _num(raf_val) if not _is_formula(raf_val) else 0.0
        cpt = _num(cpt_val) if not _is_formula(cpt_val) else 0.0

        # --- Gestion Aléas (pas de dates) ---
        if lot in ALEA_LOTS:
            if alea_mode == "end":
                start_prev = date_fin
                end_prev   = date_fin
            else:
                start_prev = _ceil_month(date_coupure)
                end_prev   = date_fin

            # Chronique réelle : 0 (déjà encaissé = col J)
            for ci, col in enumerate(range(CR_COL1, CR_COLN + 1)):
                cell = ws_ca.cell(row=r, column=col)
                if not _is_formula(cell.value):
                    cell.value = 0

            # Chronique prévisionnelle : étaler RàF
            prev_vals = compute_spread(raf, start_prev, end_prev,
                                       CHRON_PREV_MONTHS, mode)
            for ci, col in enumerate(range(CP_COL1, CP_COLN + 1)):
                cell = ws_ca.cell(row=r, column=col)
                if not _is_formula(cell.value):
                    cell.value = prev_vals[ci]

            ws_ca.cell(row=r, column=DIAG_COL).value = "OK (aléa)"
            continue

        # --- Validation dates ---
        diag = "OK"
        if debut is not None and fin_d is not None and fin_d < debut:
            diag = "ERREUR date (fin < début)"
        elif (debut is None or fin_d is None) and cpt > 0:
            diag = "WARNING dates manquantes"
        elif debut is None or fin_d is None:
            diag = "OK (pas de dates)"
            ws_ca.cell(row=r, column=DIAG_COL).value = diag
            continue

        # --- Chronique réelle : Engagé → AA:BV ---
        if "ERREUR" not in diag and eng != 0:
            reel_vals = compute_spread(eng, debut, fin_d,
                                       CHRON_REEL_MONTHS, mode)
            for ci, col in enumerate(range(CR_COL1, CR_COLN + 1)):
                cell = ws_ca.cell(row=r, column=col)
                if not _is_formula(cell.value):
                    cell.value = reel_vals[ci]

            # Vérif cohérence somme ±1€
            total_r = sum(reel_vals)
            if abs(total_r - eng) > 1.0:
                diag = f"ERREUR montant réel (écart {total_r - eng:.0f}€)"

        # --- Chronique prévisionnelle : RàF → BX:DQ ---
        if "ERREUR" not in diag and raf != 0:
            start_prev = max(debut, _ceil_month(date_coupure))
            prev_vals  = compute_spread(raf, start_prev, fin_d,
                                        CHRON_PREV_MONTHS, mode)
            for ci, col in enumerate(range(CP_COL1, CP_COLN + 1)):
                cell = ws_ca.cell(row=r, column=col)
                if not _is_formula(cell.value):
                    cell.value = prev_vals[ci]

            total_p = sum(prev_vals)
            if abs(total_p - raf) > 1.0:
                if diag == "OK":
                    diag = f"ERREUR montant prév (écart {total_p - raf:.0f}€)"

        ws_ca.cell(row=r, column=DIAG_COL).value = diag
        if diag != "OK":
            diags.append(f"  Ligne {r} ({phase}/{lot}): {diag}")

    return diags


# ═══════════════════════════════════════════════════════════════════════
# MISE EN FORME CONDITIONNELLE DIAGNOSTICS (C. Achats)
# ═══════════════════════════════════════════════════════════════════════

def apply_diag_formatting(ws_ca):
    """Applique la mise en forme conditionnelle sur la colonne Diagnostics."""
    from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
    from openpyxl.styles import PatternFill

    diag_col_letter = get_column_letter(DIAG_COL)
    rng = f"{diag_col_letter}{CA_DATA_ROW1}:{diag_col_letter}200"

    red_fill    = PatternFill(fill_type="solid", fgColor=C_ROUGE)
    orange_fill = PatternFill(fill_type="solid", fgColor=C_ORANGE)

    ws_ca.conditional_formatting.add(
        rng,
        FormulaRule(
            formula=[f'NOT(ISERROR(SEARCH("ERREUR",{diag_col_letter}{CA_DATA_ROW1})))'],
            fill=red_fill,
        ),
    )
    ws_ca.conditional_formatting.add(
        rng,
        FormulaRule(
            formula=[f'NOT(ISERROR(SEARCH("WARNING",{diag_col_letter}{CA_DATA_ROW1})))'],
            fill=orange_fill,
        ),
    )


# ═══════════════════════════════════════════════════════════════════════
# BLOC 3 — FORMULES DSCP
# ═══════════════════════════════════════════════════════════════════════

# Structure DSCP : mapping row → (type, phase, lot)
# type: "leaf" | "phase_total" | "grand_total"
DSCP_STRUCTURE = [
    # Phase FAISA
    (5,  "phase_total", "FAISA", None,   [6, 7]),
    (6,  "leaf",        "FAISA", "MOA",  None),
    (7,  "leaf",        "FAISA", "AMOA", None),
    # Phase APD
    (9,  "phase_total", "APD",   None,   [10, 11, 12, 13]),
    (10, "leaf",        "APD",   "MOA",  None),
    (11, "leaf",        "APD",   "M&T",  None),
    (12, "leaf",        "APD",   "AMOA", None),
    (13, "leaf",        "APD",   "Aléas",None),   # Aléas APD
    # Phase EXE
    (15, "phase_total", "EXE",   None,   [16, 17, 18, 19]),
    (16, "leaf",        "EXE",   "MOA",  None),
    (17, "leaf",        "EXE",   "M&T",  None),
    (18, "leaf",        "EXE",   "AMOA", None),
    (19, "leaf",        "EXE",   "Aléas",None),
    # Phase REAL
    (21, "phase_total", "REAL",  None,   [22, 23, 24, 25]),
    (22, "leaf",        "REAL",  "MOA",  None),
    (23, "leaf",        "REAL",  "M&T",  None),
    (24, "leaf",        "REAL",  "AMOA", None),
    (25, "leaf",        "REAL",  "MEE",  None),
    # Aléas transversaux
    (27, "phase_total", "Aléas", None,   [28, 29, 30]),
    (28, "leaf",        "REAL",  "RI",   None),
    (29, "leaf",        "REAL",  "RNI",  None),
    (30, "leaf",        "REAL",  "MR",   None),
    # Totaux agrégés
    (32, "grand_total", None,    None,   [5, 9]),          # Études
    (33, "grand_total", None,    None,   [15, 21, 27]),    # Réalisation
    (34, "grand_total", None,    None,   [32, 33]),        # Grand total
]

# Mapping colonne DSCP → colonne C. Achats (pour les SUMIFS)
# (DS col, CA col)
DSCP_TO_CA = [
    (DS_BI,     CA_BI),
    (DS_BV,     CA_BV),
    (DS_ENG,    CA_ENG),
    (DS_RECP,   CA_RECP),
    (DS_RAF_ID, CA_RAF_ID),
    (DS_RAF_EST,CA_RAF_EST),
    (DS_RAF_TOT,CA_RAF_TOT),
    (DS_CPT,    CA_CPT),
    (DS_CPT1,   CA_CPT1),
]

def _ca_col_letter(ca_col: int) -> str:
    return get_column_letter(ca_col)

def _sumifs_formula(ds_col: int, phase: str, lot: str, last_ca_row: int) -> str:
    """Génère une formule SOMME.SI.ENS (SUMIFS) pour la colonne DS sur C.Achats."""
    ca_col = None
    for ds_c, ca_c in DSCP_TO_CA:
        if ds_c == ds_col:
            ca_col = ca_c
            break
    if ca_col is None:
        return "0"

    ca_col_l = _ca_col_letter(ca_col)
    ph_col_l = _ca_col_letter(CA_PHASE)
    lt_col_l = _ca_col_letter(CA_LOT)

    # Plages explicites pour éviter volatilité sur colonne entière
    data_end = max(last_ca_row, 60)
    sum_rng  = f"'C. Achats'!{ca_col_l}{CA_DATA_ROW1}:{ca_col_l}{data_end}"
    ph_rng   = f"'C. Achats'!{ph_col_l}{CA_DATA_ROW1}:{ph_col_l}{data_end}"
    lt_rng   = f"'C. Achats'!{lt_col_l}{CA_DATA_ROW1}:{lt_col_l}{data_end}"

    return (
        f"=IFERROR(SUMIFS({sum_rng},{ph_rng},\"{phase}\","
        f"{lt_rng},\"{lot}\"),0)"
    )

def _sum_rows_formula(ds_col: int, row_indices: List[int]) -> str:
    """Génère une formule SOMME sur plusieurs lignes DSCP."""
    col_l = get_column_letter(ds_col)
    parts = [f"{col_l}{r}" for r in row_indices]
    return "=IFERROR(" + "+".join(parts) + ",0)"

def _avct_formula(row: int) -> str:
    """Avct financier = Réceptionné / CPT, protégé SIERREUR."""
    j_col = get_column_letter(DS_RECP)
    n_col = get_column_letter(DS_CPT)
    return f"=IFERROR({j_col}{row}/{n_col}{row},0)"

def _ecart_p_formula(row: int) -> str:
    n = get_column_letter(DS_CPT)
    o = get_column_letter(DS_CPT1)
    return f"=IFERROR({n}{row}-{o}{row},0)"

def _ecart_q_formula(row: int) -> str:
    n = get_column_letter(DS_CPT)
    g = get_column_letter(DS_BV)
    return f"=IFERROR({n}{row}-{g}{row},0)"

def _prov_raf_formula(row: int) -> str:
    """Provisions / RàF = RàF / CPT."""
    m = get_column_letter(DS_RAF_TOT)
    n = get_column_letter(DS_CPT)
    return f"=IFERROR({m}{row}/{n}{row},0)"

def update_dscp_formulas(ws_ds, last_ca_row: int):
    """
    Met à jour les formules de l'onglet DSCP avec SUMIFS et sous-totaux.
    """
    for entry in DSCP_STRUCTURE:
        row = entry[0]
        typ = entry[1]

        if typ == "leaf":
            phase = entry[2]
            lot   = entry[3]

            for ds_col, _ca_col in DSCP_TO_CA:
                # Ne pas écraser Budget Initial / BV déjà saisis manuellement
                # (on les laisse si déjà renseignés)
                existing = ws_ds.cell(row=row, column=ds_col).value
                if ds_col in (DS_BI, DS_BV) and existing not in (None, 0, ""):
                    continue
                ws_ds.cell(row=row, column=ds_col).value = \
                    _sumifs_formula(ds_col, phase, lot, last_ca_row)

            # Formules calculées
            ws_ds.cell(row=row, column=DS_AVCT).value    = _avct_formula(row)
            ws_ds.cell(row=row, column=DS_ECART_P).value = _ecart_p_formula(row)
            ws_ds.cell(row=row, column=DS_ECART_Q).value = _ecart_q_formula(row)
            ws_ds.cell(row=row, column=DS_PROV_RAF).value = _prov_raf_formula(row)

        elif typ == "phase_total":
            child_rows = entry[4]
            for ds_col in [DS_BI, DS_BV, DS_ENG, DS_RECP, DS_RAF_ID,
                           DS_RAF_EST, DS_RAF_TOT, DS_CPT, DS_CPT1]:
                ws_ds.cell(row=row, column=ds_col).value = \
                    _sum_rows_formula(ds_col, child_rows)
            ws_ds.cell(row=row, column=DS_AVCT).value    = _avct_formula(row)
            ws_ds.cell(row=row, column=DS_ECART_P).value = _ecart_p_formula(row)
            ws_ds.cell(row=row, column=DS_ECART_Q).value = _ecart_q_formula(row)
            ws_ds.cell(row=row, column=DS_PROV_RAF).value = _prov_raf_formula(row)

        elif typ == "grand_total":
            child_rows = entry[4]
            for ds_col in [DS_BI, DS_BV, DS_ENG, DS_RECP, DS_RAF_ID,
                           DS_RAF_EST, DS_RAF_TOT, DS_CPT, DS_CPT1]:
                ws_ds.cell(row=row, column=ds_col).value = \
                    _sum_rows_formula(ds_col, child_rows)
            ws_ds.cell(row=row, column=DS_AVCT).value    = _avct_formula(row)
            ws_ds.cell(row=row, column=DS_ECART_P).value = _ecart_p_formula(row)
            ws_ds.cell(row=row, column=DS_ECART_Q).value = _ecart_q_formula(row)
            ws_ds.cell(row=row, column=DS_PROV_RAF).value = _prov_raf_formula(row)


# ═══════════════════════════════════════════════════════════════════════
# HELPERS STYLE OPENPYXL
# ═══════════════════════════════════════════════════════════════════════

def _fill(hex_color: str) -> PatternFill:
    return PatternFill(fill_type="solid", fgColor=hex_color)

def _font(
    name: str = "Calibri",
    size: int = 11,
    bold: bool = False,
    italic: bool = False,
    color: str = "000000",
) -> Font:
    return Font(name=name, size=size, bold=bold, italic=italic, color=color)

def _border_left(color: str = C_BORD, width: str = "thin") -> Border:
    side  = Side(style=width, color=color)
    thin  = Side(style="thin", color=C_BORD)
    return Border(left=side, top=thin, bottom=thin, right=thin)

def _border_all(color: str = C_BORD, width: str = "thin") -> Border:
    s = Side(style=width, color=color)
    return Border(left=s, top=s, right=s, bottom=s)

def _align(h: str = "left", v: str = "center", wrap: bool = False) -> Alignment:
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def _write_cell(ws, row, col, value, font=None, fill=None,
                alignment=None, border=None, number_format=None):
    cell = ws.cell(row=row, column=col)
    cell.value = value
    if font:        cell.font = font
    if fill:        cell.fill = fill
    if alignment:   cell.alignment = alignment
    if border:      cell.border = border
    if number_format: cell.number_format = number_format

def _merge_and_style(ws, top, left, bottom, right,
                     value="", font=None, fill=None,
                     alignment=None, border=None, number_format=None):
    tl = ws.cell(row=top, column=left)
    tl.value = value
    if font:        tl.font = font
    if fill:        tl.fill = fill
    if alignment:   tl.alignment = alignment
    if border:      tl.border = border
    if number_format: tl.number_format = number_format
    if not (top == bottom and left == right):
        ws.merge_cells(
            start_row=top, start_column=left,
            end_row=bottom, end_column=right
        )


# ═══════════════════════════════════════════════════════════════════════
# BLOC 1 — TABLEAU DE BORD
# ═══════════════════════════════════════════════════════════════════════

# Positions colonnes dashboard (1-indexed)
DB_COL_A   = 1   # Respiration gauche
DB_COL_B   = 2
DB_COL_C   = 3
DB_COL_D   = 4   # Spacer
DB_COL_E   = 5
DB_COL_F   = 6
DB_COL_G   = 7   # Spacer
DB_COL_H   = 8
DB_COL_I   = 9
DB_COL_J   = 10  # Spacer
DB_COL_K   = 11
DB_COL_L   = 12
DB_COL_M   = 13  # Spacer
DB_COL_N   = 14
DB_COL_O   = 15
DB_COL_P   = 16  # Spacer
DB_COL_Q   = 17
DB_COL_R   = 18
DB_COL_S   = 19  # Paramètres labels
DB_COL_T   = 20  # Paramètres valeurs / respiration droite

# Positions lignes
DB_ROW_BREATH1  = 1
DB_ROW_TITLE    = 2
DB_ROW_BAND     = 3
DB_ROW_KPI_LBL  = 4
DB_ROW_KPI_SPC  = 5
DB_ROW_KPI_VAL  = 6
DB_ROW_KPI_HNT  = 7
DB_ROW_BREATH2  = 8
DB_ROW_G1_HDR   = 9
DB_ROW_G1_START = 10
DB_ROW_G1_END   = 26
DB_ROW_BREATH3  = 27
DB_ROW_G2_HDR   = 28
DB_ROW_G2_START = 29
DB_ROW_G2_END   = 45
DB_ROW_ALEA_A   = 46
DB_ROW_ALEA_B   = 47
DB_ROW_FOOTER   = 48
DB_ROW_DATA_START = 60   # Zone données masquées

# Cellules paramètres (dans colonne S-T)
PARAM_COUPURE_LABEL_ROW = 3
PARAM_COUPURE_VAL_ROW   = 3
PARAM_TOL_ROW           = 4
PARAM_DEBUT_ROW         = 5
PARAM_FIN_ROW           = 6

# Cellules paramètres — positions exactes
PARAM_COUPURE_CELL = (DB_ROW_KPI_LBL, DB_COL_S)   # S4 → valeur en T4
PARAM_TOL_CELL     = (DB_ROW_KPI_SPC, DB_COL_S)   # S5 → T5
PARAM_DEBUT_CELL   = (DB_ROW_KPI_VAL, DB_COL_S)   # S6 → T6
PARAM_FIN_CELL     = (DB_ROW_KPI_HNT, DB_COL_S)   # S7 → T7

def _param_val_cell(param_row, col=DB_COL_T):
    """Retourne 'T4', 'T5'... pour une ligne donnée."""
    return f"{get_column_letter(col)}{param_row}"


def _setup_db_dimensions(ws):
    """Configure largeurs de colonnes et hauteurs de lignes."""
    from openpyxl.utils import get_column_letter

    col_widths = {
        DB_COL_A: 1.5,    # Respiration gauche
        DB_COL_B: 10,
        DB_COL_C: 10,
        DB_COL_D: 1.5,
        DB_COL_E: 10,
        DB_COL_F: 10,
        DB_COL_G: 1.5,
        DB_COL_H: 10,
        DB_COL_I: 10,
        DB_COL_J: 1.5,
        DB_COL_K: 10,
        DB_COL_L: 10,
        DB_COL_M: 1.5,
        DB_COL_N: 10,
        DB_COL_O: 10,
        DB_COL_P: 1.5,
        DB_COL_Q: 10,
        DB_COL_R: 10,
        DB_COL_S: 12,
        DB_COL_T: 14,
    }
    for col, w in col_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    row_heights = {
        DB_ROW_BREATH1:  8,
        DB_ROW_TITLE:   32,
        DB_ROW_BAND:     8,
        DB_ROW_KPI_LBL: 18,
        DB_ROW_KPI_SPC: 10,
        DB_ROW_KPI_VAL: 28,
        DB_ROW_KPI_HNT: 14,
        DB_ROW_BREATH2:  8,
        DB_ROW_G1_HDR:  22,
        DB_ROW_G2_HDR:  22,
        DB_ROW_ALEA_A:  16,
        DB_ROW_ALEA_B:  14,
        DB_ROW_FOOTER:  14,
    }
    for r, h in row_heights.items():
        ws.row_dimensions[r].height = h


def _draw_title_band(ws):
    """Bandeau titre ligne 2 (B2:R2) + bande orange ligne 3 (B3:R3)."""
    _merge_and_style(
        ws, DB_ROW_TITLE, DB_COL_B, DB_ROW_TITLE, DB_COL_R,
        value="TABLEAU DE BORD — PROJET O'RIZON",
        font=_font("Calibri", 18, bold=True, color=C_BLANC),
        fill=_fill(C_BLEU),
        alignment=_align("center", "center"),
    )
    _merge_and_style(
        ws, DB_ROW_BAND, DB_COL_B, DB_ROW_BAND, DB_COL_R,
        value="",
        fill=_fill(C_ORANGE),
        alignment=_align("center", "center"),
    )


def _draw_params(ws, params: dict):
    """Bloc paramètres en S4:T7."""
    param_rows = [
        (DB_ROW_KPI_LBL, "Date coupure",  params["date_coupure"],  "dd/mm/yyyy"),
        (DB_ROW_KPI_SPC, "Tolérance BV%", params["tolerance_bv"],  "0%"),
        (DB_ROW_KPI_VAL, "Début projet",  params["date_debut"],    "dd/mm/yyyy"),
        (DB_ROW_KPI_HNT, "Fin projet",    params["date_fin"],      "dd/mm/yyyy"),
    ]
    for row, label, value, fmt in param_rows:
        # Label (col S)
        _write_cell(
            ws, row, DB_COL_S, label,
            font=_font("Calibri", 8, color=C_TXT_GRIS),
            fill=_fill(C_FOND),
            alignment=_align("right", "center"),
        )
        # Valeur (col T) — cellule saisissable
        cell = ws.cell(row=row, column=DB_COL_T)
        cell.value = value
        cell.font = _font("Calibri", 9, bold=True, color=C_BLEU)
        cell.fill = _fill("FFFDE7")   # fond jaune pâle = input
        cell.alignment = _align("center", "center")
        cell.number_format = fmt
        cell.border = _border_all(C_ORANGE)


def _kpi_card(ws, row_lbl, row_spc, row_val, row_hnt,
              col_l, col_r, label, formula_val, hint, color_hex,
              number_format='# ##0 €'):
    """Dessine une carte KPI fusionnée sur 2 colonnes."""
    thick_orange = Side(style="medium", color=C_ORANGE)
    thin_bord    = Side(style="thin",  color=C_BORD)
    left_border  = Border(left=thick_orange, top=thin_bord, right=thin_bord, bottom=thin_bord)

    for row in [row_lbl, row_spc, row_val, row_hnt]:
        for col in range(col_l, col_r + 1):
            ws.cell(row=row, column=col).fill  = _fill(C_BLANC)
            ws.cell(row=row, column=col).border = left_border

    # Fusionner label
    _merge_and_style(
        ws, row_lbl, col_l, row_lbl, col_r,
        value=label,
        font=_font("Calibri", 9, bold=True, color=C_TXT_GRIS),
        fill=_fill(C_BLANC),
        alignment=_align("left", "bottom"),
    )
    # Valeur principale
    _merge_and_style(
        ws, row_val, col_l, row_val, col_r,
        value=formula_val,
        font=_font("Calibri", 20, bold=True, color=color_hex),
        fill=_fill(C_BLANC),
        alignment=_align("center", "center"),
        number_format=number_format,
    )
    # Hint
    _merge_and_style(
        ws, row_hnt, col_l, row_hnt, col_r,
        value=hint,
        font=_font("Calibri", 8, italic=True, color=C_TXT_GRIS),
        fill=_fill(C_BLANC),
        alignment=_align("center", "center"),
    )


def _draw_kpi_cards(ws, params: dict):
    """Les 6 KPI cards."""
    # Référence cellule paramètre coupure
    coupure_cell = f"T{DB_ROW_KPI_LBL}"

    # Formules KPI (toutes en référence à C. Achats)
    # BV total
    f_bv  = "=IFERROR(SUM('C. Achats'!H:H),0)"
    # CPT total
    f_cpt = "=IFERROR(SUM('C. Achats'!N:N),0)"
    # Écart CPT/BV — valeur brute (couleur gérée manuellement via valeur + conditional)
    f_ecart = f"=IFERROR({get_column_letter(DB_COL_H)}{DB_ROW_KPI_VAL}-{get_column_letter(DB_COL_B)}{DB_ROW_KPI_VAL},0)"
    # Avct financier = Réceptionné / BV
    f_avct_fin = f"=IFERROR(SUM('C. Achats'!J:J)/SUM('C. Achats'!H:H),0)"
    # Avct temporel = (coupure - debut) / (fin - debut)
    f_avct_tmp = (
        f"=IFERROR(({coupure_cell}-T{DB_ROW_KPI_VAL})"
        f"/(T{DB_ROW_KPI_HNT}-T{DB_ROW_KPI_VAL}),0)"
    )
    # RàF total
    f_raf = "=IFERROR(SUM('C. Achats'!M:M),0)"

    # Hints
    h_bv      = "=IFERROR(\"Initial : \"&TEXT(SUM('C. Achats'!G:G),\"# ##0\")&\" €\",\"\")"
    h_cpt     = f"=\"Réévalué au \"&TEXT({coupure_cell},\"dd/mm/yyyy\")"
    h_ecart   = "=IFERROR(TEXT(ABS(H6/B6-1),\"0,0%\")&\" vs BI\",\"\")"
    h_avct_f  = "Réceptionné / BV"
    h_avct_t  = "Mois écoulés / durée totale"
    h_raf     = "Identifié + Estimé"

    cards = [
        # (col_l, col_r, label, formula, hint, color, fmt)
        (DB_COL_B, DB_COL_C, "BUDGET EN VIGUEUR",  f_bv,       h_bv,      C_BLEU,   "# ##0 €"),
        (DB_COL_E, DB_COL_F, "CPT",                f_cpt,      h_cpt,     C_BLEU,   "# ##0 €"),
        (DB_COL_H, DB_COL_I, "ÉCART CPT / BV",     f_ecart,    h_ecart,   C_ROUGE,  "# ##0 €"),
        (DB_COL_K, DB_COL_L, "AVCT FINANCIER",     f_avct_fin, h_avct_f,  C_ORANGE, "0,0%"),
        (DB_COL_N, DB_COL_O, "AVCT TEMPOREL",      f_avct_tmp, h_avct_t,  C_BLEU,   "0,0%"),
        (DB_COL_Q, DB_COL_R, "RESTE À FAIRE",      f_raf,      h_raf,     C_BLEU,   "# ##0 €"),
    ]

    for col_l, col_r, label, fval, hint, color, fmt in cards:
        _kpi_card(
            ws,
            DB_ROW_KPI_LBL, DB_ROW_KPI_SPC, DB_ROW_KPI_VAL, DB_ROW_KPI_HNT,
            col_l, col_r,
            label, fval, hint, color, number_format=fmt,
        )

    # Mettre le hint CPT comme formule
    ws.cell(row=DB_ROW_KPI_HNT, column=DB_COL_E).value = h_cpt

    # Mettre le hint BV comme formule
    ws.cell(row=DB_ROW_KPI_HNT, column=DB_COL_B).value = h_bv

    # Mettre le hint Écart comme formule
    ws.cell(row=DB_ROW_KPI_HNT, column=DB_COL_H).value = h_ecart


def _draw_chart_headers(ws):
    """En-têtes des sections graphiques."""
    gray_bg = _fill(C_FOND)
    title_font = _font("Calibri", 12, bold=True, color=C_BLEU)

    # Graphes ligne 1
    _merge_and_style(
        ws, DB_ROW_G1_HDR, DB_COL_B, DB_ROW_G1_HDR, DB_COL_J - 1,
        value="▶  Courbe en S — Coût cumulé",
        font=title_font, fill=gray_bg,
        alignment=_align("left", "center"),
    )
    _merge_and_style(
        ws, DB_ROW_G1_HDR, DB_COL_K, DB_ROW_G1_HDR, DB_COL_R,
        value="▶  Flux mensuel (Engagé / Réceptionné / RàF)",
        font=title_font, fill=gray_bg,
        alignment=_align("left", "center"),
    )

    # Graphes ligne 2
    _merge_and_style(
        ws, DB_ROW_G2_HDR, DB_COL_B, DB_ROW_G2_HDR, DB_COL_F,
        value="▶  CPT par Phase",
        font=title_font, fill=gray_bg,
        alignment=_align("left", "center"),
    )
    _merge_and_style(
        ws, DB_ROW_G2_HDR, DB_COL_H, DB_ROW_G2_HDR, DB_COL_L,
        value="▶  CPT par Lot",
        font=title_font, fill=gray_bg,
        alignment=_align("left", "center"),
    )
    _merge_and_style(
        ws, DB_ROW_G2_HDR, DB_COL_N, DB_ROW_G2_HDR, DB_COL_R,
        value="▶  Top 8 Postes — BV vs CPT",
        font=title_font, fill=gray_bg,
        alignment=_align("left", "center"),
    )


def _build_chart_data_zone(ws, ws_ca, params: dict):
    """
    Zone masquée lignes 60-110 : données pour les graphiques.
    Retourne un dict avec les plages de référence.
    """
    data_start = DB_ROW_DATA_START
    coupure    = params["date_coupure"]
    date_debut = params["date_debut"]

    # En-têtes bloc S-curve (cols A à G de la zone masquée, col 1=A)
    headers = ["Mois", "BV cumulé", "Réel cumulé", "Prév cumulé",
               "BV +5%", "BV -5%", "Flux Eng", "Flux Récp", "Flux RàF"]
    hrow = data_start
    for ci, h in enumerate(headers, 1):
        ws.cell(row=hrow, column=ci).value = h
        ws.cell(row=hrow, column=ci).font = _font("Calibri", 8, bold=True, color=C_TXT_GRIS)

    months = CHRON_REEL_MONTHS   # 48 mois Jan-2026 → Déc-2029
    tol    = params["tolerance_bv"] or 0.05

    # Récupérer les chroniques depuis C. Achats (valeurs calculées)
    # On lit les colonnes AA:BV (réel) et BX:DQ (prévisionnel) de C. Achats
    last_ca = get_last_data_row(ws_ca)

    # Calculer les montants mensuels par agrégation
    reel_monthly  = [0.0] * CR_NB
    prev_monthly  = [0.0] * CP_NB
    eng_monthly   = [0.0] * CR_NB

    for r in range(CA_DATA_ROW1, last_ca + 1):
        if not is_leaf_row(ws_ca, r):
            continue
        for ci in range(CR_NB):
            v = ws_ca.cell(row=r, column=CR_COL1 + ci).value
            if v and not _is_formula(v):
                reel_monthly[ci] += _num(v)
        for ci in range(CP_NB):
            v = ws_ca.cell(row=r, column=CP_COL1 + ci).value
            if v and not _is_formula(v):
                prev_monthly[ci] += _num(v)
        # Engagé = chronique réelle pour les mois ≤ coupure
        for ci in range(CR_NB):
            m = months[ci]
            v = ws_ca.cell(row=r, column=CR_COL1 + ci).value
            if v and not _is_formula(v) and m <= coupure:
                eng_monthly[ci] += _num(v)

    # BV total (pour courbe en S)
    bv_total_val = 0.0
    for r in range(CA_DATA_ROW1, last_ca + 1):
        v = ws_ca.cell(row=r, column=CA_BV).value
        if v and not _is_formula(v):
            bv_total_val += _num(v)

    # Étaler BV linéairement sur toute la durée (Jan-2026 → Déc-2029)
    n_months = len(months)
    bv_per_month = bv_total_val / n_months if n_months > 0 else 0

    bv_cum   = 0.0
    reel_cum = 0.0
    prev_cum = 0.0

    for ci, m in enumerate(months):
        row = data_start + 1 + ci
        bv_cum   += bv_per_month
        reel_cum += reel_monthly[ci]
        # Pour le prévisionnel : uniquement les mois > coupure
        prev_ci = None
        if m > coupure:
            # Chercher l'index dans CHRON_PREV_MONTHS
            if m in CHRON_PREV_MONTHS:
                prev_ci = CHRON_PREV_MONTHS.index(m)
        if prev_ci is not None:
            prev_cum += prev_monthly[prev_ci]

        ws.cell(row=row, column=1).value = m.strftime("%b-%Y")
        ws.cell(row=row, column=2).value = round(bv_cum, 0)
        ws.cell(row=row, column=3).value = round(reel_cum, 0) if m <= coupure else None
        ws.cell(row=row, column=4).value = round(reel_cum + prev_cum, 0) if m > coupure else None
        ws.cell(row=row, column=5).value = round(bv_cum * (1 + tol), 0)
        ws.cell(row=row, column=6).value = round(bv_cum * (1 - tol), 0)
        ws.cell(row=row, column=7).value = round(eng_monthly[ci], 0)
        ws.cell(row=row, column=8).value = round(reel_monthly[ci], 0)
        # Flux RàF prévisionnel
        if m > coupure:
            prev_ci2 = CHRON_PREV_MONTHS.index(m) if m in CHRON_PREV_MONTHS else None
            ws.cell(row=row, column=9).value = round(prev_monthly[prev_ci2], 0) if prev_ci2 is not None else 0
        else:
            ws.cell(row=row, column=9).value = 0

    # Zone CPT par phase (col 11-12)
    phases_cpt = {"FAISA": 0.0, "APD": 0.0, "EXE": 0.0, "REAL": 0.0}
    lots_cpt   = {"MOA": 0.0, "AMOA": 0.0, "M&T": 0.0, "MEE": 0.0}
    # On lira depuis DSCP si renseigné, sinon depuis C. Achats
    for r in range(CA_DATA_ROW1, last_ca + 1):
        if not is_leaf_row(ws_ca, r):
            continue
        phase = ws_ca.cell(row=r, column=CA_PHASE).value
        lot   = ws_ca.cell(row=r, column=CA_LOT).value
        cpt_v = ws_ca.cell(row=r, column=CA_CPT).value
        cpt   = _num(cpt_v) if not _is_formula(cpt_v) else 0.0
        if phase in phases_cpt:
            phases_cpt[phase] += cpt
        if lot in lots_cpt:
            lots_cpt[lot] += cpt

    phase_row  = data_start + CR_NB + 2
    lots_row   = data_start + CR_NB + 7

    ws.cell(row=phase_row, column=1).value = "Phase"
    ws.cell(row=phase_row, column=2).value = "CPT"
    for i, (ph, v) in enumerate(phases_cpt.items(), 1):
        ws.cell(row=phase_row + i, column=1).value = ph
        ws.cell(row=phase_row + i, column=2).value = round(v, 0)

    ws.cell(row=lots_row, column=1).value = "Lot"
    ws.cell(row=lots_row, column=2).value = "CPT"
    for i, (lot, v) in enumerate(lots_cpt.items(), 1):
        ws.cell(row=lots_row + i, column=1).value = lot
        ws.cell(row=lots_row + i, column=2).value = round(v, 0)

    # Top 8 par CPT (col 4-6)
    top8_rows = []
    for r in range(CA_DATA_ROW1, last_ca + 1):
        if not is_leaf_row(ws_ca, r):
            continue
        desc  = ws_ca.cell(row=r, column=CA_DESC).value or ""
        bv_v  = ws_ca.cell(row=r, column=CA_BV).value
        cpt_v = ws_ca.cell(row=r, column=CA_CPT).value
        bv    = _num(bv_v) if not _is_formula(bv_v) else 0.0
        cpt   = _num(cpt_v) if not _is_formula(cpt_v) else 0.0
        if cpt > 0 or bv > 0:
            top8_rows.append((desc[:30], bv, cpt))

    top8_rows.sort(key=lambda x: x[2], reverse=True)
    top8_rows = top8_rows[:8]

    top8_hrow = lots_row + 7
    ws.cell(row=top8_hrow, column=4).value = "Libellé"
    ws.cell(row=top8_hrow, column=5).value = "BV"
    ws.cell(row=top8_hrow, column=6).value = "CPT"
    for i, (desc, bv, cpt) in enumerate(top8_rows, 1):
        ws.cell(row=top8_hrow + i, column=4).value = desc
        ws.cell(row=top8_hrow + i, column=5).value = round(bv, 0)
        ws.cell(row=top8_hrow + i, column=6).value = round(cpt, 0)

    # Masquer les lignes de données
    for r in range(data_start, data_start + 110):
        ws.row_dimensions[r].hidden = True

    return {
        "scurve_start": data_start + 1,
        "scurve_end":   data_start + CR_NB,
        "phase_start":  phase_row + 1,
        "phase_end":    phase_row + 4,
        "lots_start":   lots_row + 1,
        "lots_end":     lots_row + 4,
        "top8_start":   top8_hrow + 1,
        "top8_end":     top8_hrow + len(top8_rows),
    }


def _add_charts(ws, refs: dict):
    """Ajoute les 5 graphiques openpyxl."""
    from openpyxl.chart import LineChart, BarChart, DoughnutChart, Reference

    s_start = refs["scurve_start"]
    s_end   = refs["scurve_end"]

    # ── Graphe 1 : Courbe en S ──────────────────────────────────────────
    lc = LineChart()
    lc.title    = None
    lc.style    = 10
    lc.grouping = "standard"
    lc.smooth   = True
    lc.y_axis.numFmt = '#,##0'

    # Ajouter toutes les séries via add_data (seule méthode fiable openpyxl)
    for series_col in [2, 3, 4, 5, 6]:
        data = Reference(ws, min_col=series_col,
                         min_row=s_start - 1, max_row=s_end)
        lc.add_data(data, titles_from_data=True)

    # Coloriser après ajout
    colors_lines = [C_BORD, C_BLEU, C_ORANGE, "F0F0F0", "F0F0F0"]
    widths       = [20000,  22000,  22000,    8000,    8000]
    for i, (col, w) in enumerate(zip(colors_lines, widths)):
        s = lc.series[i]
        s.graphicalProperties.line.solidFill = col
        s.graphicalProperties.line.width     = w
        s.smooth = True

    cats = Reference(ws, min_col=1, min_row=s_start, max_row=s_end)
    lc.set_categories(cats)
    lc.legend.position = "b"
    lc.width  = 14
    lc.height = 10
    ws.add_chart(lc, f"B{DB_ROW_G1_START}")

    # ── Graphe 2 : Flux mensuel empilé ─────────────────────────────────
    bc = BarChart()
    bc.type     = "col"
    bc.grouping = "stacked"
    bc.overlap  = 100
    bc.title    = None
    bc.style    = 10

    for series_col in [7, 8, 9]:
        data = Reference(ws, min_col=series_col,
                         min_row=s_start - 1, max_row=s_end)
        bc.add_data(data, titles_from_data=True)

    bc.series[0].graphicalProperties.solidFill = C_BLEU
    bc.series[1].graphicalProperties.solidFill = C_ORANGE
    bc.series[2].graphicalProperties.solidFill = C_GRIS_MED

    cats2 = Reference(ws, min_col=1, min_row=s_start, max_row=s_end)
    bc.set_categories(cats2)
    bc.legend.position = "b"
    bc.width  = 10
    bc.height = 10
    ws.add_chart(bc, f"K{DB_ROW_G1_START}")

    # ── Graphe 3 : Donut Phase ─────────────────────────────────────────
    dc_ph = DoughnutChart()
    dc_ph.holeSize = 60
    dc_ph.title    = None
    dc_ph.style    = 10

    ph_data = Reference(ws, min_col=2,
                        min_row=refs["phase_start"] - 1,
                        max_row=refs["phase_end"])
    ph_cats = Reference(ws, min_col=1,
                        min_row=refs["phase_start"],
                        max_row=refs["phase_end"])
    dc_ph.add_data(ph_data, titles_from_data=True)
    dc_ph.set_categories(ph_cats)
    dc_ph.legend.position = "r"
    dc_ph.width  = 8
    dc_ph.height = 10
    ws.add_chart(dc_ph, f"B{DB_ROW_G2_START}")

    # ── Graphe 4 : Donut Lot ───────────────────────────────────────────
    dc_lt = DoughnutChart()
    dc_lt.holeSize = 60
    dc_lt.title    = None
    dc_lt.style    = 10

    lt_data = Reference(ws, min_col=2,
                        min_row=refs["lots_start"] - 1,
                        max_row=refs["lots_end"])
    lt_cats = Reference(ws, min_col=1,
                        min_row=refs["lots_start"],
                        max_row=refs["lots_end"])
    dc_lt.add_data(lt_data, titles_from_data=True)
    dc_lt.set_categories(lt_cats)
    dc_lt.legend.position = "r"
    dc_lt.width  = 8
    dc_lt.height = 10
    ws.add_chart(dc_lt, f"H{DB_ROW_G2_START}")

    # ── Graphe 5 : Top 8 BV vs CPT ────────────────────────────────────
    bc_top = BarChart()
    bc_top.type     = "bar"
    bc_top.grouping = "clustered"
    bc_top.title    = None
    bc_top.style    = 10

    t_start = refs["top8_start"]
    t_end   = refs.get("top8_end", t_start + 7)
    if t_end < t_start:
        t_end = t_start

    bv_ref  = Reference(ws, min_col=5, min_row=t_start - 1, max_row=t_end)
    cpt_ref = Reference(ws, min_col=6, min_row=t_start - 1, max_row=t_end)
    bc_top.add_data(bv_ref,  titles_from_data=True)
    bc_top.add_data(cpt_ref, titles_from_data=True)

    bc_top.series[0].graphicalProperties.solidFill = C_BORD
    bc_top.series[1].graphicalProperties.solidFill = C_BLEU

    cats_top = Reference(ws, min_col=4, min_row=t_start, max_row=t_end)
    bc_top.set_categories(cats_top)
    bc_top.legend.position = "b"
    bc_top.width  = 8
    bc_top.height = 10
    ws.add_chart(bc_top, f"N{DB_ROW_G2_START}")


def _draw_alea_block(ws, ws_ca):
    """Bloc Aléas & Provisions en lignes 46-47."""
    last = get_last_data_row(ws_ca)

    ri_total  = 0.0
    rni_total = 0.0
    mr_total  = 0.0
    bv_total  = 0.0

    for r in range(CA_DATA_ROW1, last + 1):
        lot = ws_ca.cell(row=r, column=CA_LOT).value
        m_v = ws_ca.cell(row=r, column=CA_RAF_TOT).value
        h_v = ws_ca.cell(row=r, column=CA_BV).value
        m   = _num(m_v) if not _is_formula(m_v) else 0.0
        h   = _num(h_v) if not _is_formula(h_v) else 0.0
        bv_total += h
        if lot == "RI":   ri_total  += m
        elif lot == "RNI": rni_total += m
        elif lot == "MR":  mr_total  += m

    prov_total = ri_total + rni_total + mr_total
    prov_pct   = prov_total / bv_total if bv_total > 0 else 0.0

    _merge_and_style(
        ws, DB_ROW_ALEA_A, DB_COL_B, DB_ROW_ALEA_A, DB_COL_R,
        value=(
            f"  ALÉAS & PROVISIONS  |  "
            f"RI : {ri_total:,.0f} €    "
            f"RNI : {rni_total:,.0f} €    "
            f"MR : {mr_total:,.0f} €    "
            f"Total provisions : {prov_total:,.0f} € "
            f"({prov_pct:.1%} du BV)"
        ).replace(",", " "),
        font=_font("Calibri", 9, bold=False, color=C_BLEU),
        fill=_fill(C_BLEU_CL),
        alignment=_align("left", "center"),
    )


def _draw_footer(ws, params: dict):
    """Pied de page ligne 48."""
    coupure = params["date_coupure"]
    txt = (
        f"Date d'arrêté : {coupure.strftime('%d/%m/%Y')}   |   "
        "Source : C. Achats / DSCP O'Rizon   |   "
        "Généré automatiquement — ne pas modifier manuellement"
    )
    _merge_and_style(
        ws, DB_ROW_FOOTER, DB_COL_B, DB_ROW_FOOTER, DB_COL_R,
        value=txt,
        font=_font("Calibri", 8, italic=True, color=C_TXT_GRIS),
        fill=_fill(C_FOND),
        alignment=_align("center", "center"),
    )


def _setup_page(ws):
    """Configuration page : paysage A3, marges, zone d'impression."""
    from openpyxl.worksheet.page import PageMargins, PrintPageSetup

    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale     = 90
    ws.page_setup.orientation   = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize     = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth    = 1
    ws.page_setup.fitToHeight   = 1
    ws.page_setup.fitToPage     = True

    ws.page_margins = PageMargins(
        left=0.12, right=0.12, top=0.12, bottom=0.12,
        header=0.0, footer=0.0
    )
    ws.print_area = "A1:T48"


def create_or_update_dashboard(wb, ws_ca, params: dict):
    """
    Crée ou met à jour l'onglet 'Tableau de Bord' en première position.
    """
    # Supprimer s'il existe déjà
    if "Tableau de Bord" in wb.sheetnames:
        del wb["Tableau de Bord"]

    ws = wb.create_sheet("Tableau de Bord", 0)

    _setup_page(ws)
    _setup_db_dimensions(ws)
    _draw_title_band(ws)
    _draw_params(ws, params)
    _draw_kpi_cards(ws, params)
    _draw_chart_headers(ws)

    # Zone de données masquées + graphiques
    refs = _build_chart_data_zone(ws, ws_ca, params)
    try:
        _add_charts(ws, refs)
    except Exception as e:
        print(f"  ⚠  Graphiques partiellement créés : {e}", file=sys.stderr)

    _draw_alea_block(ws, ws_ca)
    _draw_footer(ws, params)

    # Fond général gris pâle
    for row in range(1, 50):
        for col in range(1, 21):
            cell = ws.cell(row=row, column=col)
            if cell.fill.fgColor.rgb in ("00000000", "FFFFFFFF", "00FFFFFF"):
                cell.fill = _fill(C_FOND)

    return ws


# ═══════════════════════════════════════════════════════════════════════
# ONGLET HISTORIQUE (Snapshot)
# ═══════════════════════════════════════════════════════════════════════

HIST_HEADERS = [
    "Date snapshot", "BV total", "CPT total", "Écart CPT-BV",
    "Avct financier", "Avct temporel", "RàF total"
]

def ensure_historique_sheet(wb):
    if "Historique" not in wb.sheetnames:
        ws_h = wb.create_sheet("Historique")
        for ci, h in enumerate(HIST_HEADERS, 1):
            cell = ws_h.cell(row=1, column=ci)
            cell.value = h
            cell.font  = _font("Calibri", 10, bold=True, color=C_BLANC)
            cell.fill  = _fill(C_BLEU)
            cell.alignment = _align("center", "center")
        ws_h.column_dimensions["A"].width = 18
        for col in range(2, len(HIST_HEADERS) + 1):
            ws_h.column_dimensions[get_column_letter(col)].width = 18
    return wb["Historique"]


def add_snapshot(wb, ws_ca, params: dict):
    """Ajoute une ligne d'historique horodatée."""
    ws_h = ensure_historique_sheet(wb)
    last = get_last_data_row(ws_ca)

    bv_total  = sum(_num(ws_ca.cell(r, CA_BV).value)
                    for r in range(CA_DATA_ROW1, last+1)
                    if not _is_formula(ws_ca.cell(r, CA_BV).value))
    cpt_total = sum(_num(ws_ca.cell(r, CA_CPT).value)
                    for r in range(CA_DATA_ROW1, last+1)
                    if not _is_formula(ws_ca.cell(r, CA_CPT).value))
    recp_total = sum(_num(ws_ca.cell(r, CA_RECP).value)
                     for r in range(CA_DATA_ROW1, last+1)
                     if not _is_formula(ws_ca.cell(r, CA_RECP).value))
    raf_total = sum(_num(ws_ca.cell(r, CA_RAF_TOT).value)
                    for r in range(CA_DATA_ROW1, last+1)
                    if not _is_formula(ws_ca.cell(r, CA_RAF_TOT).value))

    avct_fin = recp_total / bv_total if bv_total > 0 else 0.0
    coupure  = params["date_coupure"]
    debut    = params["date_debut"]
    fin_p    = params["date_fin"]
    avct_tmp = (
        (coupure - debut).days / (fin_p - debut).days
        if (fin_p - debut).days > 0 else 0.0
    )

    next_row = ws_h.max_row + 1
    row_data = [
        datetime.now().strftime("%d/%m/%Y %H:%M"),
        bv_total, cpt_total, cpt_total - bv_total,
        avct_fin, avct_tmp, raf_total,
    ]
    fmt_list = [
        "@", '# ##0', '# ##0', '# ##0',
        "0,0%", "0,0%", '# ##0',
    ]
    for ci, (v, fmt) in enumerate(zip(row_data, fmt_list), 1):
        cell = ws_h.cell(row=next_row, column=ci)
        cell.value = v
        cell.number_format = fmt
        cell.alignment = _align("center", "center")
        cell.border = _border_all()

    print(f"  ✔  Snapshot ajouté en ligne {next_row} de l'onglet Historique")


# ═══════════════════════════════════════════════════════════════════════
# VÉRIFICATIONS DE COHÉRENCE
# ═══════════════════════════════════════════════════════════════════════

class CheckError(Exception):
    pass

def run_checks(ws_ca) -> Tuple[List[str], List[str]]:
    """
    Retourne (errors, warnings).
    Tolérance arrondi : 1€.
    """
    errors   = []
    warnings = []
    last = get_last_data_row(ws_ca)

    for r in range(CA_DATA_ROW1, last + 1):
        if not is_leaf_row(ws_ca, r):
            continue

        phase   = ws_ca.cell(r, CA_PHASE).value
        lot     = ws_ca.cell(r, CA_LOT).value
        debut_v = ws_ca.cell(r, CA_DEBUT).value
        fin_v   = ws_ca.cell(r, CA_FIN).value
        eng_v   = ws_ca.cell(r, CA_ENG).value
        raf_v   = ws_ca.cell(r, CA_RAF_TOT).value
        cpt_v   = ws_ca.cell(r, CA_CPT).value
        recp_v  = ws_ca.cell(r, CA_RECP).value

        debut  = _as_date(debut_v)
        fin_d  = _as_date(fin_v)
        eng    = _num(eng_v) if not _is_formula(eng_v) else 0.0
        raf    = _num(raf_v) if not _is_formula(raf_v) else 0.0
        cpt    = _num(cpt_v) if not _is_formula(cpt_v) else 0.0
        recp   = _num(recp_v) if not _is_formula(recp_v) else 0.0

        tag = f"Ligne {r} ({phase}/{lot})"

        # Cohérence dates
        if debut is not None and fin_d is not None and fin_d < debut:
            errors.append(f"{tag}: date fin ({fin_d}) < date début ({debut})")

        if debut is None and fin_d is not None:
            warnings.append(f"{tag}: date fin sans date début")

        if cpt > 0 and (debut is None or fin_d is None) and lot not in ALEA_LOTS:
            warnings.append(f"{tag}: CPT>0 mais dates manquantes")

        # Cohérence financière : CPT = Engagé + RàF (≈ Réceptionné + RàF)
        # Note : eng peut être formule, on vérifie cpt ≈ recp + raf
        if cpt > 0 and abs(cpt - (recp + raf)) > 1.0:
            if not _is_formula(recp_v) and not _is_formula(raf_v) and not _is_formula(cpt_v):
                warnings.append(
                    f"{tag}: CPT ({cpt:.0f}) ≠ Réceptionné+RàF "
                    f"({recp + raf:.0f}) — écart {cpt - recp - raf:.0f} €"
                )

        # Somme chronique réelle ≈ engagé
        if eng != 0:
            chron_r_sum = sum(
                _num(ws_ca.cell(r, CR_COL1 + ci).value)
                for ci in range(CR_NB)
                if not _is_formula(ws_ca.cell(r, CR_COL1 + ci).value)
            )
            if abs(chron_r_sum - eng) > 1.0:
                warnings.append(
                    f"{tag}: somme chronique réelle ({chron_r_sum:.0f}) "
                    f"≠ engagé ({eng:.0f})"
                )

        # Somme chronique prévisionnelle ≈ RàF
        if raf != 0:
            chron_p_sum = sum(
                _num(ws_ca.cell(r, CP_COL1 + ci).value)
                for ci in range(CP_NB)
                if not _is_formula(ws_ca.cell(r, CP_COL1 + ci).value)
            )
            if abs(chron_p_sum - raf) > 1.0:
                warnings.append(
                    f"{tag}: somme chronique prév. ({chron_p_sum:.0f}) "
                    f"≠ RàF ({raf:.0f})"
                )

    return errors, warnings


# ═══════════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════════

def parse_args():
    p = argparse.ArgumentParser(
        description="DSCP O'Rizon — outil de mise à jour mensuelle",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Exemples :
  python dscp_update.py DSCP.xlsx
  python dscp_update.py DSCP.xlsx --snapshot
  python dscp_update.py DSCP.xlsx --etalement S
  python dscp_update.py DSCP.xlsx --check
        """
    )
    p.add_argument("xlsx", help="Chemin vers le fichier DSCP_O_RIZON.xlsx")
    p.add_argument("--snapshot",  action="store_true",
                   help="Ajouter une ligne de snapshot dans l'onglet Historique")
    p.add_argument("--etalement", choices=["linear", "S"], default="linear",
                   help="Mode d'étalement : linear (défaut) ou S (sigmoïde)")
    p.add_argument("--check",     action="store_true",
                   help="Diagnostic seul, sans écriture du fichier")
    p.add_argument("--coupure",   default=None,
                   help="Date de coupure YYYY-MM-DD (défaut = aujourd'hui)")
    p.add_argument("--debut",     default=None,
                   help="Date début projet YYYY-MM-DD (défaut = 2025-01-01)")
    p.add_argument("--fin",       default=None,
                   help="Date fin projet YYYY-MM-DD (défaut = 2029-12-31)")
    p.add_argument("--tolerance-bv", type=float, default=DEFAULT_TOLERANCE_BV,
                   help="Tolérance courbe BV en %% (défaut = 5)")
    p.add_argument("--alea-mode", choices=["uniform", "end"], default="uniform",
                   help="Mode provision aléas : uniform (défaut) ou end")
    return p.parse_args()


def main():
    args = parse_args()
    xlsx_path = Path(args.xlsx)

    if not xlsx_path.exists():
        print(f"❌  Fichier introuvable : {xlsx_path}", file=sys.stderr)
        sys.exit(1)

    # ── Paramètres ─────────────────────────────────────────────────────
    params = {
        "date_coupure": (
            date.fromisoformat(args.coupure) if args.coupure
            else DEFAULT_DATE_COUPURE
        ),
        "date_debut": (
            date.fromisoformat(args.debut) if args.debut
            else DEFAULT_DATE_DEBUT
        ),
        "date_fin": (
            date.fromisoformat(args.fin) if args.fin
            else DEFAULT_DATE_FIN
        ),
        "tolerance_bv": args.tolerance_bv / 100,
        "etalement":    args.etalement,
        "alea_mode":    args.alea_mode,
    }

    print(f"\n📂  Ouverture de : {xlsx_path.name}")
    print(f"    Date coupure  : {params['date_coupure'].strftime('%d/%m/%Y')}")
    print(f"    Mode étalement: {params['etalement']}")
    print(f"    Mode aléas    : {params['alea_mode']}")

    # Charger en mode formules (data_only=False)
    wb = load_workbook(str(xlsx_path), data_only=False)

    if "C. Achats" not in wb.sheetnames:
        print("❌  Onglet 'C. Achats' introuvable.", file=sys.stderr)
        sys.exit(1)
    if "DSCP" not in wb.sheetnames:
        print("❌  Onglet 'DSCP' introuvable.", file=sys.stderr)
        sys.exit(1)

    ws_ca = wb["C. Achats"]
    ws_ds = wb["DSCP"]

    # ── Mode CHECK seul ────────────────────────────────────────────────
    if args.check:
        print("\n🔍  Mode diagnostic (lecture seule)")
        errors, warnings = run_checks(ws_ca)
        if errors:
            print(f"\n  ❌  {len(errors)} ERREUR(S) :")
            for e in errors:
                print(f"    • {e}")
        if warnings:
            print(f"\n  ⚠   {len(warnings)} AVERTISSEMENT(S) :")
            for w in warnings:
                print(f"    • {w}")
        if not errors and not warnings:
            print("  ✔  Aucune anomalie détectée.")
        print()
        return

    # ── Corrections d'anomalies ────────────────────────────────────────
    print("\n🔧  Correction des anomalies...")
    corrections = fix_anomalies(ws_ca)
    if corrections:
        for c in corrections:
            print(c)
    else:
        print("  (aucune correction nécessaire)")

    # ── Bloc 2 : Étalement chroniques ─────────────────────────────────
    print(f"\n📅  Bloc 2 — Étalement chroniques (mode={args.etalement})...")
    diags = update_chroniques(
        ws_ca,
        date_coupure=params["date_coupure"],
        date_fin=params["date_fin"],
        mode=params["etalement"],
        alea_mode=params["alea_mode"],
    )
    apply_diag_formatting(ws_ca)
    if diags:
        print(f"  ⚠   {len(diags)} diagnostic(s) :")
        for d in diags:
            print(d)
    else:
        print("  ✔  Chroniques mises à jour sans anomalie.")

    # ── Bloc 3 : Formules DSCP ─────────────────────────────────────────
    print("\n📊  Bloc 3 — Formules DSCP (SUMIFS)...")
    last_ca = get_last_data_row(ws_ca)
    update_dscp_formulas(ws_ds, last_ca)
    print("  ✔  Formules DSCP mises à jour.")

    # ── Bloc 1 : Dashboard ─────────────────────────────────────────────
    print("\n🎨  Bloc 1 — Création du tableau de bord...")
    ensure_historique_sheet(wb)
    create_or_update_dashboard(wb, ws_ca, params)
    print("  ✔  Tableau de Bord créé.")

    # ── Snapshot ───────────────────────────────────────────────────────
    if args.snapshot:
        print("\n📸  Snapshot mensuel...")
        add_snapshot(wb, ws_ca, params)

    # ── Vérifications finales ──────────────────────────────────────────
    print("\n🧪  Vérifications de cohérence...")
    errors, warnings = run_checks(ws_ca)
    all_ok = True

    if errors:
        all_ok = False
        print(f"  ❌  {len(errors)} ERREUR(S) — fichier NON sauvegardé :")
        for e in errors:
            print(f"    • {e}")
        print()
        sys.exit(2)

    if warnings:
        print(f"  ⚠   {len(warnings)} avertissement(s) (non bloquants) :")
        for w in warnings:
            print(f"    • {w}")
    else:
        print("  ✔  Toutes les vérifications passées.")

    # ── Sauvegarde ─────────────────────────────────────────────────────
    out_path = xlsx_path.with_name(
        xlsx_path.stem + "_updated" + xlsx_path.suffix
    )
    wb.save(str(out_path))
    print(f"\n✅  Fichier sauvegardé : {out_path.name}\n")


if __name__ == "__main__":
    main()

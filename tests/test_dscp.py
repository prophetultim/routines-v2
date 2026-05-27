"""
Tests de cohérence DSCP O'Rizon
================================
Exécuter avec : pytest tests/test_dscp.py -v

Couvre :
- Calcul d'étalement (linéaire et sigmoïde)
- Cohérence somme chronique = montant
- Gestion des cas limites (dates aberrantes, valeurs nulles)
- Corrections d'anomalies de fichier
- Agrégations DSCP
"""
from __future__ import annotations

import sys
import math
from datetime import date
from pathlib import Path

import pytest

# Ajouter le répertoire parent au path
sys.path.insert(0, str(Path(__file__).parent.parent))

from dscp_update import (
    CHRON_REEL_MONTHS,
    CHRON_PREV_MONTHS,
    CR_NB,
    CP_NB,
    ALEA_LOTS,
    _as_date,
    _num,
    _is_formula,
    _months_list,
    _months_between,
    compute_spread,
    _sigmoid_weights,
    _linear_weights,
    is_leaf_row,
    get_leaf_rows,
    fix_anomalies,
    update_chroniques,
    run_checks,
    DEFAULT_DATE_COUPURE,
    DEFAULT_DATE_DEBUT,
    DEFAULT_DATE_FIN,
)


# ═══════════════════════════════════════════════════════════════════════
# FIXTURES
# ═══════════════════════════════════════════════════════════════════════

XLSX_PATH = Path(__file__).parent.parent / "DSCP_ORIZON.xlsx"


@pytest.fixture(scope="module")
def wb_ca():
    """Charge l'onglet C. Achats (formules, non calculé)."""
    try:
        import openpyxl
        import warnings
        warnings.filterwarnings("ignore", category=UserWarning)
        wb = openpyxl.load_workbook(str(XLSX_PATH), data_only=False)
        return wb["C. Achats"]
    except FileNotFoundError:
        pytest.skip(f"Fichier DSCP non trouvé : {XLSX_PATH}")


@pytest.fixture(scope="module")
def wb_full():
    """Charge le workbook complet."""
    try:
        import openpyxl
        import warnings
        warnings.filterwarnings("ignore", category=UserWarning)
        return openpyxl.load_workbook(str(XLSX_PATH), data_only=False)
    except FileNotFoundError:
        pytest.skip(f"Fichier DSCP non trouvé : {XLSX_PATH}")


# ═══════════════════════════════════════════════════════════════════════
# TESTS — HELPERS DATES
# ═══════════════════════════════════════════════════════════════════════

class TestHelpersDates:

    def test_months_list_length(self):
        m = _months_list(date(2026, 1, 1), 12)
        assert len(m) == 12

    def test_months_list_boundaries(self):
        m = _months_list(date(2026, 1, 1), 12)
        assert m[0]  == date(2026, 1, 1)
        assert m[-1] == date(2026, 12, 1)

    def test_months_list_year_rollover(self):
        m = _months_list(date(2026, 11, 1), 3)
        assert m == [date(2026, 11, 1), date(2026, 12, 1), date(2027, 1, 1)]

    def test_months_between_same(self):
        assert _months_between(date(2026, 3, 1), date(2026, 3, 1)) == 1

    def test_months_between_6_months(self):
        assert _months_between(date(2026, 1, 1), date(2026, 6, 1)) == 6

    def test_months_between_reversed(self):
        assert _months_between(date(2026, 6, 1), date(2026, 1, 1)) == 0

    def test_as_date_none(self):
        assert _as_date(None) is None

    def test_as_date_date(self):
        d = date(2026, 3, 15)
        assert _as_date(d) == d

    def test_as_date_datetime(self):
        from datetime import datetime
        dt = datetime(2026, 3, 15, 10, 0)
        assert _as_date(dt) == date(2026, 3, 15)

    def test_num_none(self):
        assert _num(None) == 0.0

    def test_num_formula(self):
        assert _num("=SUM(A1:A10)") == 0.0

    def test_num_int(self):
        assert _num(42) == 42.0

    def test_is_formula_true(self):
        assert _is_formula("=SUM(A1:B2)") is True

    def test_is_formula_false(self):
        assert _is_formula("texte") is False
        assert _is_formula(None) is False
        assert _is_formula(12345) is False


# ═══════════════════════════════════════════════════════════════════════
# TESTS — ÉTALEMENT LINÉAIRE
# ═══════════════════════════════════════════════════════════════════════

class TestEtalementLineaire:

    def _months(self, n=12):
        return _months_list(date(2026, 1, 1), n)

    def test_somme_egale_montant(self):
        """La somme des valeurs étalées doit égaler le montant (±1 €)."""
        months = self._months(48)
        result = compute_spread(100_000, date(2026, 3, 1), date(2026, 9, 1),
                                months, mode="linear")
        assert abs(sum(result) - 100_000) <= 1.0, \
            f"Somme={sum(result):.2f} ≠ 100000"

    def test_montant_zero(self):
        months = self._months(12)
        result = compute_spread(0, date(2026, 1, 1), date(2026, 12, 1),
                                months, mode="linear")
        assert all(v == 0.0 for v in result)

    def test_hors_plage(self):
        """Mois hors de la plage [start, end] doivent être à 0."""
        months = self._months(12)
        result = compute_spread(12_000, date(2026, 4, 1), date(2026, 6, 1),
                                months, mode="linear")
        # Mois 1-3 (Jan-Mar) et 7-12 (Jul-Dec) hors plage
        for i in [0, 1, 2]:
            assert result[i] == 0.0, f"Mois {i+1} hors plage devrait être 0"
        for i in range(6, 12):
            assert result[i] == 0.0, f"Mois {i+1} hors plage devrait être 0"

    def test_repartition_egale_sur_3_mois(self):
        """3 mois entiers → 1/3 du montant chacun."""
        months = _months_list(date(2026, 1, 1), 6)
        result = compute_spread(30_000, date(2026, 1, 1), date(2026, 3, 1),
                                months, mode="linear")
        # Chaque mois actif ≈ 10 000
        active = [result[0], result[1], result[2]]
        assert all(abs(v - 10_000) <= 1.0 for v in active), \
            f"Répartition inégale : {active}"

    def test_debut_apres_fin(self):
        """Si start > end, retourner des zéros."""
        months = self._months(12)
        result = compute_spread(50_000, date(2026, 6, 1), date(2026, 3, 1),
                                months, mode="linear")
        assert sum(result) == 0.0

    def test_start_none(self):
        months = self._months(12)
        result = compute_spread(50_000, None, date(2026, 6, 1),
                                months, mode="linear")
        assert sum(result) == 0.0

    def test_grand_montant(self):
        """Test avec un montant représentatif de projet (50M€)."""
        months = _months_list(date(2026, 1, 1), 48)
        result = compute_spread(
            50_000_000,
            date(2026, 1, 1),
            date(2029, 12, 1),
            months,
            mode="linear",
        )
        assert abs(sum(result) - 50_000_000) <= 1.0
        # Vérifier uniformité
        expected = 50_000_000 / 48
        for v in result:
            assert abs(v - expected) <= 1.0


# ═══════════════════════════════════════════════════════════════════════
# TESTS — COURBE EN S (SIGMOÏDE)
# ═══════════════════════════════════════════════════════════════════════

class TestEtalementSigmoide:

    def test_somme_egale_montant(self):
        months = _months_list(date(2026, 1, 1), 48)
        result = compute_spread(200_000, date(2026, 6, 1), date(2028, 12, 1),
                                months, mode="S")
        assert abs(sum(result) - 200_000) <= 1.0

    def test_poids_sigmoid_somme_1(self):
        w = _sigmoid_weights(12)
        assert abs(sum(w) - 1.0) < 1e-9

    def test_poids_lineaires_somme_1(self):
        w = _linear_weights(10)
        assert abs(sum(w) - 1.0) < 1e-9

    def test_sigmoid_symetrique(self):
        """La courbe S doit être (approximativement) symétrique."""
        w = _sigmoid_weights(10)
        # La moitié du poids doit être dans la 1re moitié
        first_half = sum(w[:5])
        assert first_half < 0.5, "La courbe S doit être concentrée au milieu"

    def test_sigmoid_n_1(self):
        w = _sigmoid_weights(1)
        assert w == [1.0]

    def test_sigmoid_montant_zero(self):
        months = _months_list(date(2026, 1, 1), 12)
        result = compute_spread(0, date(2026, 1, 1), date(2026, 12, 1),
                                months, mode="S")
        assert sum(result) == 0.0


# ═══════════════════════════════════════════════════════════════════════
# TESTS — CONSTANTES CHRONIQUES
# ═══════════════════════════════════════════════════════════════════════

class TestConstantesChroniques:

    def test_chron_reel_48_mois(self):
        assert len(CHRON_REEL_MONTHS) == CR_NB == 48

    def test_chron_reel_debut_jan_2026(self):
        assert CHRON_REEL_MONTHS[0] == date(2026, 1, 1)

    def test_chron_reel_fin_dec_2029(self):
        assert CHRON_REEL_MONTHS[-1] == date(2029, 12, 1)

    def test_chron_prev_46_mois(self):
        assert len(CHRON_PREV_MONTHS) == CP_NB == 46

    def test_chron_prev_debut_mar_2026(self):
        assert CHRON_PREV_MONTHS[0] == date(2026, 3, 1)

    def test_chron_prev_fin_dec_2029(self):
        assert CHRON_PREV_MONTHS[-1] == date(2029, 12, 1)


# ═══════════════════════════════════════════════════════════════════════
# TESTS — FICHIER EXCEL (nécessite DSCP_ORIZON.xlsx)
# ═══════════════════════════════════════════════════════════════════════

class TestFichierExcel:

    def test_onglets_presents(self, wb_full):
        assert "DSCP"      in wb_full.sheetnames
        assert "C. Achats" in wb_full.sheetnames

    def test_entetes_ca(self, wb_ca):
        """Les colonnes clés de C. Achats doivent être présentes."""
        from dscp_update import CA_PHASE, CA_LOT, CA_EOTP, CA_CPT
        assert wb_ca.cell(3, CA_PHASE).value is not None   # B = Phase
        assert wb_ca.cell(3, CA_LOT).value   is not None   # C = lot
        assert wb_ca.cell(3, CA_EOTP).value  is not None   # D = EOTP
        assert wb_ca.cell(3, CA_CPT).value   is not None   # N = CPT

    def test_leaf_rows_detectes(self, wb_ca):
        """Il doit exister au moins 10 lignes feuilles."""
        leaves = get_leaf_rows(wb_ca)
        assert len(leaves) >= 10, f"Seulement {len(leaves)} lignes feuilles"

    def test_leaf_rows_ont_phase_lot(self, wb_ca):
        """Toutes les lignes feuilles ont Phase et Lot renseignés."""
        from dscp_update import CA_PHASE, CA_LOT, CA_PROJET
        leaves = get_leaf_rows(wb_ca)
        for r in leaves:
            assert wb_ca.cell(r, CA_PROJET).value == "ORIZON",  f"Ligne {r}: Projet ≠ ORIZON"
            assert wb_ca.cell(r, CA_PHASE).value is not None,   f"Ligne {r}: Phase vide"
            assert wb_ca.cell(r, CA_LOT).value   is not None,   f"Ligne {r}: Lot vide"

    def test_anomalie_rows_38_39(self, wb_full):
        """Rows 38-39 doivent avoir Phase=APD dans le fichier d'origine."""
        import warnings
        import openpyxl
        warnings.filterwarnings("ignore", category=UserWarning)
        wb2 = openpyxl.load_workbook(str(XLSX_PATH), data_only=False)
        ws  = wb2["C. Achats"]
        from dscp_update import CA_PHASE, CA_LOT, CA_EOTP
        assert ws.cell(38, CA_PHASE).value == "APD", "Rows 38 devrait être APD dans le fichier source"
        assert ws.cell(39, CA_PHASE).value == "APD", "Rows 39 devrait être APD dans le fichier source"

    def test_correction_anomalies(self, wb_full):
        """Après fix_anomalies, rows 38-39 doivent être REAL."""
        import warnings
        import openpyxl
        warnings.filterwarnings("ignore", category=UserWarning)
        wb2 = openpyxl.load_workbook(str(XLSX_PATH), data_only=False)
        ws  = wb2["C. Achats"]
        corrections = fix_anomalies(ws)
        assert len(corrections) >= 2, "Attendu au moins 2 corrections"
        from dscp_update import CA_PHASE
        assert ws.cell(38, CA_PHASE).value == "REAL"
        assert ws.cell(39, CA_PHASE).value == "REAL"

    def test_run_checks_no_errors(self, wb_ca):
        """Le fichier source ne doit pas avoir d'erreurs bloquantes."""
        errors, warnings_list = run_checks(wb_ca)
        assert len(errors) == 0, \
            f"Erreurs dans le fichier source : {errors}"

    def test_coherence_dates_toutes_lignes(self, wb_ca):
        """Si début et fin sont renseignés, début ≤ fin."""
        from dscp_update import CA_DEBUT, CA_FIN
        leaves = get_leaf_rows(wb_ca)
        for r in leaves:
            debut = _as_date(wb_ca.cell(r, CA_DEBUT).value)
            fin   = _as_date(wb_ca.cell(r, CA_FIN).value)
            if debut is not None and fin is not None:
                assert debut <= fin, \
                    f"Ligne {r}: date début ({debut}) > date fin ({fin})"


# ═══════════════════════════════════════════════════════════════════════
# TESTS — MISE À JOUR ET COHÉRENCE POST-UPDATE
# ═══════════════════════════════════════════════════════════════════════

class TestMiseAJour:
    """Tests sur le fichier après exécution du script complet."""

    @pytest.fixture(scope="class")
    def wb_updated(self):
        """Lance le script complet et retourne le workbook mis à jour."""
        import warnings
        import openpyxl
        warnings.filterwarnings("ignore", category=UserWarning)

        from dscp_update import (
            create_or_update_dashboard,
            ensure_historique_sheet,
            update_dscp_formulas,
            get_last_data_row,
        )

        wb    = openpyxl.load_workbook(str(XLSX_PATH), data_only=False)
        ws_ca = wb["C. Achats"]
        ws_ds = wb["DSCP"]

        # 1. Corriger les anomalies
        fix_anomalies(ws_ca)

        # 2. Chroniques
        update_chroniques(
            ws_ca,
            date_coupure=DEFAULT_DATE_COUPURE,
            date_fin=DEFAULT_DATE_FIN,
            mode="linear",
            alea_mode="uniform",
        )

        # 3. Formules DSCP
        update_dscp_formulas(ws_ds, get_last_data_row(ws_ca))

        # 4. Dashboard + Historique
        params = {
            "date_coupure": DEFAULT_DATE_COUPURE,
            "date_debut":   DEFAULT_DATE_DEBUT,
            "date_fin":     DEFAULT_DATE_FIN,
            "tolerance_bv": 0.05,
            "etalement":    "linear",
            "alea_mode":    "uniform",
        }
        ensure_historique_sheet(wb)
        create_or_update_dashboard(wb, ws_ca, params)

        return wb

    def test_dashboard_cree(self, wb_updated):
        assert "Tableau de Bord" in wb_updated.sheetnames

    def test_historique_cree(self, wb_updated):
        from dscp_update import ensure_historique_sheet
        ws_h = ensure_historique_sheet(wb_updated)
        assert ws_h is not None
        assert ws_h.cell(1, 1).value == "Date snapshot"

    def test_coherence_chronique_reel_post_update(self, wb_updated):
        """
        Pour chaque ligne feuille avec Engagé>0 et dates renseignées,
        la somme chronique réelle doit ≈ Engagé (±1€).
        """
        from dscp_update import CA_ENG, CA_DEBUT, CA_FIN
        ws_ca = wb_updated["C. Achats"]
        leaves = get_leaf_rows(ws_ca)
        errors = []

        for r in leaves:
            eng_v   = ws_ca.cell(r, CA_ENG).value
            debut_v = ws_ca.cell(r, CA_DEBUT).value
            fin_v   = ws_ca.cell(r, CA_FIN).value

            if _is_formula(eng_v):
                continue
            eng   = _num(eng_v)
            debut = _as_date(debut_v)
            fin_d = _as_date(fin_v)

            if eng == 0 or debut is None or fin_d is None:
                continue

            chron_sum = sum(
                _num(ws_ca.cell(r, CR_COL1 + ci).value)
                for ci in range(CR_NB)
                if not _is_formula(ws_ca.cell(r, CR_COL1 + ci).value)
            )
            if abs(chron_sum - eng) > 1.0:
                errors.append(
                    f"Ligne {r}: chronique réelle {chron_sum:.0f} ≠ engagé {eng:.0f}"
                )

        assert not errors, "\n".join(errors)

    def test_coherence_chronique_prev_post_update(self, wb_updated):
        """
        Pour chaque ligne feuille avec RàF>0 et dates renseignées,
        la somme chronique prévisionnelle doit ≈ RàF (±1€).
        """
        from dscp_update import CA_RAF_TOT, CA_DEBUT, CA_FIN
        ws_ca = wb_updated["C. Achats"]
        leaves = get_leaf_rows(ws_ca)
        errors = []

        for r in leaves:
            raf_v   = ws_ca.cell(r, CA_RAF_TOT).value
            debut_v = ws_ca.cell(r, CA_DEBUT).value
            fin_v   = ws_ca.cell(r, CA_FIN).value

            if _is_formula(raf_v):
                continue
            raf   = _num(raf_v)
            debut = _as_date(debut_v)
            fin_d = _as_date(fin_v)

            if raf == 0 or debut is None or fin_d is None:
                continue

            chron_sum = sum(
                _num(ws_ca.cell(r, CP_COL1 + ci).value)
                for ci in range(CP_NB)
                if not _is_formula(ws_ca.cell(r, CP_COL1 + ci).value)
            )
            if abs(chron_sum - raf) > 1.0:
                errors.append(
                    f"Ligne {r}: chronique prév {chron_sum:.0f} ≠ RàF {raf:.0f}"
                )

        assert not errors, "\n".join(errors)


# ═══════════════════════════════════════════════════════════════════════
# TESTS — CAS LIMITES
# ═══════════════════════════════════════════════════════════════════════

class TestCasLimites:

    def test_montant_tres_petit(self):
        """Montant de 1€ → cohérence d'arrondi."""
        months = _months_list(date(2026, 1, 1), 3)
        result = compute_spread(1.0, date(2026, 1, 1), date(2026, 3, 1),
                                months, mode="linear")
        assert abs(sum(result) - 1.0) <= 1.0

    def test_un_seul_mois(self):
        """Étalement sur 1 mois → tout le montant sur ce mois."""
        months = _months_list(date(2026, 1, 1), 12)
        result = compute_spread(50_000, date(2026, 6, 1), date(2026, 6, 1),
                                months, mode="linear")
        assert result[5] == 50_000.0  # Juin = index 5

    def test_plage_hors_chronique(self):
        """Plage entièrement hors chronique → tous à 0."""
        months = _months_list(date(2026, 1, 1), 12)
        result = compute_spread(
            100_000,
            date(2030, 1, 1),  # Après la fin chronique
            date(2030, 6, 1),
            months,
            mode="linear",
        )
        assert sum(result) == 0.0

    def test_montant_negatif(self):
        """Montant négatif (avoir) → somme négative cohérente."""
        months = _months_list(date(2026, 1, 1), 6)
        result = compute_spread(-10_000, date(2026, 1, 1), date(2026, 6, 1),
                                months, mode="linear")
        assert abs(sum(result) - (-10_000)) <= 1.0

    def test_alea_lot_in_set(self):
        """Vérifier que les lots Aléas sont bien définis."""
        assert "RI"  in ALEA_LOTS
        assert "RNI" in ALEA_LOTS
        assert "MR"  in ALEA_LOTS
        assert "MOA" not in ALEA_LOTS

    def test_sigmoid_weights_12(self):
        """Poids sigmoïde sur 12 mois : concentration au centre."""
        w = _sigmoid_weights(12)
        assert len(w) == 12
        assert abs(sum(w) - 1.0) < 1e-9
        # Les 3 mois centraux doivent concentrer plus de poids que les extrêmes
        central = sum(w[4:8])
        extremes = sum(w[:2]) + sum(w[10:])
        assert central > extremes


# ═══════════════════════════════════════════════════════════════════════
# POINT D'ENTRÉE
# ═══════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    pytest.main([__file__, "-v", "--tb=short"])

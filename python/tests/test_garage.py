"""Tests unitaires et de scénarios (python -m unittest, depuis python/)."""

import sys
import unittest
from datetime import datetime
from pathlib import Path

DOSSIER_PYTHON = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(DOSSIER_PYTHON))

from garage.analyseur import AnalyseurAtelier  # noqa: E402
from garage.calendrier import CalendrierAtelier  # noqa: E402
from garage.chargeur import ChargeurDonnees  # noqa: E402
from garage.configuration import Configuration  # noqa: E402
from garage.regles import RegleDelai  # noqa: E402

RACINE = DOSSIER_PYTHON.parent
CONFIG = RACINE / "config" / "config.json"
SCENARIOS = RACINE / "donnees" / "tests"


def date(texte):
    """Raccourci : 'AAAA-MM-JJ HH:MM' -> datetime."""
    return datetime.strptime(texte, "%Y-%m-%d %H:%M")


def analyser(scenario, methode="bareme"):
    """Charge et analyse un scénario à la date de référence des jeux de test
    (15/12/2026 10:00) ; retourne (analyseur, chargeur)."""
    config = Configuration(CONFIG)
    config.donnees["date_reference"] = "2026-12-15 10:00"
    config.donnees["regles"]["methode_prevision"] = methode
    calendrier = CalendrierAtelier(config.section("calendrier"))
    chargeur = ChargeurDonnees(config, SCENARIOS / scenario)
    regle = RegleDelai(config, calendrier)
    analyseur = AnalyseurAtelier(config, regle, chargeur.charger(),
                                 config.maintenant())
    analyseur.analyser()
    return analyseur, chargeur


class TestCalendrier(unittest.TestCase):
    """Calcul des heures d'ouverture (lun-ven, 8h-12h / 13h30-18h)."""

    def setUp(self):
        """Calendrier lu dans config.json."""
        self.calendrier = CalendrierAtelier(
            Configuration(CONFIG).section("calendrier"))

    def test_pause_midi_non_comptee(self):
        """11h -> 14h30 = 1 h le matin + 1 h l'après-midi."""
        duree = self.calendrier.heures_ouvrees_entre(
            date("2026-12-15 11:00"), date("2026-12-15 14:30"))
        self.assertEqual(duree, 2.0)

    def test_week_end_non_compte(self):
        """Vendredi 17h -> lundi 9h = 2 h."""
        duree = self.calendrier.heures_ouvrees_entre(
            date("2026-12-11 17:00"), date("2026-12-14 09:00"))
        self.assertEqual(duree, 2.0)

    def test_ajout_passe_au_lendemain(self):
        """Mardi 17h + 3 h -> mercredi 10h."""
        fin = self.calendrier.ajouter_heures_ouvrees(
            date("2026-12-15 17:00"), 3)
        self.assertEqual(fin, date("2026-12-16 10:00"))

    def test_fin_avant_debut(self):
        """Durée nulle si les dates sont inversées."""
        self.assertEqual(self.calendrier.heures_ouvrees_entre(
            date("2026-12-15 12:00"), date("2026-12-15 10:00")), 0.0)


class TestRegles(unittest.TestCase):
    """Seuils de dérive et statuts de délai."""

    def setUp(self):
        """Règle issue de config.json (tolérance 15 %, critique 50 %)."""
        config = Configuration(CONFIG)
        self.regle = RegleDelai(
            config, CalendrierAtelier(config.section("calendrier")))

    def test_statut_ecart_limites(self):
        """Bornes incluses : 15 % = OK, 50 % = DERIVE, au-delà = CRITIQUE."""
        self.assertEqual(self.regle.statut_ecart(1.15, 1.0), "OK")
        self.assertEqual(self.regle.statut_ecart(1.16, 1.0), "DERIVE")
        self.assertEqual(self.regle.statut_ecart(1.5, 1.0), "DERIVE")
        self.assertEqual(self.regle.statut_ecart(1.51, 1.0), "CRITIQUE")

    def test_ecart_sans_theorique(self):
        """Pas de division par zéro quand le temps théorique vaut 0."""
        self.assertEqual(self.regle.ecart_relatif(2.0, 0), 0.0)

    def test_etapes_requises_vidange(self):
        """Une vidange ne passe ni par diagnostic ni par attente pièces."""
        self.assertEqual(self.regle.etapes_requises("VIDANGE"),
                         ["RECEPTION", "REPARATION", "CONTROLE",
                          "FACTURATION"])


class TestScenarios(unittest.TestCase):
    """Vérifie les résultats attendus sur les jeux de test."""

    def test_nominal_sans_probleme(self):
        """Scénario nominal : 100 % à temps, aucune anomalie ni goulot."""
        analyseur, chargeur = analyser("scenario_nominal")
        kpi = analyseur.kpi()
        self.assertEqual(kpi["taux_respect"], 100.0)
        self.assertEqual(kpi["goulot"], (None, 0))
        self.assertEqual(analyseur.toutes_anomalies(chargeur.anomalies), [])

    def test_demo_goulot_et_retard(self):
        """Scénario démo : goulot = attente pièces, OR-2026-0007 en retard."""
        analyseur, _ = analyser("scenario_demo")
        self.assertEqual(analyseur.kpi()["goulot"][0], "ATTENTE_PIECES")
        statuts = {r.ordre.num_or: r.statut_delai for r in analyseur.resultats}
        self.assertEqual(statuts["OR-2026-0007"], "EN_RETARD")
        self.assertEqual(statuts["OR-2026-0009"], "A_RISQUE")
        self.assertEqual(analyseur.priorites()[0].ordre.num_or,
                         "OR-2026-0007")

    def test_chiffre_affaires(self):
        """Le CA est la somme des factures TTC ; les OR non facturés
        ne comptent pas."""
        analyseur, _ = analyser("scenario_demo")
        factures = [r.ordre.montant_ttc for r in analyseur.resultats
                    if r.ordre.est_facture()]
        kpi = analyseur.kpi()
        self.assertEqual(kpi["nb_factures"], len(factures))
        self.assertAlmostEqual(kpi["ca"], sum(factures), places=2)

    def test_ca_par_jour(self):
        """La somme du CA par jour est égale au CA total facturé."""
        analyseur, _ = analyser("scenario_demo")
        total = sum(montant for _, montant in analyseur.ca_par_jour())
        self.assertAlmostEqual(total, analyseur.kpi()["ca"], places=2)

    def test_prevision_coefficient(self):
        """Avec la méthode coefficient_reel, la réparation (plus lente que
        le barème dans l'historique) reçoit un coefficient > 1 et la fin
        prévue d'un véhicule en réparation recule."""
        bareme, _ = analyser("scenario_demo", "bareme")
        corrige, _ = analyser("scenario_demo", "coefficient_reel")
        self.assertGreater(corrige.coefficients["REPARATION"]["coef"], 1)
        fins = {r.ordre.num_or: r.fin_prevue for r in bareme.resultats}
        voiture = next(r for r in corrige.resultats
                       if r.ordre.num_or == "OR-2026-0013")
        self.assertGreater(voiture.fin_prevue, fins["OR-2026-0013"])

    def test_charge_hors_attente(self):
        """L'attente de pièces n'est comptée dans la charge de personne."""
        analyseur, _ = analyser("scenario_demo")
        total = sum(h for h, _ in analyseur.charge_mecaniciens().values())
        self.assertLess(total, 40)

    def test_montant_virgule(self):
        """Un montant écrit avec une virgule décimale est bien lu."""
        self.assertEqual(ChargeurDonnees._montant("123,45"), 123.45)
        self.assertIsNone(ChargeurDonnees._montant(""))

    def test_anomalies_detectees(self):
        """Scénario anomalies : chaque cas limite est signalé."""
        analyseur, chargeur = analyser("scenario_anomalies")
        anomalies = analyseur.toutes_anomalies(chargeur.anomalies)
        codes = {a.code for a in anomalies}
        attendus = {"ETAPE_SAUTEE", "SANS_CONTROLE", "SANS_FACTURATION",
                    "DATES_INCOHERENTES", "INTERVENTION_INCONNUE",
                    "ETAPE_INCONNUE", "OR_INCONNU"}
        self.assertEqual(codes, attendus)


if __name__ == "__main__":
    unittest.main()

"""Point d'entrée : lit les données Excel/VBA, analyse et génère les pages.

Utilisation (depuis le dossier python/) :
    python main.py                       données de donnees/echange/
    python main.py --donnees ../donnees/tests/scenario_anomalies
    python main.py --ouvrir              ouvre les pages dans le navigateur
"""

import argparse
import sys
import webbrowser
from pathlib import Path

from garage.analyseur import AnalyseurAtelier
from garage.calendrier import CalendrierAtelier
from garage.chargeur import ChargeurDonnees
from garage.configuration import Configuration
from garage.generateur_html import GenerateurHtml
from garage.regles import RegleDelai

CONFIG_PAR_DEFAUT = Path(__file__).resolve().parent.parent / "config" / \
    "config.json"


def lire_arguments():
    """Lit les options de la ligne de commande."""
    parseur = argparse.ArgumentParser(description="Suivi atelier garage")
    parseur.add_argument("--config", default=str(CONFIG_PAR_DEFAUT),
                         help="chemin de config.json")
    parseur.add_argument("--donnees", default=None,
                         help="dossier des CSV (sinon celui de config.json)")
    parseur.add_argument("--ouvrir", action="store_true",
                         help="ouvrir les pages dans le navigateur")
    return parseur.parse_args()


def executer(arguments):
    """Enchaîne chargement, analyse et génération ; retourne les pages."""
    config = Configuration(arguments.config)
    calendrier = CalendrierAtelier(config.section("calendrier"))
    dossier = config.dossier_donnees(arguments.donnees)
    chargeur = ChargeurDonnees(config, dossier)
    ordres = chargeur.charger()
    regle = RegleDelai(config, calendrier)
    analyseur = AnalyseurAtelier(config, regle, ordres, config.maintenant())
    analyseur.analyser()
    contexte = {"sources": chargeur.fichiers_source(),
                "anomalies": analyseur.toutes_anomalies(chargeur.anomalies)}
    pages = GenerateurHtml(config, analyseur, contexte).ecrire()
    afficher_resume(analyseur, contexte["anomalies"], pages)
    return pages


def afficher_resume(analyseur, anomalies, pages):
    """Affiche un résumé dans la console."""
    kpi = analyseur.kpi()
    print(f"OR analysés          : {len(analyseur.resultats)}")
    print(f"Véhicules présents   : {kpi['nb_presents']} "
          f"(retard : {kpi['nb_retard']}, à risque : {kpi['nb_risque']})")
    print(f"Respect des délais   : {kpi['taux_respect']} %")
    print(f"Étape goulot         : {kpi['goulot'][0]}")
    print(f"Anomalies            : {len(anomalies)}")
    for page in pages:
        print(f"Page générée         : {page}")


def main():
    """Programme principal (code retour 1 si un fichier est introuvable)."""
    arguments = lire_arguments()
    try:
        pages = executer(arguments)
    except FileNotFoundError as erreur:
        print(f"Fichier introuvable : {erreur.filename}")
        return 1
    if arguments.ouvrir:
        for page in pages:
            webbrowser.open(page.as_uri())
    return 0


if __name__ == "__main__":
    sys.exit(main())

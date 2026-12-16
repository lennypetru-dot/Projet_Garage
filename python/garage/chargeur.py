"""Lecture des fichiers d'échange produits par VBA (ordres, mouvements)."""

import csv
from datetime import datetime

from garage.modeles import Anomalie, Mouvement, OrdreReparation


class ChargeurDonnees:
    """Lit les CSV, crée les objets métier et signale les lignes invalides."""

    def __init__(self, configuration, dossier_donnees):
        """dossier_donnees : dossier contenant les deux fichiers d'échange."""
        self.config = configuration
        self.dossier = dossier_donnees
        self.anomalies = []
        self.ordres = {}

    def charger(self):
        """Charge les OR puis les mouvements ; retourne le dict des OR."""
        chemins = self.config.section("chemins")
        for ligne in self._lire_csv(chemins["fichier_ordres"]):
            self._ajouter_ordre(ligne)
        for ligne in self._lire_csv(chemins["fichier_mouvements"]):
            self._ajouter_mouvement(ligne)
        return self.ordres

    def fichiers_source(self):
        """Chemins des deux fichiers lus (affichés dans les pages HTML)."""
        chemins = self.config.section("chemins")
        return [str(self.dossier / chemins["fichier_ordres"]),
                str(self.dossier / chemins["fichier_mouvements"])]

    def _lire_csv(self, nom_fichier):
        """Retourne les lignes d'un CSV sous forme de dictionnaires.

        Les encodages de config.json sont essayés dans l'ordre.
        """
        parametres = self.config.section("csv")
        for encodage in parametres["encodages"]:
            try:
                return self._lire_csv_encodage(nom_fichier, encodage)
            except UnicodeDecodeError:
                continue
        raise ValueError(f"Encodage non reconnu : {nom_fichier}")

    def _lire_csv_encodage(self, nom_fichier, encodage):
        """Lit un CSV avec un encodage donné (lignes vides ignorées)."""
        separateur = self.config.section("csv")["separateur"]
        with open(self.dossier / nom_fichier, encoding=encodage,
                  newline="") as fichier:
            lecteur = csv.DictReader(fichier, delimiter=separateur)
            return [ligne for ligne in lecteur if any(ligne.values())]

    def _date(self, texte):
        """Convertit un texte en date ; None si vide ou invalide."""
        texte = (texte or "").strip()
        if not texte:
            return None
        try:
            return datetime.strptime(texte, self.config.format_date())
        except ValueError:
            return None

    @staticmethod
    def _montant(texte):
        """Convertit un montant ('123.45' ou '123,45') ; None si vide."""
        texte = (texte or "").strip().replace(",", ".")
        if not texte:
            return None
        try:
            return float(texte)
        except ValueError:
            return None

    def _signaler(self, code, num_or, detail):
        """Mémorise une anomalie de chargement."""
        self.anomalies.append(Anomalie(code, num_or, detail))

    def _ajouter_ordre(self, ligne):
        """Crée un OR à partir d'une ligne de ordres.csv (si valide)."""
        num_or = ligne["num_or"].strip()
        entree = self._date(ligne["date_entree"])
        promise = self._date(ligne["date_promise"])
        code = ligne["code_intervention"].strip()
        if entree is None or promise is None or promise < entree:
            self._signaler("DATES_INCOHERENTES", num_or,
                           "date d'entrée/promise invalide ou inversée")
            return
        if code not in self.config.section("bareme_heures"):
            self._signaler("INTERVENTION_INCONNUE", num_or, code)
            return
        vehicule = {cle: ligne[cle].strip() for cle in
                    ("immatriculation", "marque", "modele", "client")}
        ordre = OrdreReparation(num_or, vehicule, code, (entree, promise))
        ordre.definir_montants(self._montant(ligne.get("prix_estime_ttc")),
                               self._montant(ligne.get("montant_ttc")))
        self.ordres[num_or] = ordre

    def _ajouter_mouvement(self, ligne):
        """Rattache une ligne de mouvements.csv à son OR (après contrôles)."""
        num_or = ligne["num_or"].strip()
        etape = ligne["etape"].strip()
        debut, fin = self._date(ligne["debut"]), self._date(ligne["fin"])
        if num_or not in self.ordres:
            self._signaler("OR_INCONNU", num_or, f"mouvement {ligne['id']}")
        elif etape not in self.config.codes_etapes():
            self._signaler("ETAPE_INCONNUE", num_or, etape)
        elif debut is None or (fin is not None and fin < debut):
            self._signaler("DATES_INCOHERENTES", num_or,
                           f"mouvement {ligne['id']} : début/fin")
        else:
            mouvement = Mouvement(ligne["id"], num_or, etape, debut, fin)
            mouvement.mecanicien = ligne.get("mecanicien", "").strip()
            mouvement.commentaire = ligne.get("commentaire", "").strip()
            self.ordres[num_or].ajouter_mouvement(mouvement)

"""Lecture et accès au fichier de configuration config.json."""

import json
from datetime import datetime
from pathlib import Path


class Configuration:
    """Donne accès aux paramètres de config.json (aucune valeur en dur)."""

    def __init__(self, chemin_config):
        """Charge le fichier JSON et mémorise son dossier."""
        self.chemin = Path(chemin_config).resolve()
        self.dossier = self.chemin.parent
        # utf-8-sig : accepte aussi un fichier réécrit par VBA (avec BOM)
        with open(self.chemin, encoding="utf-8-sig") as fichier:
            self.donnees = json.load(fichier)

    def section(self, nom):
        """Retourne une section complète du fichier (dictionnaire ou liste)."""
        return self.donnees[nom]

    def chemin_relatif(self, cle):
        """Transforme un chemin de la section 'chemins' en chemin absolu."""
        return (self.dossier / self.donnees["chemins"][cle]).resolve()

    def dossier_donnees(self, dossier_force=None):
        """Dossier des fichiers d'échange (option : dossier d'un scénario)."""
        if dossier_force:
            return Path(dossier_force).resolve()
        return self.chemin_relatif("dossier_donnees")

    def format_date(self):
        """Format des dates dans les fichiers CSV."""
        return self.donnees["csv"]["format_date"]

    def maintenant(self):
        """Date de référence des calculs : fixée dans config.json ou réelle."""
        texte = self.donnees.get("date_reference")
        if not texte:
            return datetime.now().replace(second=0, microsecond=0)
        return datetime.strptime(texte, self.format_date())

    def codes_etapes(self):
        """Liste ordonnée des codes d'étapes."""
        return [etape["code"] for etape in self.donnees["etapes"]]

    def libelle_etape(self, code):
        """Libellé affiché d'une étape ('-' si aucune étape)."""
        if code is None:
            return "-"
        for etape in self.donnees["etapes"]:
            if etape["code"] == code:
                return etape["libelle"]
        return code

    def libelle(self, cle):
        """Libellé d'interface (titres, colonnes, liens...)."""
        return self.donnees["libelles"].get(cle, cle)

    def regle(self, cle):
        """Valeur d'une règle métier (seuils, tolérances...)."""
        return self.donnees["regles"][cle]

"""Calcul des durées en heures d'ouverture de l'atelier."""

from datetime import datetime, time, timedelta


class CalendrierAtelier:
    """Connaît les jours et horaires d'ouverture et calcule les durées."""

    def __init__(self, parametres):
        """Lit la section 'calendrier' de config.json."""
        self.jours_ouvres = set(parametres["jours_ouvres"])
        self.plages = [
            (self._lire_heure(debut), self._lire_heure(fin))
            for debut, fin in parametres["plages_horaires"]
        ]
        self.jours_max = parametres["jours_max_recherche"]

    @staticmethod
    def _lire_heure(texte):
        """Convertit 'HH:MM' en objet time."""
        heures, minutes = texte.split(":")
        return time(int(heures), int(minutes))

    def _plages_du_jour(self, jour):
        """Plages d'ouverture (datetime début, datetime fin) d'une date."""
        if jour.weekday() not in self.jours_ouvres:
            return []
        return [
            (datetime.combine(jour, debut), datetime.combine(jour, fin))
            for debut, fin in self.plages
        ]

    def heures_ouvrees_entre(self, debut, fin):
        """Heures d'ouverture entre deux instants (0 si fin <= début)."""
        if fin <= debut:
            return 0.0
        total = 0.0
        jour = debut.date()
        while jour <= fin.date():
            for plage_debut, plage_fin in self._plages_du_jour(jour):
                recouvrement_debut = max(plage_debut, debut)
                recouvrement_fin = min(plage_fin, fin)
                if recouvrement_fin > recouvrement_debut:
                    ecart = recouvrement_fin - recouvrement_debut
                    total += ecart.total_seconds() / 3600
            jour += timedelta(days=1)
        return round(total, 2)

    def ajouter_heures_ouvrees(self, debut, heures):
        """Instant atteint après 'heures' heures d'ouverture depuis 'debut'."""
        reste = heures
        jour = debut.date()
        for _ in range(self.jours_max):
            for plage_debut, plage_fin in self._plages_du_jour(jour):
                depart = max(plage_debut, debut)
                if depart >= plage_fin:
                    continue
                disponible = (plage_fin - depart).total_seconds() / 3600
                if reste <= disponible:
                    return depart + timedelta(hours=reste)
                reste -= disponible
            jour += timedelta(days=1)
        raise ValueError("Calendrier : aucune plage d'ouverture trouvée")

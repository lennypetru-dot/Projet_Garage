"""Objets métier : ordre de réparation, mouvement d'étape, anomalie."""


class Anomalie:
    """Anomalie détectée (cas limite) sur un OR ou sur une ligne de fichier."""

    def __init__(self, code, num_or, detail):
        """code : clé de la section 'anomalies' de config.json."""
        self.code = code
        self.num_or = num_or
        self.detail = detail


class Mouvement:
    """Passage d'un véhicule dans une étape de l'atelier."""

    def __init__(self, identifiant, num_or, etape, debut, fin=None):
        """fin = None si le véhicule est encore dans l'étape."""
        self.identifiant = identifiant
        self.num_or = num_or
        self.etape = etape
        self.debut = debut
        self.fin = fin
        self.mecanicien = ""
        self.commentaire = ""

    def est_en_cours(self):
        """Vrai si le véhicule n'est pas encore sorti de cette étape."""
        return self.fin is None

    def duree_h(self, calendrier, maintenant):
        """Durée en heures d'ouverture (jusqu'à maintenant si en cours)."""
        fin = maintenant if self.est_en_cours() else self.fin
        return calendrier.heures_ouvrees_entre(self.debut, fin)


class OrdreReparation:
    """Ordre de réparation (OR) : un véhicule confié au garage."""

    def __init__(self, num_or, vehicule, code_intervention, dates):
        """vehicule : dict immatriculation/marque/modele/client ;
        dates : tuple (date d'entrée, date de restitution promise)."""
        self.num_or = num_or
        self.immatriculation = vehicule["immatriculation"]
        self.marque = vehicule["marque"]
        self.modele = vehicule["modele"]
        self.client = vehicule["client"]
        self.code_intervention = code_intervention
        self.date_entree, self.date_promise = dates
        self.mouvements = []
        self.prix_estime = None
        self.montant_ttc = None

    def definir_montants(self, prix_estime, montant_ttc):
        """Montants TTC calculés par Excel/VBA (None si absent)."""
        self.prix_estime = prix_estime
        self.montant_ttc = montant_ttc

    def est_facture(self):
        """Vrai si une facture a été établie pour cet OR."""
        return self.montant_ttc is not None

    def ajouter_mouvement(self, mouvement):
        """Ajoute un mouvement et garde la liste triée par date de début."""
        self.mouvements.append(mouvement)
        self.mouvements.sort(key=lambda m: m.debut)

    def dernier_mouvement(self):
        """Mouvement le plus récent (None si aucun)."""
        return self.mouvements[-1] if self.mouvements else None

    def etape_actuelle(self):
        """Code de l'étape où se trouve le véhicule."""
        dernier = self.dernier_mouvement()
        return dernier.etape if dernier else None

    def est_restitue(self, etape_finale):
        """Vrai si le véhicule a été rendu au client."""
        return self.etape_actuelle() == etape_finale

    def date_sortie(self, etape_finale):
        """Date de restitution (None si le véhicule est encore là)."""
        if not self.est_restitue(etape_finale):
            return None
        return self.dernier_mouvement().debut

    def etapes_visitees(self):
        """Ensemble des codes d'étapes par lesquelles le véhicule est passé."""
        return {mouvement.etape for mouvement in self.mouvements}

    def nom_vehicule(self):
        """Texte court : marque + modèle."""
        return f"{self.marque} {self.modele}"

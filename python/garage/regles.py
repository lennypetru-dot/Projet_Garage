"""Règles métier : temps théoriques, écarts, fin prévue, marge, anomalies."""

from garage.modeles import Anomalie


class RegleDelai:
    """Applique les règles de config.json à un ordre de réparation."""

    def __init__(self, configuration, calendrier):
        """Reçoit la Configuration et le CalendrierAtelier."""
        self.config = configuration
        self.calendrier = calendrier
        self.bareme = configuration.section("bareme_heures")
        self.ordre_etapes = configuration.codes_etapes()
        self.finale = configuration.section("etape_finale")
        self.coefficients = {}

    def definir_coefficients(self, coefficients):
        """Coefficients de prévision par étape : {étape: {"coef", "n"}}."""
        self.coefficients = coefficients

    def temps_prevu(self, code_intervention, etape):
        """Temps prévu pour la prévision : barème x coefficient de l'étape
        (coefficient 1 si l'étape n'a pas assez d'historique)."""
        coef = self.coefficients.get(etape, {}).get("coef", 1.0)
        return self.temps_theorique(code_intervention, etape) * coef

    def temps_theorique(self, code_intervention, etape):
        """Temps prévu (h d'ouverture) d'une étape pour une intervention."""
        return float(self.bareme[code_intervention].get(etape, 0))

    def etapes_requises(self, code_intervention):
        """Étapes obligatoires (temps théorique > 0), dans l'ordre du flux."""
        return [etape for etape in self.ordre_etapes
                if self.temps_theorique(code_intervention, etape) > 0]

    def rang(self, etape):
        """Position d'une étape dans le flux (0 = première)."""
        return self.ordre_etapes.index(etape)

    @staticmethod
    def ecart_relatif(temps_reel, temps_theo):
        """Écart (réel - théorique) / théorique ; 0 si pas de théorique."""
        if temps_theo <= 0:
            return 0.0
        return (temps_reel - temps_theo) / temps_theo

    def statut_ecart(self, temps_reel, temps_theo):
        """OK, DERIVE ou CRITIQUE selon la tolérance et le seuil critique."""
        ecart = self.ecart_relatif(temps_reel, temps_theo)
        if ecart <= self.config.regle("tolerance_ecart"):
            return "OK"
        if ecart <= self.config.regle("seuil_critique"):
            return "DERIVE"
        return "CRITIQUE"

    def temps_reels(self, ordre, maintenant):
        """Temps réel cumulé par étape (h), étape finale exclue."""
        temps = {}
        for mouvement in ordre.mouvements:
            if mouvement.etape != self.finale:
                duree = mouvement.duree_h(self.calendrier, maintenant)
                temps[mouvement.etape] = temps.get(mouvement.etape, 0) + duree
        return temps

    def heures_restantes(self, ordre, maintenant):
        """Temps prévu restant (h) pour un véhicule encore présent."""
        actuelle = ordre.etape_actuelle()
        code = ordre.code_intervention
        if actuelle is None:
            return sum(self.temps_prevu(code, etape)
                       for etape in self.etapes_requises(code))
        passe = ordre.dernier_mouvement().duree_h(self.calendrier, maintenant)
        reste = max(0.0, self.temps_prevu(code, actuelle) - passe)
        for etape in self.etapes_requises(code):
            if self.rang(etape) > self.rang(actuelle):
                reste += self.temps_prevu(code, etape)
        return reste

    def fin_prevue(self, ordre, maintenant):
        """Date de fin prévue (date réelle de sortie si déjà restitué)."""
        if ordre.est_restitue(self.finale):
            return ordre.date_sortie(self.finale)
        reste = self.heures_restantes(ordre, maintenant)
        return self.calendrier.ajouter_heures_ouvrees(maintenant, reste)

    def marge_h(self, fin_prevue, date_promise):
        """Marge en heures d'ouverture (négative = retard)."""
        if fin_prevue <= date_promise:
            return self.calendrier.heures_ouvrees_entre(fin_prevue,
                                                        date_promise)
        return -self.calendrier.heures_ouvrees_entre(date_promise, fin_prevue)

    def statut_delai(self, ordre, marge):
        """Statut de délai d'un OR à partir de sa marge."""
        if ordre.est_restitue(self.finale):
            return "RESTITUE_A_TEMPS" if marge >= 0 else "RESTITUE_EN_RETARD"
        if marge < 0:
            return "EN_RETARD"
        if marge < self.config.regle("seuil_alerte_marge_h"):
            return "A_RISQUE"
        return "A_L_HEURE"

    def detecter_anomalies(self, ordre, maintenant):
        """Liste des anomalies (cas limites) d'un OR."""
        anomalies = self._etapes_sautees(ordre)
        anomalies += self._reprises(ordre)
        anomalies += self._attente_longue(ordre, maintenant)
        return anomalies

    def _etapes_sautees(self, ordre):
        """Étapes obligatoires non faites alors que le véhicule est après."""
        actuelle = ordre.etape_actuelle()
        if actuelle is None:
            return []
        manquantes = self.config.section("anomalie_etape_manquante")
        anomalies = []
        for etape in self.etapes_requises(ordre.code_intervention):
            if etape in ordre.etapes_visitees():
                continue
            if self.rang(etape) >= self.rang(actuelle):
                continue
            code = manquantes.get(etape, "ETAPE_SAUTEE")
            libelle = self.config.libelle_etape(etape)
            anomalies.append(Anomalie(code, ordre.num_or, libelle))
        return anomalies

    def _reprises(self, ordre):
        """Retours en arrière (ex. contrôle refusé -> réparation)."""
        anomalies = []
        for precedent, suivant in zip(ordre.mouvements, ordre.mouvements[1:]):
            if self.rang(suivant.etape) < self.rang(precedent.etape):
                detail = (f"{self.config.libelle_etape(precedent.etape)} -> "
                          f"{self.config.libelle_etape(suivant.etape)}")
                anomalies.append(Anomalie("REPRISE", ordre.num_or, detail))
        return anomalies

    def _attente_longue(self, ordre, maintenant):
        """Attente de pièces au-delà du maximum autorisé."""
        attente = self.config.section("etape_attente")
        duree = self.temps_reels(ordre, maintenant).get(attente, 0)
        if duree <= self.config.regle("attente_pieces_max_h"):
            return []
        return [Anomalie("ATTENTE_LONGUE", ordre.num_or, f"{duree:.1f} h")]

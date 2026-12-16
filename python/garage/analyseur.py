"""Analyse de l'atelier : statuts des OR, étape goulot, KPI et priorités."""


class ResultatOR:
    """Résultat de l'analyse d'un ordre de réparation."""

    def __init__(self, ordre):
        """Les valeurs sont remplies par AnalyseurAtelier."""
        self.ordre = ordre
        self.fin_prevue = None
        self.marge = 0.0
        self.statut_delai = ""
        self.etapes = {}
        self.anomalies = []
        self.action = ""

    def statut_etape_actuelle(self):
        """Statut d'écart (OK/DERIVE/CRITIQUE) de l'étape actuelle."""
        etape = self.etapes.get(self.ordre.etape_actuelle())
        return etape["statut"] if etape else "OK"


class AnalyseurAtelier:
    """Applique RegleDelai à tous les OR et calcule les indicateurs."""

    def __init__(self, configuration, regle, ordres, maintenant):
        """ordres : dict num_or -> OrdreReparation."""
        self.config = configuration
        self.regle = regle
        self.ordres = ordres
        self.maintenant = maintenant
        self.finale = configuration.section("etape_finale")
        self.resultats = []
        self.coefficients = {}

    def analyser(self):
        """Calcule les coefficients de prévision, puis analyse chaque OR ;
        retourne la liste des ResultatOR."""
        self.coefficients = self.calculer_coefficients()
        self.regle.definir_coefficients(self.coefficients)
        self.resultats = [self._analyser_or(ordre)
                          for ordre in self.ordres.values()]
        return self.resultats

    def calculer_coefficients(self):
        """Rapport réel/théorique moyen par étape (étapes terminées), borné ;
        vide si la méthode de prévision est le barème seul."""
        if self.config.regle("methode_prevision") != "coefficient_reel":
            return {}
        ratios = {}
        for ordre in self.ordres.values():
            self._ajouter_ratios(ratios, ordre)
        return {etape: {"coef": self._borner(self._moyenne(r)), "n": len(r)}
                for etape, r in ratios.items()
                if len(r) >= self.config.regle("echantillon_min")}

    def _borner(self, coef):
        """Coefficient ramené entre coef_min et coef_max, arrondi."""
        mini = self.config.regle("coef_min")
        maxi = self.config.regle("coef_max")
        return round(min(maxi, max(mini, coef)), 2)

    def _ajouter_ratios(self, ratios, ordre):
        """Ajoute les rapports réel/théorique des étapes terminées d'un OR."""
        actuelle = ordre.etape_actuelle()
        for etape, reel in self.regle.temps_reels(ordre,
                                                  self.maintenant).items():
            theo = self.regle.temps_theorique(ordre.code_intervention, etape)
            if etape != actuelle and theo > 0:
                ratios.setdefault(etape, []).append(reel / theo)

    def _analyser_or(self, ordre):
        """Calcule fin prévue, marge, statuts, anomalies et action d'un OR."""
        resultat = ResultatOR(ordre)
        resultat.fin_prevue = self.regle.fin_prevue(ordre, self.maintenant)
        resultat.marge = self.regle.marge_h(resultat.fin_prevue,
                                            ordre.date_promise)
        resultat.statut_delai = self.regle.statut_delai(ordre, resultat.marge)
        resultat.etapes = self._detail_etapes(ordre)
        resultat.anomalies = self.regle.detecter_anomalies(ordre,
                                                           self.maintenant)
        resultat.action = self._action(resultat)
        return resultat

    def _detail_etapes(self, ordre):
        """Pour chaque étape visitée : temps réel, théorique et statut."""
        detail = {}
        reels = self.regle.temps_reels(ordre, self.maintenant)
        for etape, reel in reels.items():
            theo = self.regle.temps_theorique(ordre.code_intervention, etape)
            detail[etape] = {"reel": round(reel, 2), "theo": theo,
                             "statut": self.regle.statut_ecart(reel, theo)}
        return detail

    def _action(self, resultat):
        """Action conseillée pour un véhicule présent en difficulté."""
        actions = self.config.section("actions")
        if resultat.ordre.est_restitue(self.finale):
            return ""
        etape = resultat.ordre.etape_actuelle()
        if resultat.statut_etape_actuelle() != "OK":
            return actions.get(etape, "")
        if resultat.statut_delai == "EN_RETARD":
            return actions["PREVENIR_CLIENT"]
        if resultat.statut_delai == "A_RISQUE":
            return actions.get(etape, "")
        return ""

    def presents(self):
        """Résultats des véhicules encore à l'atelier."""
        return [r for r in self.resultats
                if not r.ordre.est_restitue(self.finale)]

    def restitues(self):
        """Résultats des véhicules rendus, du plus récent au plus ancien."""
        rendus = [r for r in self.resultats
                  if r.ordre.est_restitue(self.finale)]
        return sorted(rendus, key=lambda r: r.fin_prevue, reverse=True)

    def statistiques_etapes(self):
        """Par étape : moyennes théorique/réel (étapes terminées), retard
        cumulé et nombre de véhicules présents."""
        stats = {code: {"theo": [], "reel": [], "retard": 0.0, "file": 0}
                 for code in self.config.codes_etapes() if code != self.finale}
        for resultat in self.resultats:
            self._cumuler(stats, resultat)
        for valeurs in stats.values():
            valeurs["moy_theo"] = self._moyenne(valeurs["theo"])
            valeurs["moy_reel"] = self._moyenne(valeurs["reel"])
        return stats

    def _cumuler(self, stats, resultat):
        """Ajoute les temps d'un OR aux statistiques par étape."""
        actuelle = resultat.ordre.etape_actuelle()
        for etape, valeurs in resultat.etapes.items():
            depassement = valeurs["reel"] - valeurs["theo"]
            stats[etape]["retard"] += max(0.0, depassement)
            if etape == actuelle:
                stats[etape]["file"] += 1
            elif valeurs["theo"] > 0:
                stats[etape]["theo"].append(valeurs["theo"])
                stats[etape]["reel"].append(valeurs["reel"])

    @staticmethod
    def _moyenne(valeurs):
        """Moyenne arrondie (0 si liste vide)."""
        return round(sum(valeurs) / len(valeurs), 2) if valeurs else 0.0

    def etape_goulot(self, stats):
        """Étape goulot selon le critère choisi dans config.json."""
        critere = self.config.regle("critere_goulot")
        cle = "retard" if critere == "retard_cumule" else "file"
        code = max(stats, key=lambda etape: stats[etape][cle])
        if stats[code][cle] <= 0:
            return None, 0
        return code, round(stats[code][cle], 2)

    def ecarts_termines(self):
        """Écarts relatifs (%) de toutes les étapes terminées."""
        ecarts = []
        for resultat in self.resultats:
            actuelle = resultat.ordre.etape_actuelle()
            for etape, valeurs in resultat.etapes.items():
                if etape != actuelle and valeurs["theo"] > 0:
                    ecart = self.regle.ecart_relatif(valeurs["reel"],
                                                     valeurs["theo"])
                    ecarts.append(100 * ecart)
        return ecarts

    def nb_derives(self):
        """Nombre d'étapes (terminées ou en cours) en dérive ou critiques."""
        return sum(1 for resultat in self.resultats
                   for valeurs in resultat.etapes.values()
                   if valeurs["statut"] != "OK")

    def kpi(self):
        """Dictionnaire des indicateurs du tableau de bord."""
        rendus, presents = self.restitues(), self.presents()
        stats = self.statistiques_etapes()
        ecarts = self.ecarts_termines()
        a_temps = [r for r in rendus if r.statut_delai == "RESTITUE_A_TEMPS"]
        return {
            "taux_respect": self._pourcentage(len(a_temps), len(rendus)),
            "nb_presents": len(presents),
            "nb_retard": self._compter(presents, "EN_RETARD"),
            "nb_risque": self._compter(presents, "A_RISQUE"),
            "goulot": self.etape_goulot(stats),
            "ecart_moyen": round(self._moyenne(ecarts), 1),
            "ecart_max": round(max(ecarts), 1) if ecarts else 0.0,
            "nb_derives": self.nb_derives(),
            "immobilisation": self._immobilisation_moyenne(rendus),
            "stats": stats,
            **self._kpi_facturation(),
        }

    def _kpi_facturation(self):
        """Chiffre d'affaires TTC facturé et montant moyen par facture."""
        montants = [r.ordre.montant_ttc for r in self.resultats
                    if r.ordre.est_facture()]
        return {"ca": round(sum(montants), 2),
                "montant_moyen": self._moyenne(montants),
                "nb_factures": len(montants)}

    @staticmethod
    def _pourcentage(partie, total):
        """Pourcentage arrondi ; None si total nul (non calculable)."""
        return round(100 * partie / total, 1) if total else None

    @staticmethod
    def _compter(resultats, statut):
        """Nombre de résultats ayant un statut de délai donné."""
        return sum(1 for r in resultats if r.statut_delai == statut)

    def _immobilisation_moyenne(self, rendus):
        """Durée moyenne entrée -> sortie (h d'ouverture) des restitués."""
        durees = [self.regle.calendrier.heures_ouvrees_entre(
            r.ordre.date_entree, r.fin_prevue) for r in rendus]
        return self._moyenne(durees)

    def ca_par_jour(self):
        """Montant TTC facturé par jour (jour du passage en facturation),
        trié par date : liste de couples (date, montant)."""
        etape = self.config.section("etape_facturation")
        totaux = {}
        for resultat in self.resultats:
            ordre = resultat.ordre
            jour = self._jour_etape(ordre, etape)
            if ordre.est_facture() and jour is not None:
                totaux[jour] = totaux.get(jour, 0.0) + ordre.montant_ttc
        return sorted((jour, round(montant, 2))
                      for jour, montant in totaux.items())

    @staticmethod
    def _jour_etape(ordre, etape):
        """Jour du premier passage d'un OR dans une étape (None sinon)."""
        for mouvement in ordre.mouvements:
            if mouvement.etape == etape:
                return mouvement.debut.date()
        return None

    def charge_mecaniciens(self):
        """Par mécanicien : (heures d'ouverture passées, nombre de véhicules),
        trié par nom."""
        charge = {}
        exclues = self.config.section("etapes_sans_charge")
        for ordre in self.ordres.values():
            for mouvement in ordre.mouvements:
                if not mouvement.mecanicien or mouvement.etape in exclues:
                    continue
                heures, vehicules = charge.get(mouvement.mecanicien,
                                               (0.0, set()))
                heures += mouvement.duree_h(self.regle.calendrier,
                                            self.maintenant)
                charge[mouvement.mecanicien] = (heures,
                                                vehicules | {ordre.num_or})
        return {nom: (round(h, 2), len(v))
                for nom, (h, v) in sorted(charge.items())}

    def priorites(self):
        """Véhicules présents triés du plus urgent (marge la plus faible)."""
        return sorted(self.presents(), key=lambda r: r.marge)

    def toutes_anomalies(self, anomalies_chargement):
        """Anomalies de chargement + anomalies détectées sur les OR."""
        anomalies = list(anomalies_chargement)
        for resultat in self.resultats:
            anomalies.extend(resultat.anomalies)
        return anomalies

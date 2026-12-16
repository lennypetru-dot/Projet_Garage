"""Génération des deux pages HTML : flux de l'atelier et tableau de bord."""

from datetime import datetime
from html import escape


class GenerateurHtml:
    """Construit les pages HTML à partir des résultats de l'analyse.

    Aucune règle métier ici : statuts, couleurs, libellés et KPI viennent
    de l'analyseur et de config.json.
    """

    def __init__(self, configuration, analyseur, contexte):
        """contexte : dict avec 'sources' (liste) et 'anomalies' (liste)."""
        self.config = configuration
        self.analyseur = analyseur
        self.contexte = contexte
        self.statuts = configuration.section("statuts")
        self.genere_le = datetime.now()
        with open(configuration.chemin_relatif("feuille_style"),
                  encoding="utf-8") as fichier:
            self.css = fichier.read()
        with open(configuration.chemin_relatif("script_filtres"),
                  encoding="utf-8") as fichier:
            self.script = fichier.read()

    # ------------------------------------------------------------ outils
    def _l(self, cle):
        """Libellé échappé pour le HTML."""
        return escape(self.config.libelle(cle))

    def _euros(self, valeur):
        """Montant au format français : 1 234,50 €."""
        texte = f"{valeur:,.2f}".replace(",", " ").replace(".", ",")
        return f"{texte} {self.config.libelle('devise')}"

    @staticmethod
    def _date(valeur):
        """Date au format jj/mm hh:mm."""
        return valeur.strftime("%d/%m %H:%M") if valeur else "-"

    def _badge(self, code):
        """Pastille colorée pour un statut défini dans config.json."""
        statut = self.statuts[code]
        return (f'<span class="badge" style="background:{statut["couleur"]}">'
                f'{escape(statut["libelle"])}</span>')

    def _page(self, titre, lien_cle, lien_fichier, contenu):
        """Squelette commun : en-tête, navigation croisée, pied de page."""
        nom = self._l("nom_garage")
        return (
            '<!DOCTYPE html>\n<html lang="fr"><head><meta charset="utf-8">'
            f'<meta name="viewport" content="width=device-width">'
            f'<title>{escape(titre)} – {nom}</title>'
            f'<style>{self.css}</style></head><body>'
            f'<header><div><div class="garage">{nom}</div>'
            f'<h1>{escape(titre)}</h1></div>'
            f'<a class="nav" href="{lien_fichier}">{self._l(lien_cle)} →</a>'
            f'</header>{self._bandeau()}<main>{contenu}</main>'
            f'<footer>{self._bandeau_sources()}</footer></body></html>'
        )

    def _bandeau(self):
        """Ligne d'information : date de génération et date de calcul."""
        return (f'<div class="meta">{self._l("genere_le")} '
                f'{self.genere_le:%d/%m/%Y %H:%M} · '
                f'{self._l("date_reference")} '
                f'{self.analyseur.maintenant:%d/%m/%Y %H:%M}</div>')

    def _bandeau_sources(self):
        """Liste des fichiers source utilisés."""
        fichiers = "<br>".join(escape(s) for s in self.contexte["sources"])
        return f'{self._l("source")} :<br>{fichiers}'

    # ------------------------------------------------------- page flux
    def page_flux(self):
        """HTML complet de la page 'Flux de l'atelier'."""
        colonnes = "".join(self._colonne(code)
                           for code in self.config.codes_etapes())
        legende = "".join(self._badge(code) for code in self.statuts)
        nombre = len(self.config.codes_etapes())
        grille = f"grid-template-columns:repeat({nombre},minmax(170px,1fr))"
        contenu = (f'{self._boutons_filtre()}'
                   f'<div class="legende">{legende}</div>'
                   f'<div class="flux" style="{grille}">{colonnes}</div>'
                   f'<script>{self.script}</script>')
        noms = self.config.section("chemins")
        return self._page(self.config.libelle("titre_flux"), "lien_tableau",
                          noms["page_tableau"], contenu)

    def _boutons_filtre(self):
        """Boutons de filtre de la page flux (codes et libellés de config)."""
        boutons = "".join(
            f'<button class="filtre{" actif" if i == 0 else ""}" '
            f'data-filtre="{escape(f["code"])}">{escape(f["libelle"])}'
            f'</button>'
            for i, f in enumerate(self.config.section("filtres")))
        return f'<div class="filtres">{self._l("filtrer")} {boutons}</div>'

    def _resultats_colonne(self, code):
        """Résultats à afficher dans la colonne d'une étape."""
        if code == self.config.section("etape_finale"):
            nombre = self.config.regle("nb_restitues_affiches")
            return self.analyseur.restitues()[:nombre]
        premiere = self.config.codes_etapes()[0]
        return [r for r in self.analyseur.priorites()
                if r.ordre.etape_actuelle() == code
                or (r.ordre.etape_actuelle() is None and code == premiere)]

    def _colonne(self, code):
        """Colonne d'une étape avec ses cartes véhicules."""
        resultats = self._resultats_colonne(code)
        cartes = "".join(self._carte(r) for r in resultats)
        vide = f'<p class="vide">{self._l("aucune")}</p>'
        return (f'<section class="colonne"><h2>'
                f'{escape(self.config.libelle_etape(code))}'
                f'<span class="compteur">{len(resultats)}</span></h2>'
                f'{cartes or vide}</section>')

    def _carte(self, resultat):
        """Carte d'un véhicule (OR) dans le flux."""
        ordre = resultat.ordre
        intervention = self.config.section("bareme_heures")[
            ordre.code_intervention]["libelle"]
        couleur = self.statuts[resultat.statut_delai]["couleur"]
        anomalie = "1" if resultat.anomalies else "0"
        return (
            f'<article class="carte" style="border-left-color:{couleur}" '
            f'data-statut="{resultat.statut_delai}" '
            f'data-anomalie="{anomalie}">'
            f'<div class="ligne1"><b>{escape(ordre.num_or)}</b>'
            f'<span class="plaque">{escape(ordre.immatriculation)}'
            f'</span></div>'
            f'<div>{escape(ordre.nom_vehicule())}</div>'
            f'<div class="petit">{escape(intervention)}</div>'
            f'{self._temps_carte(resultat)}{self._prix_carte(ordre)}'
            f'<div class="badges">{self._badge(resultat.statut_delai)}'
            f'{self._badge_etape(resultat)}</div>'
            f'{self._anomalies_carte(resultat)}</article>'
        )

    def _temps_carte(self, resultat):
        """Temps dans l'étape (réel / théorique), promesse et marge."""
        ordre, h = resultat.ordre, self._l("unite_h")
        etape = resultat.etapes.get(ordre.etape_actuelle())
        temps = ""
        if etape:
            temps = (f'<div class="petit">{etape["reel"]:.2f} / '
                     f'{etape["theo"]:.2f} {h} {self._l("dans_etape")}</div>')
        return (f'{temps}<div class="petit">{self._l("promis")} '
                f'{self._date(ordre.date_promise)} · {self._l("marge")} '
                f'{resultat.marge:+.2f} {h}</div>')

    def _prix_carte(self, ordre):
        """Montant facturé, sinon prix estimé (rien si inconnu)."""
        if ordre.est_facture():
            cle, montant = "facture", ordre.montant_ttc
        elif ordre.prix_estime is not None:
            cle, montant = "estime", ordre.prix_estime
        else:
            return ""
        return (f'<div class="prix">{self._l(cle)} : '
                f'{self._euros(montant)} {self._l("ttc")}</div>')

    def _badge_etape(self, resultat):
        """Badge d'écart de l'étape actuelle (affiché seulement si dérive)."""
        statut = resultat.statut_etape_actuelle()
        return "" if statut == "OK" else self._badge(statut)

    def _anomalies_carte(self, resultat):
        """Lignes d'alerte des anomalies d'un OR."""
        libelles = self.config.section("anomalies")
        return "".join(
            f'<div class="alerte">⚠ {escape(libelles[a.code])} '
            f'({escape(a.detail)})</div>' for a in resultat.anomalies)

    # ------------------------------------------------ tableau de bord
    def page_tableau(self):
        """HTML complet de la page 'Tableau de bord'."""
        kpi = self.analyseur.kpi()
        graphes = (self._graphique_file(kpi["stats"])
                   + self._graphique_ca(self.analyseur.ca_par_jour()))
        graphes += self._graphique_meca(self.analyseur.charge_mecaniciens())
        contenu = (self._cartes_kpi(kpi) + self._graphique(kpi["stats"])
                   + f'<div class="graphes">{graphes}</div>'
                   + self._table_prevision() + self._table_priorites()
                   + self._table_anomalies())
        noms = self.config.section("chemins")
        return self._page(self.config.libelle("titre_tableau"), "lien_flux",
                          noms["page_flux"], contenu)

    def _cartes_kpi(self, kpi):
        """Rangée des cartes d'indicateurs."""
        h = self.config.libelle("unite_h")
        taux = kpi["taux_respect"]
        goulot, valeur = kpi["goulot"]
        cartes = [
            ("kpi_respect", "-" if taux is None else f"{taux:.1f} %"),
            ("kpi_presents", kpi["nb_presents"]),
            ("kpi_retard", kpi["nb_retard"]),
            ("kpi_risque", kpi["nb_risque"]),
            ("kpi_goulot", self._texte_goulot(goulot, valeur)),
            ("kpi_ecart_moyen", f"{kpi['ecart_moyen']:+.1f} %"),
            ("kpi_ecart_max", f"{kpi['ecart_max']:+.1f} %"),
            ("kpi_derives", kpi["nb_derives"]),
            ("kpi_immobilisation", f"{kpi['immobilisation']:.1f} {h}"),
            ("kpi_ca", self._euros(kpi["ca"])),
            ("kpi_montant_moyen", self._euros(kpi["montant_moyen"])),
        ]
        html = "".join(f'<div class="kpi"><div class="valeur">'
                       f'{escape(str(v))}</div><div>{self._l(c)}</div></div>'
                       for c, v in cartes)
        return f'<div class="kpis">{html}</div>'

    def _texte_goulot(self, code, valeur):
        """Libellé de l'étape goulot et valeur du critère."""
        if code is None:
            return self.config.libelle("aucune")
        unite = self.config.libelle("unite_h")
        if self.config.regle("critere_goulot") != "retard_cumule":
            unite = ""
        return f"{self.config.libelle_etape(code)} (+{valeur} {unite})"

    def _graphique(self, stats):
        """Diagramme en barres SVG : temps moyens théorique vs réel."""
        maximum = max([1.0] + [max(s["moy_theo"], s["moy_reel"])
                               for s in stats.values()])
        barres = "".join(self._barres_etape(i, code, stats[code], maximum)
                         for i, code in enumerate(stats))
        largeur = 120 * len(stats) + 40
        legende = (f'<span class="carre theo"></span>{self._l("theorique")}'
                   f'<span class="carre reel"></span>{self._l("reel")}')
        return (f'<section class="bloc"><h2>{self._l("graphique")}</h2>'
                f'<div class="legende">{legende}</div>'
                f'<svg viewBox="0 0 {largeur} 260" class="graphe">'
                f'<line x1="30" y1="220" x2="{largeur}" y2="220" '
                f'class="axe"/>{barres}</svg></section>')

    def _barres_etape(self, index, code, stat, maximum):
        """Deux barres (théorique, réel) et leurs étiquettes pour une étape."""
        x = 40 + 120 * index
        morceaux = []
        for decalage, cle, classe in ((0, "moy_theo", "theo"),
                                      (42, "moy_reel", "reel")):
            hauteur = 190 * stat[cle] / maximum
            morceaux.append(
                f'<rect x="{x + decalage}" y="{220 - hauteur:.1f}" '
                f'width="38" height="{hauteur:.1f}" class="{classe}"/>'
                f'<text x="{x + decalage + 19}" y="{214 - hauteur:.1f}" '
                f'class="val">{stat[cle]:.2f}</text>')
        libelle = escape(self.config.libelle_etape(code))
        morceaux.append(f'<text x="{x + 40}" y="240" class="etq">'
                        f'{libelle}</text>')
        return "".join(morceaux)

    def _graphique_file(self, stats):
        """Barres horizontales : nombre de véhicules présents par étape."""
        maximum = max([1] + [s["file"] for s in stats.values()])
        lignes = []
        for i, code in enumerate(stats):
            y, nombre = 20 + 30 * i, stats[code]["file"]
            largeur = 260 * nombre / maximum
            libelle = escape(self.config.libelle_etape(code))
            lignes.append(
                f'<text x="140" y="{y + 14}" class="etq-g">{libelle}</text>'
                f'<rect x="150" y="{y}" width="{largeur:.1f}" height="20" '
                f'class="reel"/><text x="{156 + largeur:.1f}" y="{y + 14}" '
                f'class="val-g">{nombre}</text>')
        hauteur = 30 * len(stats) + 30
        return (f'<section class="bloc"><h2>{self._l("graphique_file")}'
                f'</h2><svg viewBox="0 0 460 {hauteur}" class="graphe">'
                f'{"".join(lignes)}</svg></section>')

    def _graphique_ca(self, points):
        """Courbe du chiffre d'affaires facturé par jour."""
        titre = f'<h2>{self._l("graphique_ca")}</h2>'
        if not points:
            return (f'<section class="bloc">{titre}<p class="vide">'
                    f'{self._l("aucune_facture")}</p></section>')
        premier = points[0][0]
        etendue = max(1, (points[-1][0] - premier).days)
        maximum = max(montant for _, montant in points)
        coords = [(40 + 380 * (jour - premier).days / etendue,
                   200 - 160 * montant / maximum, jour, montant)
                  for jour, montant in points]
        trace = " ".join(f"{x:.1f},{y:.1f}" for x, y, _, _ in coords)
        marques = "".join(self._point_ca(*c) for c in coords)
        return (f'<section class="bloc">{titre}<svg viewBox="0 0 460 240" '
                f'class="graphe"><line x1="30" y1="200" x2="440" y2="200" '
                f'class="axe"/><polyline points="{trace}" class="courbe"/>'
                f'{marques}</svg></section>')

    def _point_ca(self, x, y, jour, montant):
        """Point de la courbe avec son montant et sa date."""
        valeur = escape(self._euros(montant))
        return (f'<circle cx="{x:.1f}" cy="{y:.1f}" r="4" class="point"/>'
                f'<text x="{x:.1f}" y="{y - 10:.1f}" class="val">{valeur}'
                f'</text><text x="{x:.1f}" y="220" class="etq">'
                f'{jour:%d/%m}</text>')

    def _graphique_meca(self, charge):
        """Barres horizontales : heures et véhicules par mécanicien."""
        maximum = max([1.0] + [h for h, _ in charge.values()])
        lignes = []
        for i, (nom, (heures, nombre)) in enumerate(charge.items()):
            y, largeur = 20 + 30 * i, 220 * heures / maximum
            lignes.append(
                f'<text x="110" y="{y + 14}" class="etq-g">{escape(nom)}'
                f'</text><rect x="120" y="{y}" width="{largeur:.1f}" '
                f'height="20" class="theo"/><text x="{126 + largeur:.1f}" '
                f'y="{y + 14}" class="val-g">{heures:.1f} '
                f'{self._l("unite_h")} · {nombre} {self._l("vehicules")}'
                f'</text>')
        hauteur = 30 * max(1, len(charge)) + 30
        return (f'<section class="bloc"><h2>{self._l("graphique_meca")}'
                f'</h2><svg viewBox="0 0 460 {hauteur}" class="graphe">'
                f'{"".join(lignes)}</svg></section>')

    def _table_prevision(self):
        """Coefficients appliqués à la prévision de fin, par étape."""
        coefs = self.analyseur.coefficients
        titre = f'<h2>{self._l("prevision")}</h2>'
        if not coefs:
            return (f'<section class="bloc">{titre}<p>'
                    f'{self._l("prevision_bareme")}</p></section>')
        lignes = "".join(
            f'<tr><td>{escape(self.config.libelle_etape(e))}</td>'
            f'<td class="nombre">× {c["coef"]:.2f}</td>'
            f'<td class="nombre">{c["n"]}</td></tr>'
            for e, c in coefs.items())
        tete = "".join(f"<th>{self._l(c)}</th>" for c in
                       ("col_etape", "col_coef", "col_echantillon"))
        return (f'<section class="bloc">{titre}<table><tr>{tete}</tr>'
                f'{lignes}</table></section>')

    def _table_priorites(self):
        """Tableau des véhicules présents, du plus urgent au moins urgent."""
        entetes = ("col_or", "col_vehicule", "col_etape", "col_marge",
                   "col_statut", "col_action")
        lignes = "".join(self._ligne_priorite(r)
                         for r in self.analyseur.priorites())
        tete = "".join(f"<th>{self._l(c)}</th>" for c in entetes)
        return (f'<section class="bloc"><h2>{self._l("priorites")}</h2>'
                f'<table><tr>{tete}</tr>{lignes}</table></section>')

    def _ligne_priorite(self, resultat):
        """Ligne du tableau des priorités."""
        ordre = resultat.ordre
        etape = self.config.libelle_etape(ordre.etape_actuelle())
        return (f'<tr><td>{escape(ordre.num_or)}</td>'
                f'<td>{escape(ordre.immatriculation)} – '
                f'{escape(ordre.nom_vehicule())}</td>'
                f'<td>{escape(etape)} {self._badge_etape(resultat)}</td>'
                f'<td class="nombre">{resultat.marge:+.2f}</td>'
                f'<td>{self._badge(resultat.statut_delai)}</td>'
                f'<td>{escape(resultat.action) or "-"}</td></tr>')

    def _table_anomalies(self):
        """Tableau de toutes les anomalies (chargement + règles)."""
        libelles = self.config.section("anomalies")
        anomalies = self.contexte["anomalies"]
        lignes = "".join(
            f'<tr><td>{escape(a.num_or)}</td>'
            f'<td>{escape(libelles[a.code])}</td>'
            f'<td>{escape(a.detail)}</td></tr>' for a in anomalies)
        if not anomalies:
            lignes = f'<tr><td colspan="3">{self._l("aucune")}</td></tr>'
        tete = "".join(f"<th>{self._l(c)}</th>"
                       for c in ("col_or", "col_type", "col_detail"))
        return (f'<section class="bloc"><h2>{self._l("anomalies")}</h2>'
                f'<table><tr>{tete}</tr>{lignes}</table></section>')

    # --------------------------------------------------------- écriture
    def ecrire(self):
        """Écrit les deux pages dans le dossier de sortie ; retourne les
        chemins créés."""
        dossier = self.config.chemin_relatif("dossier_sortie")
        dossier.mkdir(parents=True, exist_ok=True)
        noms = self.config.section("chemins")
        pages = {noms["page_flux"]: self.page_flux(),
                 noms["page_tableau"]: self.page_tableau()}
        chemins = []
        for nom, contenu in pages.items():
            chemin = dossier / nom
            chemin.write_text(contenu, encoding="utf-8")
            chemins.append(chemin)
        return chemins

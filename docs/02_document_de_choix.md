---
title: "Document de choix – données, algorithmes et structuration"
subtitle: "Suivi des véhicules d'un garage"
author: "Groupe : Lenny Petruzzellis – Noah Da Fonseca – Kilian Poss · ENIM 3A M3"
---

# 1. Supports et formats de données

| Support | Contenu | Pourquoi ce choix |
|---|---|---|
| Feuille **OR** | 1 ligne par ordre de réparation | lisible par le chef d'atelier, filtrable dans Excel |
| Feuille **Mouvements** | 1 ligne par passage d'étape (début, fin) | garde l'historique complet : on peut recalculer tous les temps et détecter les reprises |
| Feuille **Referentiel** | étapes, interventions, mécaniciens, paramètres VBA (dont taux horaire et TVA) | les listes des UserForms ne sont pas codées en dur |
| Feuille **Tarifs** | prix des pièces HT et heures de main d'œuvre par intervention | les prix se modifient dans Excel, sans toucher au code |
| **ordres.csv / mouvements.csv** | export des deux feuilles | format simple, lisible par n'importe quel outil, ligne 1 = noms des colonnes |
| **config.json** | barème, seuils, horaires, libellés, couleurs | aucune valeur métier dans le code Python ou HTML |

**CSV plutôt que JSON pour l'échange** : VBA écrit nativement du texte ligne à ligne (`Print #`), alors qu'écrire du JSON demanderait d'échapper chaque valeur à la main. Les données sont tabulaires : le CSV est le format naturel. Séparateur `;` (la virgule est le séparateur décimal en français) ; les `;` présents dans un commentaire sont remplacés par `,` à l'export. Dates au format `AAAA-MM-JJ HH:MM`, sans ambiguïté jour/mois.

**Encodage** : Excel sous Windows écrit en cp1252. Python essaie d'abord l'UTF-8, puis le cp1252 (liste `encodages` de `config.json`). Le même programme lit donc aussi un fichier produit par un autre outil.

**Deux tables plutôt qu'une** : un OR passe par plusieurs étapes, parfois deux fois (reprise après contrôle). Une ligne par mouvement évite des colonnes « étape 1, étape 2… » de taille variable.

# 2. Algorithmes

## Facturation

Le prix est calculé **dans Excel/VBA**, là où se trouvent les tarifs :

$$
\text{Prix}_{\text{TTC}} = \left(P_{\text{pièces HT}} + h_{\text{MO}} \times \text{taux horaire HT}\right) \times (1 + \text{TVA})
$$

- **À l'entrée** : le prix estimé est calculé avec les valeurs de la feuille Tarifs, puis affiché et enregistré dans l'OR (`prix_estime_ttc`).
- **À l'étape Facturation** : le formulaire `frmFacture` reprend ces valeurs. Le mécanicien peut les corriger (pièce supplémentaire, temps différent) ; le total se recalcule à chaque frappe. La validation enregistre `montant_pieces_ht`, `montant_mo_ht` et `montant_ttc`.
- La main d'œuvre est facturée par défaut au **temps du barème** (colonne `heures_mo`), et non au temps réellement passé : le client ne paie pas les lenteurs de l'atelier. Le temps réel sert à l'analyse des délais.
- Python ne recalcule pas les prix. Il lit les montants exportés et calcule le chiffre d'affaires facturé et le montant moyen par intervention.

## Heures d'ouverture

Les délais sont comptés en **heures d'ouverture** (lundi–vendredi, 8h–12h / 13h30–18h, réglable). Une voiture arrivée vendredi à 17h et promise lundi à 9h a donc 2 h de délai, pas 64 h.

- `heures_ouvrees_entre(début, fin)` : pour chaque jour entre les deux dates, on additionne le recouvrement entre $[\text{début}, \text{fin}]$ et chaque plage d'ouverture.
- `ajouter_heures_ouvrees(début, h)` : on consomme les plages d'ouverture une à une jusqu'à épuiser $h$.

## Conformité d'une étape

$$
e = \frac{t_{\text{réel}} - t_{\text{théo}}}{t_{\text{théo}}}
\qquad
\text{statut} =
\begin{cases}
\text{Conforme} & e \le \tau \\
\text{Dérive} & \tau < e \le s_c \\
\text{Critique} & e > s_c
\end{cases}
$$

Pour une étape **en cours**, $t_{\text{réel}}$ est le temps déjà passé : la dérive est détectée **avant** la fin de l'étape. Si une étape est faite deux fois (reprise), les temps sont cumulés.

## Fin prévue, marge et priorité

$$
T_{\text{fin}} = T_{\text{maintenant}} \oplus \left[\max\left(0,\ t_{\text{théo}}^{\text{actuelle}} - t_{\text{passé}}\right) + \sum_{k \,>\, \text{actuelle}} t_{\text{théo},k}\right]
$$

Les temps théoriques utilisés dans cette formule sont **corrigés par l'expérience de l'atelier**. Pour chaque étape, on calcule un coefficient à partir des étapes déjà terminées :

$$
k_{\text{étape}} = \text{moyenne}\left(\frac{t_{\text{réel}}}{t_{\text{théo}}}\right),
\qquad t_{\text{théo}} \leftarrow k_{\text{étape}}\ t_{\text{théo}}
$$

Le coefficient n'est utilisé qu'avec au moins 3 étapes observées (sinon $k = 1$), et il est borné entre 0,5 et 3 pour qu'une valeur aberrante ne fausse pas tout. Ces trois valeurs et la méthode (`coefficient_reel` ou `bareme`) sont dans `config.json`. La prévision tient ainsi compte du fait que, par exemple, la réparation dure en moyenne plus longtemps que prévu.

où $\oplus$ veut dire « ajouter des heures d'ouverture ». On a ensuite $m = T_{\text{promise}} - T_{\text{fin}}$ (en heures d'ouverture, négatif si retard). Les véhicules présents sont **triés par marge croissante** : le plus urgent apparaît en premier dans le tableau des actions. L'action proposée dépend de l'étape (texte dans `config.json`) : relancer le fournisseur, réaffecter un mécanicien, prévenir le client…

## Étape goulot

Deux critères, au choix dans `config.json` :

- `retard_cumule` (par défaut) : $R_k = \sum_{\text{OR}} \max(0,\ t_{\text{réel},k} - t_{\text{théo},k})$, soit l'étape qui fait perdre le plus de temps au total ;
- `file_attente` : le nombre de véhicules présents dans l'étape.

Le retard cumulé a été préféré par défaut : une étape avec beaucoup de voitures n'est pas forcément en retard (la réparation est naturellement longue), alors qu'un dépassement cumulé désigne directement où agir.

## Détection des anomalies

| Anomalie | Règle |
|---|---|
| Étape sautée | étape requise (temps théorique > 0), située avant l'étape actuelle, jamais visitée |
| Sans contrôle / sans facturation | véhicule restitué sans passage par l'étape de contrôle ou de facturation (liste `anomalie_etape_manquante` de `config.json`) |
| Reprise | un mouvement revient à une étape antérieure à la précédente |
| Attente longue | temps cumulé en attente de pièces > maximum de `config.json` |
| Dates incohérentes / OR inconnu / intervention ou étape inconnue | contrôlés à la lecture des CSV : la ligne est écartée et signalée |

Les contrôles existent **à deux niveaux** : dans les UserForms (pour empêcher ou signaler l'erreur à la saisie) et dans Python (pour un fichier modifié à la main ou importé d'ailleurs).

# 3. Structuration du code

## VBA

| Élément | Rôle |
|---|---|
| `ModAtelier` | module standard : 19 fonctions et 7 procédures paramétrées (lecture du référentiel et des tarifs, calcul des prix, contrôles, écriture des feuilles, export CSV, lancement de Python) |
| `frmEntree` | UserForm d'entrée d'un véhicule ; événements `Initialize`, `Change`, `AfterUpdate`, `Click`, `QueryClose` |
| `frmSuivi` | UserForm de passage d'étape ; ouvre `frmEntree` (nouvelle voiture) et `frmFacture` (étape Facturation) |
| `frmFacture` | UserForm de facture : pièces et heures modifiables, total HT/TVA/TTC recalculé à chaque frappe (événements `Change`) |
| `ModInstallation` | reconstruit le module et les UserForms à partir du dossier `vba/` |

Le code VBA est gardé **en texte dans `vba/`**, parce que Git ne sait pas comparer deux versions d'un `.xlsm` (fichier binaire). `InstallerProjet` recrée les UserForms à partir de ces fichiers : le dépôt reste lisible et le classeur reste reconstructible.

## Python (PEP 8, fonctions ≤ 25 lignes, docstrings)

| Classe | Responsabilité unique |
|---|---|
| `Configuration` | lire `config.json` et donner accès aux paramètres |
| `CalendrierAtelier` | calculer en heures d'ouverture |
| `OrdreReparation`, `Mouvement`, `Anomalie` | objets métier |
| `ChargeurDonnees` | lire les CSV et écarter les lignes invalides |
| `RegleDelai` | appliquer les règles (écarts, fin prévue, marge, anomalies) |
| `AnalyseurAtelier`, `ResultatOR` | analyser tout l'atelier : coefficients de prévision, statuts, goulot, KPI, priorités, charge |
| `GenerateurHtml` | produire les 2 pages sans aucune règle métier |

Le traitement suit un enchaînement simple, lisible dans `main.py` :

$$
\text{CSV} \xrightarrow{\text{ChargeurDonnees}} \text{objets} \xrightarrow{\text{RegleDelai + AnalyseurAtelier}} \text{résultats} \xrightarrow{\text{GenerateurHtml}} \text{2 pages HTML}
$$

## Diagramme de classes (UML 2.x)

![Diagramme de classes du paquet garage (source : uml/diagramme_classes.puml)](uml/diagramme_classes.png){width=100%}

## Les 2 pages HTML

- **flux_atelier.html** : une colonne par étape et une carte par véhicule (OR, plaque, intervention, temps réel/théorique, marge, badges colorés, alertes). Le liseré de couleur indique le statut de délai. Des boutons de filtre (en retard, à risque, anomalie) masquent les autres cartes.
- **tableau_de_bord.html** : 11 cartes KPI (dont chiffre d'affaires facturé et montant moyen), quatre graphiques SVG (temps théorique/réel par étape, véhicules présents par étape, chiffre d'affaires facturé par jour, charge par mécanicien), le tableau des coefficients de prévision, le tableau des actions prioritaires et la liste des anomalies.

Les deux pages sont **autonomes** : CSS et petit script de filtre intégrés, graphiques en SVG, aucune bibliothèque externe. Elles s'ouvrent donc hors connexion. Chaque page contient un lien vers l'autre, la date de génération, la date de calcul et les fichiers source.

# 4. Tests

- `python -m unittest discover -s tests` : 15 tests (calendrier, seuils, scénarios, prévision par coefficient, charge, chiffre d'affaires). Ils sont relancés par GitHub Actions à chaque push.
- Jeux de test dans `donnees/tests/` : **démo** (12 OR, tous les statuts), **nominal** (aucun problème : 100 %, pas de goulot), **anomalies** (un cas par type d'anomalie).

---
title: "Guide de fonctionnement et de démonstration"
subtitle: "Projet Garage – Suivi des véhicules d'un atelier"
author: "Lenny Petruzzellis · Noah Da Fonseca · Kilian Poss — ENIM 3A-M3-B3"
date: "Décembre 2026"
---

# 1. Le projet en bref

L'application suit chaque voiture confiée au garage **de son entrée à sa restitution**. Elle vérifie que la **date promise au client** sera tenue et calcule le **prix** de l'intervention (pièces et main d'œuvre).

<div class="chaine">
<div class="boite">Saisie<br><small>3 formulaires VBA</small></div><div class="fleche">→</div>
<div class="boite">Classeur Excel<br><small>feuilles OR, Mouvements</small></div><div class="fleche">→</div>
<div class="boite">Fichiers CSV<br><small>donnees/echange</small></div><div class="fleche">→</div>
<div class="boite">Python<br><small>analyse en classes</small></div><div class="fleche">→</div>
<div class="boite accent">2 pages web<br><small>flux + tableau de bord</small></div>
</div>

Les données ne vont que dans un sens. Python ne modifie jamais le classeur : il lit seulement les CSV exportés. Les paramètres sont séparés du code : listes et prix dans Excel, temps prévus, seuils et horaires dans `config/config.json`.

Les 7 étapes de l'atelier :

<div class="etapes">Réception → Diagnostic → Attente pièces → Réparation → Contrôle qualité → Facturation → Restitué</div>

Une intervention n'utilise pas forcément toutes les étapes. Une vidange ne passe ni par le diagnostic ni par l'attente de pièces. Les étapes nécessaires sont celles dont le temps prévu est non nul dans le barème de `config.json`.

## Organisation des fichiers

| Dossier | Contenu | Partie |
|---|---|---|
| `excel/` | Classeur `Garage_Atelier.xlsm` | Lenny |
| `vba/modules/` | `ModAtelier.bas` (fonctions et procédures), `ModInstallation.bas` | Lenny |
| `vba/userforms/` | Code des formulaires `frmEntree`, `frmSuivi`, `frmFacture` | Lenny |
| `python/` | `main.py`, le paquet `garage/` (7 modules) et `tests/` | Noah |
| `config/` | `config.json` : barème, seuils, horaires, libellés | Noah |
| `donnees/` | `echange/` (CSV), `tests/` (jeux de test), `factures/` (PDF) | Kilian |
| `web_output/` | `flux_atelier.html`, `tableau_de_bord.html` | Kilian |
| `docs/` | Cahier des charges, document de choix, notice, UML, guides | les trois |
| `.github/workflows/` | Tests automatiques lancés par GitHub à chaque envoi | les trois |

# 2. Le classeur Excel

## Les feuilles

| Feuille | Rôle |
|---|---|
| **Accueil** | Les 5 boutons, le mode d'emploi et une synthèse rapide (véhicules présents, restitués, délais dépassés) |
| **OR** | Un **ordre de réparation** par ligne : n° OR, immatriculation, véhicule, client, intervention, dates d'entrée et promise, étape actuelle, statut, montants |
| **Mouvements** | Un **passage d'étape** par ligne : n° OR, étape, début, fin, mécanicien, commentaire. Une fin vide signifie que la voiture est encore dans l'étape |
| **Referentiel** | Listes des étapes, des interventions et des mécaniciens, et **paramètres** (taux horaire, TVA, chemins, etc.) |
| **Tarifs** | Prix des pièces HT et heures de main d'œuvre par intervention |
| **Facture** | Modèle de facture rempli par le VBA, puis enregistré en PDF |

Les en-têtes de la ligne 1 des feuilles OR et Mouvements sont aussi les noms des colonnes des fichiers CSV. **Ne pas les renommer.**

## Les 6 boutons de l'accueil

| Bouton | Ce qu'il fait |
|---|---|
| 1. Nouvelle entrée de véhicule | Ouvre `frmEntree` |
| 2. Suivi de l'atelier | Ouvre `frmSuivi` |
| 3. Exporter pour Python | Écrit `ordres.csv` et `mouvements.csv` dans `donnees/echange/` |
| 4. Exporter + générer les pages HTML | Export, puis lancement de `python/main.py`, puis ouverture des 2 pages |
| 5. Préparer la démo | Décale toutes les dates des données de test à aujourd'hui et passe Python en heure réelle |
| 6. Réinitialiser les données | **Oui** : recharge les données de test d'origine et remet la date fixe des calculs (annule les saisies et le bouton 5). **Non** : vide l'atelier et passe à l'heure réelle |

# 3. Le VBA

## Le module `ModAtelier` (22 fonctions, 11 procédures paramétrées)

Tout le code métier VBA est dans ce module. Les formulaires ne font qu'appeler ses fonctions.

| Famille | Exemples | Rôle |
|---|---|---|
| Lecture du référentiel | `LireColonne`, `Parametre`, `RangEtape`, `EtapeSuivante` | Lire les listes et paramètres dans les feuilles, sans rien écrire en dur |
| Recherche | `LigneOR`, `LigneMouvementEnCours`, `EtapeVisitee` | Retrouver une voiture ou son étape en cours |
| Contrôles | `ImmatriculationValide`, `DelaiDepasse`, `DureeHeures` | Vérifier les saisies |
| Prix | `PrixPiecesHT`, `HeuresMO`, `MontantTTC`, `PrixEstimeTTC` | Calculer le prix à partir de la feuille Tarifs |
| Écriture | `EnregistrerOR`, `EnregistrerMouvement`, `EnregistrerFacture` | Écrire dans les feuilles OR et Mouvements |
| Échange | `ExporterFeuilleCSV`, `ExporterEchange`, `LancerTraitementPython` | Produire les CSV et lancer Python |
| Démo et facture | `PreparerDemo`, `DecalerColonnes`, `ExporterFacturePDF` | Décaler les dates, enregistrer une facture PDF |

`EnregistrerMouvement` est la procédure centrale. Elle **ferme** le mouvement en cours de la voiture (sa fin = l'heure du nouveau passage), **crée** le nouveau mouvement, puis **met à jour** l'étape et le statut dans la feuille OR.

## Les 3 formulaires

| Formulaire | Ce qu'on y fait | Événements utilisés |
|---|---|---|
| `frmEntree` | Créer un OR : immatriculation, marque, modèle, client, catégorie et intervention, date d'entrée et date promise | `Initialize` (charge les listes), `Change` sur la catégorie (filtre les interventions) et sur l'immatriculation (majuscules, rouge si le format est faux), `AfterUpdate` sur les dates (vérifie la cohérence), `Change` sur l'intervention (affiche le prix estimé), `Click` sur Valider |
| `frmSuivi` | Faire avancer une voiture d'étape, la facturer ou la restituer | `Change` sur la recherche (filtre par immatriculation), `Change` sur le véhicule (affiche sa fiche et propose l'étape suivante), `Change` sur l'étape (alertes en direct), `AfterUpdate` sur l'heure, `Click` sur les boutons |
| `frmFacture` | Vérifier et valider la facture | `Change` sur pièces et heures (recalcul du total à chaque frappe), `Click` sur Valider (et PDF si coché) |

Les formulaires sont **reliés** : `frmSuivi` ouvre `frmEntree` (bouton Nouvelle entrée) et sélectionne la voiture créée. Il ouvre aussi `frmFacture` quand on choisit l'étape Facturation.

## Les contrôles de saisie

- Immatriculation au format **AA-123-AA**.
- Marque, modèle, client et intervention obligatoires.
- Date promise **après** la date d'entrée, et date d'entrée pas dans le futur.
- Dans le suivi : l'heure ne peut être ni dans le futur, ni avant le début de l'étape en cours.
- **Bloqué** : choisir l'étape où la voiture se trouve déjà.
- **Confirmation demandée** : restitution sans contrôle qualité, restitution sans facturation, retour en arrière.
- Un mécanicien est obligatoire pour les étapes de travail.
- Alerte si la voiture a déjà un OR en cours.

## Pourquoi un module `ModInstallation`

Le code des formulaires est rangé **en texte** dans `vba/`, parce que Git ne sait pas comparer deux versions d'un `.xlsm`. La macro `InstallerProjet` recrée les 3 formulaires et les boutons à partir de ces fichiers. Après une modification d'un fichier de `vba/`, il faut relancer `InstallerProjet`.

# 4. Le Python

## L'enchaînement (`main.py`)

1. `Configuration` lit `config.json`.
2. `ChargeurDonnees` lit les deux CSV, crée les objets et écarte les lignes invalides (en les signalant).
3. `AnalyseurAtelier` calcule les coefficients de prévision, puis applique les règles de `RegleDelai` à chaque OR.
4. `GenerateurHtml` écrit les 2 pages dans `web_output/`.

## Les classes

| Classe (module) | Responsabilité |
|---|---|
| `Configuration` (configuration.py) | Donner accès aux paramètres de `config.json` |
| `CalendrierAtelier` (calendrier.py) | Compter les durées en **heures d'ouverture** (lundi–vendredi, 8h–12h et 13h30–18h) |
| `OrdreReparation`, `Mouvement`, `Anomalie` (modeles.py) | Objets métier |
| `ChargeurDonnees` (chargeur.py) | Lire les CSV (UTF-8 ou cp1252), contrôler chaque ligne |
| `RegleDelai` (regles.py) | Écarts, fin prévue, marge, statuts, anomalies |
| `AnalyseurAtelier`, `ResultatOR` (analyseur.py) | Analyse de tout l'atelier : KPI, goulot, priorités, CA, charge des mécaniciens |
| `GenerateurHtml` (generateur_html.py) | Les 2 pages HTML, sans aucune règle métier |

Le code respecte la norme PEP 8. Chaque fonction fait au plus 25 lignes et a une docstring. 15 tests unitaires sont dans `python/tests/`.

## Les règles métier

**Écart d'une étape** (temps en heures d'ouverture) :

$$
e = \frac{t_{\text{réel}} - t_{\text{prévu}}}{t_{\text{prévu}}}
\qquad
\text{statut} =
\begin{cases}
\text{Conforme} & e \le 15\,\% \\
\text{Dérive} & 15\,\% < e \le 50\,\% \\
\text{Critique} & e > 50\,\%
\end{cases}
$$

**Prévision de fin.** Le temps prévu du barème est corrigé par un **coefficient appris** sur les étapes déjà terminées. Si la réparation prend en moyenne 27 % de plus que prévu, toutes les prévisions de réparation sont multipliées par 1,27 :

$$
k_{\text{étape}} = \text{moyenne}\left(\frac{t_{\text{réel}}}{t_{\text{barème}}}\right)
\qquad \text{(au moins 3 étapes observées, borné entre 0{,}5 et 3)}
$$

$$
T_{\text{fin}} = T_{\text{maintenant}} + \max\left(0,\ k\,t_{\text{barème}}^{\text{actuelle}} - t_{\text{passé}}\right) + \sum_{\text{étapes suivantes}} k\,t_{\text{barème}}
$$

**Marge et statut de délai :**

$$
m = T_{\text{promise}} - T_{\text{fin}}
\qquad
\begin{cases}
\text{À l'heure} & m \ge 2\ \text{h} \\
\text{À risque} & 0 \le m < 2\ \text{h} \\
\text{En retard} & m < 0
\end{cases}
$$

**Étape goulot** : celle qui cumule le plus de dépassements,

$$
R_k = \sum_{\text{OR}} \max\left(0,\ t_{\text{réel},k} - t_{\text{prévu},k}\right)
$$

**Prix** (calculé en VBA à partir de la feuille Tarifs) :

$$
\text{Prix}_{\text{TTC}} = \left(P_{\text{pièces HT}} + h_{\text{MO}} \times \text{taux horaire HT}\right) \times (1 + \text{TVA})
$$

**Anomalies détectées** : étape obligatoire sautée, restitution sans contrôle, restitution sans facturation, retour en arrière (reprise), attente de pièces de plus de 16 h, dates incohérentes, OR inconnu, intervention absente du barème, étape inconnue.

## Ce qu'on règle dans `config.json`

| Clé | Rôle |
|---|---|
| `date_reference` | Date des calculs (`"2026-12-15 10:00"` pour les tests, `null` pour l'heure réelle) |
| `calendrier` | Jours et horaires d'ouverture |
| `etapes`, `bareme_heures` | Étapes et temps prévus par intervention |
| `regles` | Tolérance (15 %), seuil critique (50 %), alerte de marge (2 h), attente maximale (16 h), critère du goulot, méthode de prévision |
| `statuts`, `libelles`, `actions`, `filtres` | Textes, couleurs et actions affichés dans les pages |

# 5. Les deux pages web

**Flux de l'atelier** : une colonne par étape, une carte par voiture. Le liseré et le badge donnent le statut de délai, le second badge l'écart de l'étape en cours. La carte indique aussi le temps passé sur le temps prévu, la marge, le prix et les alertes. En haut, des **filtres** permettent de n'afficher que les voitures en retard, à risque ou avec une anomalie.

![Page « Flux de l'atelier »](images/page_flux.png)

**Tableau de bord** : 11 indicateurs, 4 graphiques (temps prévu et temps réel par étape, véhicules présents par étape, chiffre d'affaires par jour, charge par mécanicien), le tableau des coefficients de prévision, les actions prioritaires et les anomalies.

![Tableau de bord : indicateurs et graphique principal](images/page_tableau_kpi.png)

![Tableau de bord : les trois autres graphiques](images/page_tableau_graphes.png)

Les deux pages sont **autonomes** : style intégré, graphiques en SVG, aucune bibliothèque externe. Chacune a un lien vers l'autre, la date de génération et les fichiers source.

# 6. Faire la démo

## La veille

- [ ] Tester toute la chaîne sur **le PC de la démo** (bouton 4 compris).
- [ ] Faire la checklist de la section 7.
- [ ] Vérifier que les tests GitHub sont verts (onglet Actions du dépôt).
- [ ] Préparer une **copie de secours** du dossier sur une clé USB.

## 10 minutes avant

1. Ouvrir `Garage_Atelier.xlsm` et activer les macros. Si des essais ont modifié les données : bouton **6** (Oui).
2. Cliquer sur **5. Préparer la démo**, puis sur **4** : les pages s'ouvrent avec des données du jour.
3. Garder ouverts : Excel, les 2 pages web, VS Code (pour montrer le code).

Le bouton 5 décale les dates des données de test au jour même et passe les calculs en heure réelle. Les statuts dépendent donc de l'heure de la démo : c'est normal, c'est un calcul en temps réel.

## Le scénario (environ 5 minutes)

| Temps | Action | Ce qu'on dit |
|---|---|---|
| 0:00 | Montrer la page **Flux** | « Chaque colonne est une étape de l'atelier, chaque carte une voiture. La couleur indique si la promesse au client sera tenue. » |
| 0:40 | Cliquer sur le filtre **En retard** | « Le chef d'atelier voit tout de suite les voitures en retard. » |
| 1:00 | Bouton **1** : créer une voiture, avec d'abord une immatriculation fausse | « Les contrôles de saisie : l'immatriculation reste rouge tant que le format AA-123-AA n'est pas respecté. Le prix estimé s'affiche dès qu'on choisit l'intervention. » |
| 2:00 | Bouton **2** : rechercher la voiture par son immatriculation et la passer en Réparation | « Le formulaire propose l'étape suivante. Si on saute une étape ou si on restitue sans contrôle, il prévient. » |
| 2:40 | Passer une autre voiture en **Facturation** | « Le formulaire de facture reprend les tarifs, on peut corriger, le total se recalcule, et la facture part en PDF. » |
| 3:30 | Bouton **4** | « Le VBA exporte en CSV, Python analyse et régénère les deux pages. » |
| 3:50 | Montrer la nouvelle carte, puis le **Tableau de bord** | « Indicateurs, étape goulot, chiffre d'affaires, charge des mécaniciens. La prévision est corrigée par les temps réels observés. » |
| 4:30 | Ouvrir `config.json`, passer `tolerance_ecart` de 0.15 à 0.30, relancer | « Aucune valeur n'est dans le code : on change un seuil, les statuts changent. » |

## Questions probables du jury

| Question | Réponse courte |
|---|---|
| Pourquoi des CSV et pas du JSON ? | VBA écrit du texte ligne par ligne facilement, et les données sont des tableaux. |
| Comment est calculée la fin prévue ? | Barème × coefficient appris, en heures d'ouverture, plus le temps restant de l'étape en cours (section 4). |
| Que se passe-t-il si un prix change ? | On modifie la feuille Tarifs : le code ne change pas. |
| Comment évitez-vous les erreurs de saisie ? | Contrôles dans les formulaires, et une seconde vérification dans Python (anomalies). |
| Pourquoi des heures d'ouverture ? | Une voiture arrivée le vendredi à 17h n'est pas en retard pendant le week-end. |
| Comment l'IA a-t-elle été utilisée ? | Comme assistant de codage et de débogage. Le code a été relu, testé, et chacun sait l'expliquer. |
| Montrez une classe et une fonction VBA | `RegleDelai.marge_h` et `EnregistrerMouvement` sont de bons exemples courts. |

# 7. Checklist de tests des formulaires

À faire avant la démo, et à recocher après chaque modification du VBA.

| # | Test | Résultat attendu | OK |
|---|---|---|---|
| 1 | Entrée : immatriculation `AB123CD` | Texte rouge, refus à la validation | ☐ |
| 2 | Entrée : `ab-123-cd` en minuscules | Passe automatiquement en majuscules, texte vert | ☐ |
| 3 | Entrée : marque ou client vide | Refus avec la liste des erreurs | ☐ |
| 4 | Entrée : date promise avant l'entrée | Message rouge, refus | ☐ |
| 5 | Entrée : choisir une catégorie | La liste des interventions se filtre | ☐ |
| 6 | Entrée : choisir une intervention | Le prix estimé TTC s'affiche | ☐ |
| 7 | Entrée : immatriculation d'une voiture déjà présente | Alerte, puis demande de confirmation | ☐ |
| 8 | Suivi : taper une partie de l'immatriculation | La liste se filtre, sélection automatique s'il reste une seule voiture | ☐ |
| 9 | Suivi : choisir l'étape actuelle | Bouton grisé (« BLOQUÉ ») | ☐ |
| 10 | Suivi : heure dans le futur ou avant le début de l'étape | Refus | ☐ |
| 11 | Suivi : étape de travail sans mécanicien | Refus | ☐ |
| 12 | Suivi : Restitué sans contrôle ni facturation | Confirmation demandée | ☐ |
| 13 | Suivi : bouton Nouvelle entrée | `frmEntree` s'ouvre, la voiture créée est sélectionnée | ☐ |
| 14 | Facture : modifier les heures | Le total se recalcule à chaque frappe | ☐ |
| 15 | Facture : taper un montant négatif ou du texte | Bouton Valider grisé | ☐ |
| 16 | Facture : Annuler | Rien n'est enregistré, la voiture reste à son étape | ☐ |
| 17 | Facture : valider avec PDF coché | PDF dans `donnees/factures/`, montants dans la feuille OR | ☐ |
| 18 | Bouton 5 puis bouton 4 | Dates au jour même, pages régénérées | ☐ |
| 19 | Bouton 6, réponse Oui | Données de test d'origine revenues, `date_reference` remise au 15/12/2026 | ☐ |

# 8. Dépannage

| Symptôme | Solution |
|---|---|
| Toutes les voitures sont en retard | Cliquer sur **5. Préparer la démo**, puis sur **4** |
| Données abîmées par des essais | Bouton **6**, réponse **Oui**, puis bouton **4** |
| « python n'est pas reconnu » | Feuille Referentiel : `CommandePython` = `py` |
| « Accès au projet VBA refusé » | Cocher « Accès approuvé au modèle d'objet du projet VBA » (guide d'installation) |
| « Dossier d'échange introuvable » | Le classeur doit rester dans `Projet_Garage/excel/` |
| Prix à 0 | `TauxHoraireHT` et `TauxTVA` doivent être écrits avec un point (`65`, `0.2`) |
| « Erreur 52 » à l'installation | Ancienne version du module d'installation : le classeur dans OneDrive donne une adresse internet. Prendre la dernière version du dépôt |
| Modification VBA sans effet | Relancer `InstallerProjet`, puis Ctrl+S |
| Erreur dans un formulaire | Capture du message et de la ligne surlignée en jaune dans l'éditeur VBA |

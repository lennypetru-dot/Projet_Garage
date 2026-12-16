---
title: "Notice d'utilisation et de maintenance"
subtitle: "Suivi des véhicules d'un garage"
author: "Groupe : Lenny Petruzzellis – Noah Da Fonseca – Kilian Poss · ENIM 3A M3"
---

# Partie A – Guide opérateur

## A.1 Prérequis

- Windows avec Excel (macros autorisées).
- Python 3.10 ou plus récent. Aucune bibliothèque à installer : tout vient de la bibliothèque standard.
- Le dossier `Projet_Garage` complet : **le classeur doit rester dans `excel/`**, car les chemins sont relatifs.

## A.2 Première installation (une seule fois)

1. Ouvrir `excel/Garage_Atelier.xlsm` et cliquer sur **Activer le contenu**. Si Windows bloque les macros d'un fichier téléchargé : clic droit sur le fichier, *Propriétés*, cocher **Débloquer**.
2. Autoriser l'accès au projet VBA : *Fichier > Options > Centre de gestion de la confidentialité > Paramètres du Centre de gestion > Paramètres des macros >* cocher **Accès approuvé au modèle d'objet du projet VBA**.
3. `Alt + F8` > **InstallerProjet** > *Exécuter*. La macro crée les trois UserForms (entrée, suivi, facture) et les boutons de la feuille Accueil.
4. Enregistrer (`Ctrl + S`). On peut ensuite décocher l'option de l'étape 2.

> Si `Alt + F8` n'affiche aucune macro : `Alt + F11` > *Fichier > Importer un fichier* > `vba/modules/ModInstallation.bas`, puis reprendre à l'étape 3.

## A.3 Utilisation quotidienne

| Bouton (feuille Accueil) | Ce qu'il fait |
|---|---|
| **1. Nouvelle entrée de véhicule** | ouvre `frmEntree` : immatriculation (format AA-123-AA), véhicule, client, intervention (filtrée par catégorie), date promise. Le prix estimé TTC s'affiche dès le choix de l'intervention. Valider crée l'OR et l'étape Réception. |
| **2. Suivi de l'atelier** | ouvre `frmSuivi` : choisir le véhicule (ou taper une partie de la plaque dans *Rechercher*) ; l'étape suivante est proposée. Choisir le mécanicien, ajuster l'heure, puis *Enregistrer le passage*. Pour facturer, choisir **Facturation** : la fenêtre de facture s'ouvre avec les prix de la feuille Tarifs ; corriger si besoin, puis *Valider la facture* (case *Enregistrer en PDF* cochée : la facture est enregistrée dans `donnees/factures/`). Pour rendre la voiture, choisir **Restitué**. |
| **3. Exporter pour Python** | écrit `donnees/echange/ordres.csv` et `mouvements.csv`. |
| **4. Exporter + générer les pages HTML** | export, puis lancement de `python/main.py`, puis ouverture des 2 pages dans le navigateur. Sur la page Flux, les boutons de filtre n'affichent que les véhicules en retard, à risque ou avec une anomalie. |
| **5. Préparer la démo** | décale toutes les dates des données de test pour qu'elles tombent aujourd'hui et passe `date_reference` à `null` (heure réelle). À faire avant une démo, puis bouton 4. |
| **6. Réinitialiser les données** | Oui : recharge les données de test de `donnees/tests/scenario_demo` et remet `date_reference` à sa date fixe (annule les saisies et le bouton 5). Non : vide l'atelier et passe à l'heure réelle. |

Les messages des formulaires en direct :

- immatriculation en **rouge** tant que le format est faux ;
- alerte si le véhicule a déjà un OR en cours ;
- alerte si la date promise est avant l'entrée ;
- dans le suivi : **BLOQUÉ** si l'étape choisie est l'étape actuelle, **ATTENTION** pour une restitution sans contrôle, sans facturation ou un retour en arrière (une confirmation est demandée) ;
- dans la facture : bouton *Valider* grisé tant que les montants ne sont pas des nombres positifs ;
- heure refusée si elle est dans le futur ou avant le début de l'étape en cours.

## A.4 Générer les pages sans Excel

```
cd Projet_Garage/python
python main.py --ouvrir
python main.py --donnees ../donnees/tests/scenario_anomalies --ouvrir
```

Les pages sont écrites dans `web_output/` : **flux_atelier.html** (état de chaque voiture, étape par étape) et **tableau_de_bord.html** (KPI, graphique, priorités, anomalies). Chaque page a un lien vers l'autre. On peut les ouvrir sur n'importe quel poste ou les partager telles quelles : elles n'ont besoin d'aucun fichier externe.

## A.5 Lire les pages

- Liseré et badge de la carte : statut de **délai** (à l'heure, à risque, en retard, restitué à temps ou en retard).
- Second badge : statut d'**écart** de l'étape en cours (dérive, critique), affiché seulement si l'étape dépasse la tolérance.
- `1.50 / 2.00 h dans l'étape` : temps réel déjà passé sur le temps théorique, en heures d'ouverture.
- `marge +0.00 h` : temps restant entre la fin prévue et la promesse. Une valeur négative signifie un retard.

# Partie B – Guide de maintenance

## B.1 Modifier les paramètres (sans toucher au code)

Tout se règle dans `config/config.json` :

| Besoin | Clé |
|---|---|
| Tolérance de dérive, seuil critique | `regles.tolerance_ecart`, `regles.seuil_critique` (fractions : `0.15` = 15 %) |
| Seuil « à risque » | `regles.seuil_alerte_marge_h` |
| Attente de pièces maximale | `regles.attente_pieces_max_h` |
| Critère du goulot | `regles.critere_goulot` : `retard_cumule` ou `file_attente` |
| Horaires et jours d'ouverture | `calendrier.plages_horaires`, `calendrier.jours_ouvres` (0 = lundi) |
| Temps théoriques | `bareme_heures.<INTERVENTION>.<ETAPE>` (0 = étape non nécessaire) |
| Calcul « à une date fixe » | `date_reference` (mettre `null` pour l'heure réelle) |
| Textes, couleurs, actions proposées | `libelles`, `statuts`, `actions` |

> **Démo** : `date_reference` est fixée au 15/12/2026 10:00 pour que les données de test donnent toujours le même résultat. Pour une utilisation réelle, mettre `"date_reference": null`.

Après une modification : relancer `python main.py`. Vérifier que le JSON reste valide (virgules, guillemets). En cas d'erreur, Python indique la ligne fautive.

## B.2 Modifier les prix

- Prix des pièces HT et heures de main d'œuvre : feuille **Tarifs** (texte bleu).
- Taux horaire HT et TVA : feuille **Referentiel**, paramètres `TauxHoraireHT` et `TauxTVA`, écrits **avec un point** (`0.2` pour 20 %).
- La colonne F de Tarifs recalcule le prix estimé TTC pour contrôle.

Les prix fournis sont **fictifs**.

## B.3 Ajouter une intervention

1. `config.json` : ajouter une entrée dans `bareme_heures` (code, libellé, temps par étape).
2. Excel, feuille **Referentiel** : ajouter le **même code** en colonne D, avec son libellé et sa catégorie (colonnes E et F), sans laisser de ligne vide. Ajouter aussi une ligne dans la feuille **Tarifs** (prix des pièces HT, heures de main d'œuvre).
3. Si un code existe dans Excel mais pas dans `config.json`, Python signale l'OR en anomalie « Intervention absente du barème ».

## B.4 Ajouter un mécanicien ou une étape

- Mécanicien : feuille Referentiel, colonne H.
- Étape : l'ajouter **au même rang** dans Referentiel (colonnes A et B) et dans `config.json` (`etapes`, plus une valeur pour chaque intervention dans `bareme_heures`). Les pages HTML créent automatiquement la nouvelle colonne.

## B.5 Modifier le code

| Partie | Fichiers | Après modification |
|---|---|---|
| VBA | `vba/modules/*.bas`, `vba/userforms/*_code.vba` (encodage ANSI/cp1252) | relancer **InstallerProjet** dans Excel, puis `Ctrl + S` |
| Python | `python/garage/*.py` | `python -m unittest discover -s tests` puis `python -m pycodestyle main.py garage tests` |
| Apparence HTML | `python/garage/templates/style.css` | relancer `main.py` |

Règles à respecter : `Option Explicit` partout, variables typées ; PEP 8 ; fonctions de 25 lignes au plus, avec une docstring ; aucune valeur métier en dur (tout dans `config.json` ou le Referentiel).

## B.6 Format d'échange (ne pas casser)

`ordres.csv` : `num_or;immatriculation;marque;modele;client;code_intervention;date_entree;date_promise;etape_actuelle;statut;date_sortie;commentaire;prix_estime_ttc;montant_pieces_ht;montant_mo_ht;montant_ttc`

`mouvements.csv` : `id;num_or;etape;debut;fin;mecanicien;commentaire`

Dates au format `AAAA-MM-JJ HH:MM`, montants avec un point décimal (`311.40`). Un `montant_ttc` vide signifie « pas encore facturé ». Une `fin` vide signifie que le véhicule est encore dans l'étape. Les en-têtes de la ligne 1 des feuilles OR et Mouvements **sont** ces noms de colonnes : ne pas les renommer.

## B.7 Problèmes fréquents

| Symptôme | Solution |
|---|---|
| « Accès au projet VBA refusé » | option de l'étape A.2.2 |
| Le bouton 4 ouvre une fenêtre « python n'est pas reconnu » | Referentiel, paramètre `CommandePython` : mettre `py` ou le chemin complet de python.exe |
| « Dossier d'échange introuvable » | le classeur a été déplacé hors de `excel/` |
| Tous les véhicules sont en retard | `date_reference` est restée sur une vieille date, ou les données de démo sont anciennes : mettre `null` |
| Accents illisibles dans les pages | le CSV a été réenregistré dans un autre encodage : ajouter cet encodage à `csv.encodages` |

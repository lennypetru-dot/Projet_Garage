---
title: "Cahier des charges – Suivi des véhicules d'un garage"
subtitle: "Projet de programmation Excel/VBA + Python + HTML – TP1"
author: "Lenny Petruzzellis – Noah Da Fonseca – Kilian Poss · ENIM 3A M3"
---

# 1. Contexte

Un garage promet à chaque client une date et une heure de restitution de son véhicule, ainsi qu'un prix. Le chef d'atelier a besoin de savoir à tout moment **où en est chaque voiture**, **lesquelles risquent d'être en retard**, **quelle étape de l'atelier ralentit le travail** et **combien coûte chaque intervention**.

# 2. Objectif

Créer une application qui :

1. enregistre l'**entrée** des véhicules et leur **passage** dans chaque étape de l'atelier (Excel/VBA) ;
2. calcule le **prix** de chaque intervention : pièces et main d'œuvre ;
3. **analyse** les temps et les délais (Python) ;
4. **affiche** les résultats dans **deux pages web** partageables.

Les étapes de l'atelier :

$$
\text{Réception} \rightarrow \text{Diagnostic} \rightarrow \text{Attente pièces} \rightarrow \text{Réparation} \rightarrow \text{Contrôle} \rightarrow \text{Facturation} \rightarrow \text{Restitué}
$$

# 3. Fonctionnalités attendues

**Saisie (Excel/VBA)**

- Formulaire « Entrée » : immatriculation, véhicule, client, type d'intervention, date de restitution promise.
- Formulaire « Suivi » : faire passer un véhicule à l'étape suivante ou le restituer.
- Contrôles de saisie : format d'immatriculation, date promise après l'entrée, étape sautée, restitution sans contrôle ou sans facturation.
- Export des données vers Python (fichiers CSV).

**Facturation (Excel/VBA)**

- Un prix estimé est affiché dès l'entrée du véhicule, à partir du type d'intervention.
- À l'étape Facturation, le formulaire calcule et affiche la facture : prix des pièces et main d'œuvre.
- Les prix des pièces et le taux horaire sont stockés dans une feuille de référence Excel, et non dans le code.
- Le prix est calculé ainsi :
$$
\text{Prix}_{\text{HT}} = \sum \text{prix des pièces} + t_{\text{main d'œuvre}} \times \text{taux horaire}
$$
$$
\text{Prix}_{\text{TTC}} = \text{Prix}_{\text{HT}} \times (1 + \text{TVA})
$$
- Le montant facturé est enregistré avec l'ordre de réparation et exporté vers Python.

**Analyse (Python)**

- Comparer le temps réel de chaque étape au temps prévu :
$$
\text{écart} = \frac{t_{\text{réel}} - t_{\text{prévu}}}{t_{\text{prévu}}}
$$
- Prévoir la fin de chaque réparation et la comparer à la date promise (statut à l'heure, à risque ou en retard).
- Trouver l'étape goulot, c'est-à-dire celle qui fait perdre le plus de temps.
- Calculer le taux de respect des délais :
$$
\text{taux} = \frac{\text{véhicules rendus à temps}}{\text{véhicules rendus}} \times 100
$$
- Signaler les anomalies : étape sautée, dates incohérentes, attente de pièces trop longue.

**Affichage (2 pages HTML)**

- *Flux de l'atelier* : une colonne par étape, une carte par véhicule avec un code couleur.
- *Tableau de bord* : indicateurs (dont le chiffre d'affaires facturé et le montant moyen par intervention), graphique temps prévu / temps réel, liste des actions prioritaires.

# 4. Contraintes techniques

- Au moins 2 UserForms reliés entre eux, avec gestion des événements.
- Un module VBA avec au moins 3 fonctions et 3 procédures paramétrées ; `Option Explicit` partout.
- Python organisé en classes, norme PEP 8, fonctions de 25 lignes au maximum.
- Aucune valeur métier dans le code : temps prévus, seuils et horaires dans `config.json` ; prix des pièces, taux horaire et TVA dans une feuille Excel de référence.
- Délais comptés en heures d'ouverture du garage.
- Projet versionné sur GitHub.

# 5. Outils

Excel + VBA · Python 3 · HTML/CSS · `config.json` · Git/GitHub · PlantUML (diagramme de classes).

# 6. Livrables

Cahier des charges · document de choix · diagramme de classes UML · classeur `.xlsm` · scripts Python et `config.json` · jeux de test · 2 pages HTML · notice d'utilisation · démo-soutenance.

# 7. Planning

| Séance | Objectif |
|---|---|
| TP1 | Cahier des charges validé, outils choisis, dépôt GitHub créé |
| TP2 | Feuilles Excel, UserForms, module VBA, calcul du prix, export CSV |
| TP3 | Classes Python, calculs, 2 pages HTML, diagramme UML |
| TP4 | Tests, corrections, documentation |
| Soutenance | Démonstration complète et questions |

# 8. Répartition

| Partie | Responsable |
|---|---|
| Excel, VBA, UserForms, facturation | Lenny Petruzzellis |
| Python : classes et calculs | Noah Da Fonseca |
| Pages HTML et jeux de test | Kilian Poss |
| GitHub, UML, documentation | les trois |

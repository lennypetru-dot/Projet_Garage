# Suivi des véhicules d'un garage – entrées, sorties et respect des délais

Projet de programmation ENIM 3A – Lenny Petruzzellis, Noah Da Fonseca, Kilian Poss : **Excel/VBA → Python → 2 pages HTML**.

- Saisie et contrôle des entrées, des passages d'étape et de la facturation dans trois UserForms VBA reliés entre eux.
- Calcul du prix (pièces + main d'œuvre) à partir de la feuille Tarifs : estimation à l'entrée, facture à l'étape Facturation.
- Export en CSV, puis analyse en Python orienté objet, paramétrée par `config/config.json` : écarts au temps théorique, marge sur la date promise, étape goulot, anomalies, chiffre d'affaires.
- Génération de deux pages web autonomes et liées entre elles : **flux de l'atelier** et **tableau de bord**.

## Arborescence

```
Projet_Garage/
├── README.md
├── index.html                       redirection pour GitHub Pages
├── .gitignore
├── .github/workflows/tests.yml      tests automatiques à chaque push
├── excel/
│   └── Garage_Atelier.xlsm          Accueil, OR, Mouvements, Referentiel, Tarifs, Facture
├── vba/                             code VBA en texte (versionnable)
│   ├── modules/
│   │   ├── ModAtelier.bas           ≥ 3 Function + ≥ 3 Sub paramétrées
│   │   └── ModInstallation.bas      crée les UserForms et les boutons
│   └── userforms/
│       ├── frmEntree_code.vba       entrée d'un véhicule + prix estimé
│       ├── frmSuivi_code.vba        suivi, recherche par plaque
│       └── frmFacture_code.vba      facture + export PDF
├── python/
│   ├── main.py                      point d'entrée
│   ├── garage/                      paquet : 1 module par responsabilité
│   │   ├── configuration.py   calendrier.py   modeles.py   chargeur.py
│   │   ├── regles.py          analyseur.py    generateur_html.py
│   │   └── templates/style.css, filtres.js
│   └── tests/test_garage.py         15 tests unitaires et de scénarios
├── config/
│   └── config.json                  barème, seuils, horaires, libellés, couleurs
├── donnees/
│   ├── echange/                     ordres.csv + mouvements.csv (export VBA)
│   ├── tests/                       scenario_demo, scenario_nominal, scenario_anomalies
│   └── factures/                    factures PDF
├── web_output/
│   ├── flux_atelier.html
│   └── tableau_de_bord.html
└── docs/
    ├── 01_cadrage_cahier_des_charges.md / .docx
    ├── 02_document_de_choix.md / .docx
    ├── 03_notice_utilisation_maintenance.md / .docx
    ├── guide_fonctionnement_et_demo.md / .pdf
    ├── guide_installation_et_partage.md / .pdf
    ├── images/                      captures des pages
    └── uml/diagramme_classes.puml / .png / .svg
```

## Démarrage rapide

1. Ouvrir `excel/Garage_Atelier.xlsm` et activer les macros.
2. Autoriser l'accès au projet VBA (voir la notice, A.2), puis `Alt+F8` > **InstallerProjet**, puis `Ctrl+S`.
3. Utiliser les boutons de la feuille **Accueil**. Avant une démo : bouton **5. Préparer la démo** puis bouton **4**. Pour revenir aux données de départ : bouton **6** (Oui).

Guide complet : `docs/guide_installation_et_partage.pdf` (installation, GitHub, lien du professeur) et `docs/guide_fonctionnement_et_demo.pdf`.

Sans Excel :

```
cd python
python main.py --ouvrir
python -m unittest discover -s tests
```

## Versionnage (Git) et lien en ligne

Voir `docs/guide_installation_et_partage.pdf` (parties B à D). En résumé : publier le dossier depuis VS Code (*Publish to GitHub*), inviter les deux autres membres, faire un commit explicite à chaque séance (par exemple « Ajout du filtre par immatriculation »). Modifier le code VBA dans `vba/`, puis relancer InstallerProjet.

Les tests tournent automatiquement sur GitHub à chaque push (onglet **Actions**). Le lien pour le professeur est donné par GitHub Pages (Settings > Pages > branche `main`, dossier racine) : `https://<pseudo>.github.io/<depot>/`.

## Données

Toutes les données (véhicules, clients, barème) sont **fictives**. Les calculs de démo sont faits à la date fixée par `date_reference` dans `config.json` (mettre `null` pour l'heure réelle, ce que fait le bouton 5).

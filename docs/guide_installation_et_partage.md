---
title: "Guide d'installation et de partage"
subtitle: "Projet Garage – Excel, Python, GitHub et lien pour le professeur"
author: "Lenny Petruzzellis · Noah Da Fonseca · Kilian Poss — ENIM 3A-M3-B3"
date: "Décembre 2026"
---

# Ce qu'il faut savoir avant de commencer

Ce guide sert à **chaque membre du groupe** pour installer le projet sur son PC, et à **Lenny** pour créer le dépôt GitHub et le lien du professeur.

| Partie | Pour qui | Durée |
|---|---|---|
| A. Installer le projet sur son PC | Tout le monde | 15 min |
| B. Créer le dépôt GitHub | Lenny, une seule fois | 15 min |
| C. Rejoindre le dépôt et travailler à trois | Noah et Kilian, puis tout le monde | 10 min |
| D. Le lien en ligne pour le professeur | Lenny, une seule fois | 5 min |

<div class="encadre">
<b>Règle d'or :</b> garder le dossier <code>Projet_Garage</code> entier, et laisser le classeur dans <code>excel/</code>. Tous les chemins (CSV, Python, config, factures) sont relatifs à ce dossier.
</div>

Il faut un **PC Windows** avec **Excel** (version bureau, pas Excel en ligne : les macros ne fonctionnent pas dans un navigateur). Un PC de l'école peut refuser certaines installations. En cas de blocage, faites l'installation sur votre PC perso.

# A. Installer le projet sur son PC

## A1. Récupérer le dossier

- **Si le dépôt GitHub existe déjà** : suivre la partie C1 (cloner le dépôt).
- **Sinon** : télécharger `Projet_Garage.zip`, faire clic droit > **Extraire tout**, choisir par exemple `Documents`. Ouvrir ensuite le dossier `Projet_Garage` qui contient `README.md`, `excel`, `python`… (après extraction, il y a parfois un dossier dans un dossier).

## A2. Débloquer le classeur

Windows bloque les macros des fichiers venus d'Internet.

1. Dans `excel/`, clic droit sur `Garage_Atelier.xlsm` > **Propriétés**.
2. En bas de l'onglet Général, cocher **Débloquer** (si la case apparaît), puis **OK**.

## A3. Autoriser l'installation des formulaires

À faire **une seule fois** par PC. Cela permet à la macro d'installation de créer les formulaires.

1. Ouvrir Excel > **Fichier** > **Options** > **Centre de gestion de la confidentialité** > bouton **Paramètres du Centre de gestion de la confidentialité**.
2. Dans la liste à gauche, cliquer sur **Paramètres des macros** (attention, pas sur « Barre des messages »).
3. En bas à droite, cocher **Accès approuvé au modèle d'objet du projet VBA**.
4. **OK**, puis **OK**.

## A4. Installer les formulaires et les boutons

1. Ouvrir `excel/Garage_Atelier.xlsm` et cliquer sur **Activer le contenu** dans le bandeau jaune.
2. Appuyer sur **Alt + F8**, choisir **InstallerProjet**, puis **Exécuter**.
3. Le message « Installation terminée » s'affiche : les 3 formulaires et les 5 boutons de la feuille Accueil sont créés.
4. **Ctrl + S** pour enregistrer.

<div class="encadre info">
Si <b>Alt + F8</b> n'affiche aucune macro : <b>Alt + F11</b> > Fichier > <b>Importer un fichier</b> > <code>vba/modules/ModInstallation.bas</code>, puis recommencer l'étape 2.
</div>

## A5. Installer Python

Python s'installe maintenant avec le **Python install manager**.

1. Ouvrir le **Microsoft Store**, chercher **Python Install Manager** et cliquer sur **Installer**. Si le Store ne marche pas : python.org > Downloads > Windows > *Python install manager* > *Installer (MSIX)*.
2. Au premier lancement, un terminal de configuration pose quelques questions (réponse par **y** ou **n**) :
    - question sur les **chemins longs** (plus de 260 caractères) : répondre **n** ;
    - s'il signale un ancien **Python Launcher** : accepter d'ouvrir les applications installées, puis désinstaller *Python Launcher* ;
    - autres questions (aide en ligne…) : répondre **n**.
3. Ouvrir un **nouveau** terminal (menu Démarrer > Terminal) et taper `py list`. Si la liste est vide, taper `py install default`.
4. Vérifier avec `python --version` : la réponse doit être `Python 3.x.x`.

Aucune bibliothèque n'est à installer : le projet n'utilise que ce qui est fourni avec Python.

## A6. Installer Visual Studio Code

1. Télécharger VS Code sur code.visualstudio.com et l'installer.
2. Onglet **Extensions** (Ctrl + Maj + X) : installer **Python** (éditeur Microsoft). Facultatif : **PlantUML**, pour voir le diagramme UML (demande Java).
3. **Fichier > Ouvrir le dossier** > `Projet_Garage`.

## A7. Vérifier que tout marche

1. Dans Excel, feuille Accueil : bouton **4. Exporter + générer les pages HTML**. Une fenêtre noire s'ouvre, puis les 2 pages web s'affichent.
2. Si la fenêtre noire affiche « python n'est pas reconnu » : feuille **Referentiel**, remplacer la valeur de `CommandePython` par `py`, puis réessayer.
3. Dans VS Code, ouvrir un terminal (Ctrl + ù) et taper :

```
cd python
python -m unittest discover -s tests
```

Le résultat attendu est `OK` (15 tests).

# B. Créer le dépôt GitHub (Lenny, une seule fois)

## B1. Créer un compte et installer Git

1. Créer un compte sur **github.com** (Sign up). Noah et Kilian doivent aussi en créer un.
2. Installer **Git pour Windows** depuis git-scm.com (*Install for Windows*), en gardant **toutes les options par défaut**.
3. **Fermer complètement VS Code** et le rouvrir. Dans le terminal, `git --version` doit afficher `git version 2.x`.

<div class="encadre">
Si « git n'est pas reconnu » : Git n'est pas installé, ou VS Code a été ouvert avant l'installation. Sur un PC de l'école sans droits d'administrateur, prendre la version <b>Portable</b> de Git sur la même page, ou passer par un PC perso.
</div>

## B2. Se présenter à Git

Dans le terminal de VS Code, avec ton nom et le mail de ton compte GitHub :

```
git config --global user.name "Lenny Petruzzellis"
git config --global user.email "ton-mail@exemple.fr"
```

## B3. Publier le projet

1. **Fermer Excel** (un fichier ouvert bloque Git).
2. Dans VS Code, avec le dossier `Projet_Garage` ouvert, cliquer sur l'icône **Contrôle de code source** à gauche (trois ronds reliés).
3. Cliquer sur **Publish to GitHub** (Publier sur GitHub) et se connecter à GitHub dans le navigateur qui s'ouvre.
4. Choisir le type de dépôt :
    - **public** si vous voulez le lien gratuit pour le prof (partie D) ;
    - **private** sinon (voir la remarque de la partie D).
5. Garder tous les fichiers cochés et valider.
6. Vérifier sur github.com : les dossiers `excel`, `vba`, `python`, `config`, `donnees`, `web_output`, `docs` et le README doivent apparaître.

## B4. Inviter Noah et Kilian

Sur la page du dépôt : **Settings** > **Collaborators** > **Add people**, puis saisir leur nom d'utilisateur GitHub. Ils reçoivent une invitation par mail et doivent l'accepter.

# C. Rejoindre le dépôt et travailler à trois

## C1. Récupérer le projet (Noah et Kilian)

1. Accepter l'invitation reçue par mail.
2. Installer Git (B1, étapes 2 et 3) et faire B2 avec son propre nom.
3. Dans VS Code : **Fichier > Nouvelle fenêtre**, puis **Cloner le dépôt Git**. Coller l'adresse du dépôt (bouton vert **Code** sur GitHub) et choisir un dossier.
4. Faire ensuite **A2 à A7** sur son PC.

## C2. À chaque séance

Tout se fait dans l'onglet **Contrôle de code source** de VS Code.

| Moment | Action |
|---|---|
| Avant de travailler | **Synchroniser** (flèches en bas à gauche) pour récupérer le travail des autres |
| Après une modification | Écrire un message clair (ex. « Ajout du contrôle de l'immatriculation »), puis **Valider** (commit) |
| Pour partager | **Synchroniser** à nouveau (push) |

Faites des **petits commits réguliers** à chaque séance : le sujet les note. Ne recréez jamais un faux historique.

## C3. Règles pour ne rien perdre

<div class="encadre">
<b>Le classeur <code>.xlsm</code> ne se fusionne pas.</b> Si deux personnes le modifient en même temps, l'une perd son travail. Avant de toucher au classeur, prévenez les autres, faites une synchronisation, et poussez dès que vous avez fini.
</div>

- **Code VBA** : modifier les fichiers de `vba/` dans VS Code (ils se fusionnent bien), puis relancer **InstallerProjet** dans Excel et Ctrl + S.
- **Python** : modifier les fichiers de `python/garage/`, puis lancer les tests avant de pousser.
- **Seuils et textes** : seulement dans `config/config.json`.
- **Prix** : seulement dans la feuille **Tarifs** (et le taux horaire et la TVA dans **Referentiel**).
- Les fichiers `.bas` et `.vba` sont encodés pour Windows (accents parfois mal affichés dans VS Code). C'est normal : **ne pas les réenregistrer en UTF-8**, sinon l'import VBA casse les accents.

## C4. Les tests automatiques

À chaque push, GitHub relance automatiquement la vérification PEP 8, les 15 tests et la génération des pages (fichier `.github/workflows/tests.yml`). Le résultat est visible dans l'onglet **Actions** du dépôt : une **coche verte** veut dire que tout passe, une **croix rouge** qu'il faut corriger avant la démo.

# D. Le lien en ligne pour le professeur

Le professeur **consulte** les deux pages web avec un lien. La saisie des données se fait par le groupe et elle est montrée en direct pendant la démo.

## D1. Activer GitHub Pages

1. Sur github.com, dans le dépôt : **Settings** > **Pages**.
2. Dans **Build and deployment** : *Source* = **Deploy from a branch**, *Branch* = **main** et **/ (root)**, puis **Save**.
3. Une à deux minutes plus tard, GitHub affiche l'adresse du site, du type :

```
https://ton-pseudo.github.io/Projet_Garage/
```

C'est **ce lien** qu'on envoie au professeur. Le fichier `index.html` à la racine du projet l'amène directement sur la page Flux, et chaque page a un lien vers l'autre.

<div class="encadre info">
Avec un compte GitHub gratuit, GitHub Pages ne fonctionne que sur un dépôt <b>public</b>. Sur un dépôt privé, il faut le plan GitHub Pro, qui est normalement offert aux étudiants via le GitHub Student Developer Pack (à vérifier avec votre compte). Dans les deux cas, <b>la page publiée est visible par toute personne qui a le lien</b> : les données du projet sont fictives, ce n'est donc pas un problème.
</div>

## D2. Mettre la page à jour

La page en ligne montre le **dernier traitement envoyé** sur GitHub. Pour la mettre à jour :

1. Saisir les données dans Excel.
2. Cliquer sur le bouton **4** (les fichiers de `web_output/` sont régénérés).
3. Dans VS Code : **Valider** puis **Synchroniser**.
4. Attendre une à deux minutes, puis recharger le lien.

## D3. Ce que le professeur peut faire

| Il peut | Comment |
|---|---|
| Voir les 2 pages et les filtres | Le lien GitHub Pages |
| Lire le code et les documents | Le dépôt GitHub (si vous l'avez invité ou si le dépôt est public) |
| Tester le classeur | Télécharger le dépôt et suivre la partie A sur son PC |

# Problèmes fréquents

| Symptôme | Solution |
|---|---|
| Bandeau rouge « Risque de sécurité » | Propriétés du fichier > Débloquer (A2) |
| « Accès au projet VBA refusé » | A3 : Paramètres des macros > Accès approuvé au modèle d'objet du projet VBA |
| Aucune macro dans Alt + F8 | Importer `vba/modules/ModInstallation.bas` (encadré de A4) |
| « python n'est pas reconnu » | Referentiel : `CommandePython` = `py` |
| « git n'est pas reconnu » | Installer Git puis fermer et rouvrir VS Code (B1) |
| « Dossier d'échange introuvable » | Le classeur a été sorti du dossier `excel/` |
| Toutes les voitures sont en retard | Bouton **5**, réponse **Oui** (remet la date fixe des calculs), puis bouton **4** |
| Revenir aux données de départ | Bouton **5**, réponse **Oui**, puis bouton **4** |
| Erreur 52 au lancement de InstallerProjet (dossier OneDrive) | Prendre la dernière version du dépôt : elle retrouve le dossier local de OneDrive |
| La page en ligne ne change pas | Commit et synchronisation faits ? Attendre 2 minutes, puis recharger (Ctrl + F5) |
| Conflit Git sur le `.xlsm` | Garder la version de la personne qui a le plus travaillé, et refaire l'autre saisie (C3) |

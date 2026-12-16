"""Paquet garage : suivi des véhicules d'un atelier et respect des délais.

Modules :
    configuration   lecture de config.json
    calendrier      calcul en heures d'ouverture
    modeles         objets métier (OrdreReparation, Mouvement, Anomalie)
    chargeur        lecture des fichiers d'échange produits par Excel/VBA
    regles          règles métier (écarts, marges, anomalies)
    analyseur       analyse de l'atelier (statuts, goulot, KPI, priorités)
    generateur_html génération des deux pages HTML
"""

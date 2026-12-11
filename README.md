# LEONI — Production Intelligence

Lancer : `python -m pip install -r requirements.txt` puis `python -m streamlit run app.py`.

Conserver `logo.png` à côté de `app.py`. Les six onglets gardent leur ordre. Le scénario Normal est verrouillé ; le scénario personnalisé est appliqué explicitement. La sélection des matricules calcule automatiquement le nombre d’absents. Le calendrier accepte toute date, mais ne crée pas de pointage fictif. Les transferts manuels et la gamme validée restent disponibles ; les suggestions théoriques et l’optimisation automatique ont été retirées de l’interface. Les compétences de démonstration sont fictives ; valider sur le terrain. Les calculs et exports de Prestige sont conservés.


Édition Confort : les paramètres du scénario sont saisis dans Capacité. Appliquer, ouvrir Charge des postes, équilibrer et valider, puis revenir à Capacité pour les résultats. Le pointage opérationnel reste dans Affectation. Les changements de scénario appliqués invalident la validation de charge. Texte agrandi et largeur fluide.

## Édition Studio
Logo blanc transparent dans la navigation, tableau de bord allégé, cartes de charge avant/après. Les pourcentages correspondent au temps de charge par opérateur divisé par le takt nominal ; le trait matérialise 100 %.

## Édition Dynamique
Un seul Yamazumi dans Charge des postes. Tableau avant/après avec barres de charge et seuil de 100 %, recalculé à chaque transfert simulé ou modification de gamme appliquée. Le tableau de bord conserve son profil de charge, sans second Yamazumi. Les modifications invalident la revue de charge avant le calcul final de capacité.


## Correction capacité
Calcul immédiat sur la gamme appliquée, avant revue éventuelle. Besoin total, heures déjà prévues et reste à ajouter. Le bouton applique le complément. Une absence non couverte bloque le calcul.

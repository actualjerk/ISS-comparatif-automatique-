# ISS communal d’Île-de-France

Comparer jusqu’à quatre communes, choisir les dimensions et les variables, modifier les poids, simuler une valeur et consulter le détail des scores sur 100. Le radar, les tableaux et les exports CSV et JSON fonctionnent dans le navigateur.

## Intégration dans GitHub et Streamlit

1. Décompresser l’archive sur l’ordinateur.
2. Dans un dépôt GitHub **privé**, placer `app.py` et `requirements.txt` au même niveau, à la racine du dépôt. Le reste est facultatif. Aucun fichier Excel ni lien Google Drive n’est nécessaire.
3. Pour héberger l’application avec Streamlit, sélectionner ce dépôt, sa branche et `app.py` comme fichier principal. Choisir Python 3.12 pour reproduire l’environnement testé.
4. Si l’application est hébergée, restreindre aussi son accès aux seules personnes autorisées. Le code ne contient pas de système de connexion. Toute personne pouvant ouvrir l’application peut consulter les données intégrées.

## Lancer sur son ordinateur

Depuis un terminal dans le dossier décompressé, avec Python 3.12 :

```sh
python -m pip install -r requirements.txt
python -m streamlit run app.py --server.address 127.0.0.1
```

Sous Windows, remplacer `python` par `py` si nécessaire. Pour arrêter le serveur, utiliser Ctrl+C dans le terminal.

**Sans installation :** ouvrir `hors_ligne/index.html` dans un navigateur récent. Il s’agit d’une copie autonome de l’interface qui ne nécessite ni serveur ni compte. Pour la régénérer après modification du code, exécuter `python app.py --export-html` dans un dossier où créer ou remplacer `index.html`. Cette commande ne nécessite pas Streamlit.

## Utilisation

- Rechercher une commune par son nom ou son code INSEE. Pour en remplacer une, cliquer sur la croix près de son nom.
- Ouvrir « Dimensions à inclure » puis « Variables et valeurs observées » pour personnaliser la comparaison. Les mêmes choix s’appliquent aux quatre communes. Une valeur saisie est signalée comme une simulation.
- Dans « Résultats », agrandir le radar ou consulter le détail des calculs. Pour comparer à composition identique, cliquer sur « Retenir les variables renseignées partout ». « Annuler » rétablit la sélection précédente.
- Dans « Exporter les résultats », télécharger un CSV ou enregistrer une exploration en JSON. Pour changer de navigateur ou d’appareil, utiliser ce fichier JSON : les choix locaux ne sont pas synchronisés.

## Données et méthode

1 267 communes, données de 2021, géographie communale au 1er janvier 2024. Parmi elles, 466 disposent des 12 variables documentées. Les 3 variables d’environnement sans observation ne servent qu’aux simulations ; cette dimension est désactivée initialement.

Les bornes franciliennes P5 et P95 restent fixes quelle que soit la sélection. Pour une variable favorable, le score est 100 × (valeur − P5) / (P95 − P5). Pour une variable défavorable, c’est 100 × (P95 − valeur) / (P95 − P5). Les scores sont bornés entre 0 et 100.

La moyenne pondérée des variables renseignées donne le score de chaque dimension. Le score global est la moyenne pondérée des dimensions calculables. Les poids nuls et valeurs absentes sont exclus. Un résultat incomplet est signalé, sans remplacer les données manquantes par des zéros. Si aucune dimension n’est calculable, aucun score n’est affiché.

## Modifier le programme

Le fichier Python contient le référentiel lisible (`REFERENTIEL`), le calcul en JavaScript (`MOTEUR_JS`), les menus et le radar (`INTERFACE_JS`), la structure et les styles (`PAGE_HTML`, `STYLES_CSS`), puis le lancement Streamlit. Les données communales et les polices IBM Plex Sans (licence SIL OFL 1.1 incluse) sont compressées à la fin du fichier. La fonction Python `charger_donnees()` renvoie les données décompressées. Après une modification des seuils, mettre aussi à jour le tableau de référence et le rapport de validation.

## Repères de validation

Les 15 contrôles du moteur ont réussi, dont la comparaison aux fonctions Python de référence pour les 1 267 profils, avec une tolérance de 0,000000001 point. Le jeu de comparaison suivant a été vérifié dans Streamlit :

| Commune | Variables disponibles | Score initial | Avec les 10 variables communes |
|---|---:|---:|---:|
| Massy | 12/12 | 54,69 | 52,64 |
| Montesson | 12/12 | 54,38 | 56,28 |
| Montcourt-Fromonville | 11/12 | 74,10 | 69,53 |
| Obsonville | 10/12 | 52,72 | 52,72 |

Les données et les calculs sont repris du référentiel fourni. Ces contrôles vérifient la fidélité au programme de référence, sans constituer un audit indépendant de chaque source statistique.

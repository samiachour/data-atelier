# Data Atelier

Application web locale pour importer des fichiers CSV/Excel, explorer les données, associer les colonnes source à un schéma cible, appliquer des transformations simples et exporter le résultat.

## Installation

Python 3.11 ou supérieur est recommandé.

```powershell
cd data_transformer
py -3 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

## Démarrage

```powershell
python app.py
```

Ouvrez ensuite <http://127.0.0.1:5000>. Pour configurer la clé de session Flask, définissez la variable d’environnement `FLASK_SECRET_KEY` avant le démarrage. Sans cette variable, une clé aléatoire valable pour le processus est créée.

## Utilisation

1. Chargez un fichier `.xlsx`, `.xls` ou `.csv` (16 Mo maximum).
2. Consultez le nombre de lignes/colonnes, les types détectés et l’aperçu.
3. Définissez les noms cibles dans l’interface (un nom par ligne) ou chargez un fichier de schéma dont la première colonne contient les noms cibles.
4. Enregistrez le schéma, puis affectez chaque colonne source à une cible. Laissez une cible vide pour ne pas utiliser cette source.
5. Choisissez une transformation facultative : espaces, casse, format titre, conversion numérique ou conversion de date.
6. Prévisualisez le résultat et téléchargez-le en Excel ou CSV.

La recherche filtre l’aperçu affiché. Cliquez sur un en-tête pour trier cet aperçu. L’export contient toutes les lignes. Les cibles non alimentées sont signalées et laissées vides.

## Sécurité et limites

- L’application écoute uniquement sur `127.0.0.1` par défaut et n’utilise pas `debug=True`.
- La taille maximale de requête est limitée à 16 Mo; les extensions sont vérifiées avant lecture.
- Les fichiers sont traités en mémoire et ne sont pas écrits sur disque. La session et ses données disparaissent au redémarrage du serveur.
- Un jeton CSRF protège les formulaires.
- La sortie CSV préfixe d’une apostrophe les cellules textuelles qui pourraient être interprétées comme des formules par un tableur. L’export Excel désactive l’interprétation des chaînes comme formules.
- Le stockage en mémoire est adapté à une utilisation locale ou à une démo mono-processus, pas à un déploiement multi-worker. Pour un déploiement partagé, prévoir un stockage de session adapté, une authentification, un quota utilisateur et une politique de nettoyage.
- Les conversions numériques et de dates transforment les valeurs invalides en valeurs manquantes; vérifier l’aperçu avant export.

## Tests

```powershell
python -m unittest discover -s tests -v
```

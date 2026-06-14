# Interface HTML — Guide achat véhicules

Interface locale pour configurer et lancer le scraping depuis une page HTML.

## Lancer localement

```bash
cd dashboard_dash_guide_achat
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python app.py
```

Ouvrir ensuite : http://127.0.0.1:8050

## Paramètres disponibles

- Source : `leboncoin` ou `lacentrale`.
- Fichier Excel de sortie.
- Nombre maximum d'annonces par modèle.
- Type vendeur Leboncoin : tous, particuliers ou professionnels.
- Mode navigateur visible ou invisible.
- Chemin optionnel vers Brave/Chrome.
- Mode test sans écriture Excel.
- Mode `Depuis Excel` pour régénérer les analyses sans scraper.
- Liste complète des modèles : marque, modèle, énergie, années, kilométrage, prix max et cote de référence.

Les logs s'affichent dans la page pendant l'exécution. À la fin, les liens de téléchargement de l'Excel, du CSV et du dashboard HTML généré apparaissent si les fichiers existent.

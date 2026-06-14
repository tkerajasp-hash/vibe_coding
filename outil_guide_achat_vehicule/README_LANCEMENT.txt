OUTIL GUIDE ACHAT VEHICULE - SCRAPING LEBONCOIN

Ce dossier contient les fichiers necessaires pour lancer l'interface sur un autre ordinateur.

Fichiers importants :
- app.py : interface web locale
- leboncoin_guide_achat_vehicule.py : scraper
- requirements.txt : dependances Python
- tke_guide_achat_vehicule_leboncoin_detail.xlsx : fichier Excel par defaut
- tke_guide_achat_vehicule_leboncoin_detail.csv : export CSV par defaut
- tke_guide_achat_vehicule_leboncoin_detail.html : dashboard HTML par defaut
- lancer_windows.bat : lancement sur Windows
- lancer_mac.command : lancement sur macOS
- lancer_linux.sh : lancement sur Linux

Prerequis sur le PC :
- Python 3 installe
- Google Chrome, Brave ou Chromium installe
- Connexion internet pour installer les dependances au premier lancement et scraper

Lancement Windows :
1. Double-cliquer sur lancer_windows.bat
2. Attendre l'installation des dependances au premier lancement
3. Le navigateur s'ouvre sur http://127.0.0.1:8050

Lancement macOS :
1. Double-cliquer sur lancer_mac.command
2. Si macOS bloque le fichier, clic droit > Ouvrir, ou lancer dans Terminal :
   chmod +x lancer_mac.command
   ./lancer_mac.command

Lancement Linux :
1. Dans un terminal :
   chmod +x lancer_linux.sh
   ./lancer_linux.sh

Utilisation :
- Choisir les parametres dans la page web.
- Modifier/ajouter/supprimer les modeles a scraper.
- Cliquer sur "Lancer le scraping".
- Les logs apparaissent dans la page.
- A la fin, les liens Excel et HTML generes apparaissent.
- A la fin, les liens Excel, CSV et HTML generes apparaissent.

Important :
Un fichier HTML seul ne peut pas lancer Python directement. Cet outil lance donc une petite application locale sur le PC, accessible seulement depuis http://127.0.0.1:8050.

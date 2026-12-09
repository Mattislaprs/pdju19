TABLEAU DE BORD FOOTBALL — PDJ U19N
====================================

Ce dossier contient une première version d'un tableau de bord interactif construit
avec Python, Streamlit et Plotly. Le classeur fourni sert de source de données.
Le tableau de bord ne modifie pas le classeur Excel.

CONTENU
-------
app.py                              Application du tableau de bord
PDJ_U19N_Rapport_amelioré.xlsx      Classeur source fourni
requirements.txt                    Bibliothèques Python nécessaires

LANCEMENT SOUS WINDOWS
----------------------
1. Installe Python 3 depuis https://www.python.org/downloads/ (cocher « Add Python to PATH »).
2. Ouvre le dossier décompressé dans l'Explorateur de fichiers.
3. Clique dans la barre d'adresse, tape cmd puis appuie sur Entrée.
4. Dans la fenêtre noire, saisis ces commandes l'une après l'autre :

   py -m venv .venv
   .venv\Scripts\activate
   py -m pip install -r requirements.txt
   streamlit run app.py

Le navigateur s'ouvre avec le tableau de bord. Pour arrêter l'application,
reviens dans la fenêtre noire et appuie sur Ctrl+C.

LANCEMENT SOUS MAC
------------------
1. Installe Python 3 depuis https://www.python.org/downloads/ si besoin.
2. Dans Finder, ouvre le dossier décompressé. Clic droit dans le dossier,
   puis « Nouveau terminal dans le dossier » (ou ouvre Terminal et déplace-toi
   dans le dossier avec la commande cd).
3. Saisis ces commandes l'une après l'autre :

   python3 -m venv .venv
   source .venv/bin/activate
   python3 -m pip install -r requirements.txt
   streamlit run app.py

Le navigateur s'ouvre avec le tableau de bord. Pour arrêter l'application,
reviens dans Terminal et appuie sur Ctrl+C.

UTILISATION
-----------
- La barre latérale permet de sélectionner un ou plusieurs matchs.
- Pour utiliser un classeur mis à jour, importe le fichier .xlsx dans la barre
  latérale. Il doit contenir la feuille « J1 > J7 » et ses colonnes de synthèse.
- Les quatre onglets reprennent les quatre parties : Pressing, Relations M/A,
  Centres et CPA défensifs.
- Les cartes de terrain affichent les volumes par zone. Les flèches de Relations
  M/A gardent les rôles d'origine, la direction et le volume des passes; leur
  emplacement est schématique, car le classeur ne donne pas la position exacte
  des receveurs.

LIMITES DES DONNÉES ACTUELLES
----------------------------
- Le classeur ne contient pas l'identité des joueurs destinataires des passes.
- Les CPA défensifs ne comportent pas de zone de terrain : l'onglet montre donc
  les volumes et issues à côté d'un terrain neutre, sans inventer des positions.
- La synthèse fournie couvre J1 à J7. Le match FCSM J8 partiel n'y figure pas.

DÉPANNAGE
---------
- Si « streamlit » n'est pas reconnu, ferme et rouvre le terminal, puis active
  l'environnement avec .venv\Scripts\activate (Windows) ou
  source .venv/bin/activate (Mac) avant de relancer streamlit run app.py.
- Vérifie que le classeur source est dans le même dossier que app.py, ou importe
  une copie mise à jour par la barre latérale.

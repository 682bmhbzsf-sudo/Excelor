# Changelog

Tous les changements notables de **Mini-Excel** sont documentés dans ce fichier.

Le format est basé sur [Keep a Changelog](https://keepachangelog.com/fr/1.1.0/),
et ce projet adhère au [Versionnage Sémantique](https://semver.org/lang/fr/).

## [Non publié]

### 📦 Distribution
- Script `packaging/build_deb.sh` : construction d'un **paquet Debian
  `mini-excel_1.1.0_all.deb`** (application sous `/opt/mini-excel`, lanceur
  `/usr/bin/mini-excel`, raccourci menu des applications + icône, venv créé
  à l'installation, dépendances système déclarées).
- La **landing page est embarquée dans le paquet .deb** : consultable hors
  ligne via Aide → Site web du projet.
- Le bouton « Télécharger » de la landing page pointe désormais vers le
  paquet de la release GitHub v1.1.0.

### 🧭 Interface
- **Aide → Site web du projet…** : la landing page de présentation est désormais
  **embarquée dans l'application** (`mini_excel/landing/`) et servie localement
  par un mini-serveur HTTP intégré — ouverture dans le navigateur sans
  connexion Internet. Repli automatique sur le dépôt GitHub si la page
  embarquée est absente.

## [1.1.0] — 2026-12-10

Version « accessibilité & confort » : onboarding, icônes, documentation et
paramètres intégrés.

### 🧭 Onboarding & accessibilité
- Écran de **premier lancement** avec mentions légales : l'utilisateur est
  informé qu'il reste **seul responsable des données** saisies dans
  l'application ; l'acceptation est persistée (`~/.local/share/Mini-Excel/onboarding.json`).
- Bouton **« Installer l'application »** (onboarding + menu Aide) : ajoute le
  lanceur au bureau et au menu des applications via `packaging/install_debian.sh`.
- **Infobulles en français** sur chaque champ de saisie et contrôle de tous
  les écrans : dialogues Format, CSV, PDF, Tri, Filtre, Recherche, Doublons,
  Graphique, MFC, Catalogue de fonctions, Historique des commandes, Macros,
  barre de formule, onglets, panneau des graphiques et barre d'outils.

### 🖥️ Interface
- **Menu hamburger ☰** dans la barre d'outils : toutes les fonctionnalités
  regroupées par catégorie (réutilise les menus existants, synchronisé automatiquement).
- **Icônes** sur chaque menu, sous-menu et action (icônes du thème système,
  avec glyphe coloré dessiné en secours) ; barre d'outils passée en boutons
  icônes seuls, façon LibreOffice.
- **Documentation complète intégrée** (Aide → Documentation complète, F1) :
  14 sections, sommaire latéral et recherche.
- **Paramètres système** (Aide → Paramètres système…) : version, date de la
  version courante, date de sortie, date de la dernière vérification (avec
  contrôle des dépendances contre `requirements.txt`) et liste des
  bibliothèques open source avec leurs licences.

### 📚 Documentation projet
- README enrichi : logo, badges, captures d'écran générées
  (`docs/screenshots/`), section installation débutants.
- CONTEXT et CHANGELOG mis à jour ; version affichée 1.1.0.

## [1.0.0] — 2026-12-10

Version initiale finalisée : tableur de bureau autonome pour Linux Debian 13.

### 🧱 Socle fonctionnel
- Fenêtre PySide6 avec grille `QTableView` + `QAbstractTableModel` et stockage clairsemé (*sparse*).
- Saisie typée des cellules, multi-feuilles avec onglets.
- Format natif `.mxl` (ZIP + JSON atomique).

### 🧮 Moteur de formules
- Parseur AST récursif descendant en Python pur, **sans `eval()`**.
- 14 fonctions avec alias anglais (`SOMME`/`SUM`, `MOYENNE`/`AVERAGE`, `SI`/`IF`, `SOMME.SI`/`SUMIF`, `NB.SI`/`COUNTIF`, `ARRONDI`/`ROUND`, `AUJOURDHUI`/`TODAY`, `CONCAT`/`CONCATENER`, etc.).
- Références relatives, absolues (`$A$1`), mixtes, plages (`B2:B10`) et inter-feuilles (`'Feuille 2'!A1`).
- Graphe de dépendances incrémental avec recalcul ciblé.
- Erreurs gérées : `#DIV/0!`, `#REF!`, `#NOM?`, `#VALEUR!`, `#SYNTAXE!`, `#CIRC!`, `#ARG!`.

### 🎨 Présentation
- Polices, couleurs, bordures et alignements.
- Formats monétaire, pourcentage, date et personnalisés.

### 📂 Compatibilité bureautique
- Import/export `.xlsx` via OpenPyXL, avec traduction des formules et formats.
- Import/export `.csv`.
- Export `.pdf`, aperçu avant impression et impression.

### 📈 Fonctions avancées
- Tri cohérent par ligne (alphabétique ou numérique).
- Filtres par colonne, recherche (`Ctrl+F`) et dédoublonnage.
- Graphiques Matplotlib intégrés aux feuilles : Colonnes, Barres, Courbes, Secteurs.
- Règles de mise en forme conditionnelle (MFC).

### 🚀 Finalisation
- Annuler/Rétablir multi-niveaux (`Ctrl+Z` / `Ctrl+Y`, jusqu'à 50 actions) couvrant saisies, mises en forme, fusions, tris, doublons, graphiques et feuilles.
- Copier / Couper / Coller de plages (`Ctrl+C` / `Ctrl+X` / `Ctrl+V`) avec décalage relatif des formules et compatibilité TSV système.
- Déplacement de plage par `Alt + Glisser-déposer`.
- Fusion / scission de plages rectangulaires, persistantes dans `.mxl`.
- Sauvegarde automatique toutes les 60 secondes (`~/.local/share/Mini-Excel/recovery`) avec récupération après arrêt brutal.
- Intégration bureau Debian 13 : lanceur Freedesktop `.desktop`, icône SVG, script d'installation `install_debian.sh`.
- Suite de tests automatisés : 6 modules, 53 tests (`python3 -m unittest discover -s mini_excel/tests`).

[1.1.0]: https://github.com/682bmhbzsf-sudo/Excelor/releases/tag/v1.1.0
[1.0.0]: https://github.com/682bmhbzsf-sudo/Excelor/releases/tag/v1.0.0

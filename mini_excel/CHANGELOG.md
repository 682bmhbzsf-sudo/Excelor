# Changelog

Tous les changements notables de **Mini-Excel** sont documentés dans ce fichier.

Le format est basé sur [Keep a Changelog](https://keepachangelog.com/fr/1.1.0/),
et ce projet adhère au [Versionnage Sémantique](https://semver.org/lang/fr/).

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

[1.0.0]: https://github.com/682bmhbzsf-sudo/Excelor/releases/tag/v1.0.0

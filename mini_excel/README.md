# Mini-Excel

Tableur de bureau autonome, léger et modulaire écrit en **Python 3** et **PySide6**, conçu prioritairement pour **Linux Debian 13**.

---

## État d'avancement

### Étape 1 : Socle fonctionnel (implémentée)
- Fenêtre principale PySide6 avec barre de menus, barre d'outils, barre de formule, grille `QTableView` + `QAbstractTableModel` et barre d'état.
- Modèle de données clairsemé (*sparse*) capable de gérer plusieurs milliers de lignes sans surcharge mémoire.
- Saisie et typage automatique des cellules (vide, entier, flottant, booléen, date, texte, chaîne de formule brute).
- Gestion multi-feuilles complète : ajouter, renommer, dupliquer, supprimer, réordonner par glisser-déposer.
- Redimensionnement des colonnes et des lignes avec persistance.
- Insertion et suppression de lignes et de colonnes avec décalage cohérent des données.
- Format natif `.mxl` (archive ZIP structurée contenant `manifest.json` et `sheets/sheet_*.json`) avec sauvegarde atomique.
- Indicateur de modifications non enregistrées (`*`) et confirmation à la fermeture.
- Raccourcis clavier de base : `Ctrl+N`, `Ctrl+O`, `Ctrl+S`, `Ctrl+Maj+S`, `Suppr`, `F2`.

### Fonctionnalités prévues aux étapes suivantes (non encore implémentées)
- **Étape 2** : Moteur de formules indépendant (sans `eval()`), références relatives/absolues/mixtes, dépendances et recalcul ciblé.
- **Étape 3** : Mise en forme complète (polices, couleurs, bordures, alignements, formats monétaires/pourcentage/date).
- **Étape 4** : Import/export XLSX (OpenPyXL), CSV et export PDF / impression.
- **Étape 5** : Tri, filtres, recherche (`Ctrl+F`), suppression de doublons, graphiques Matplotlib, mise en forme conditionnelle.
- **Étape 6** : Annuler/Rétablir (`Ctrl+Z`/`Ctrl+Y`), copier/couper/coller de plages, sauvegarde automatique, récupération et lanceur Debian (`.desktop`).

---

## Architecture du projet

```text
mini_excel/
├── main.py                  # Point d'entrée de l'application PySide6
├── requirements.txt         # Dépendances Python (Étape 1)
├── README.md                # Documentation d'installation et d'utilisation
├── core/                    # Logique métier pure (indépendante de Qt)
│   ├── __init__.py
│   ├── cell.py              # Représentation d'une cellule et typage des saisies
│   ├── worksheet.py         # Feuille de calcul clairsemée (lignes/colonnes)
│   └── workbook.py          # Classeur et gestion multi-feuilles
├── fileio/                  # Entrées/sorties et formats de fichiers
│   ├── __init__.py
│   └── native_format.py     # Lecture/écriture du format natif .mxl (ZIP + JSON)
├── ui/                      # Interface graphique PySide6
│   ├── __init__.py
│   ├── spreadsheet_model.py # Modèle QAbstractTableModel connecté à Worksheet
│   ├── spreadsheet_view.py  # Vue QTableView et interactions clavier/en-têtes
│   ├── formula_bar.py       # Barre d'adresse de cellule et d'édition directe
│   ├── sheet_tabs.py        # Onglets multi-feuilles et menu contextuel
│   └── main_window.py       # Fenêtre principale, menus, barre d'outils et statut
└── tests/                   # Tests automatisés (pytest / unittest)
    ├── __init__.py
    └── test_step1_core.py
```

---

## Installation sur Debian 13

### 1. Prérequis système
```bash
sudo apt update
sudo apt install -y python3 python3-venv python3-pip libegl1 libxkbcommon-x11-0 libxcb-cursor0
```

### 2. Environnement virtuel et dépendances Python
```bash
cd mini_excel
python3 -m venv .venv
source .venv/bin/activate
pip install --upgrade pip
pip install -r requirements.txt
```

---

## Lancement

Depuis le dossier parent contenant `mini_excel/` (avec l'environnement virtuel activé) :
```bash
python3 -m mini_excel.main
```

Ou en ouvrant directement un fichier `.mxl` :
```bash
python3 -m mini_excel.main chemin/vers/classeur.mxl
```

---

## Tests automatisés

Avec `pytest` :
```bash
pytest -v mini_excel/tests
```

Sans dépendance externe (via la bibliothèque standard) :
```bash
python3 -m unittest discover -s mini_excel/tests -v
```

# Contexte projet — Mini-Excel

> Ce document donne le contexte du projet : objectifs, conventions, architecture et commandes utiles.
> Il complète le [README](README.md) et l'historique des versions est dans le [CHANGELOG](CHANGELOG.md).

## 🎯 Objectif

**Mini-Excel** est un tableur de bureau local pour **Linux Debian 13**, écrit en **Python 3.11+** avec **PySide6 (Qt6)**. Il vise un usage quotidien **sans connexion Internet obligatoire**, avec une compatibilité bureautique réelle (`.xlsx`, `.csv`, `.pdf`).

## 🧭 Principes de conception

- **Sécurité avant tout** : le moteur de formules est un parseur AST récursif descendant en Python pur. **`eval()` est interdit** dans tout le code d'évaluation.
- **Séparation stricte UI / logique métier** : le paquet `core/` ne doit contenir **aucune dépendance Qt**. L'interface (`ui/`) ne contient pas de logique de calcul.
- **Persistance atomique** : le format natif `.mxl` est un ZIP contenant du JSON, écrit de manière atomique pour éviter la corruption.
- **Stockage clairsemé** : seules les cellules non vides sont stockées ; la grille est virtualisée via `QTableView` + `QAbstractTableModel`.
- **Historique réversible** : toute action utilisateur destructrice (saisie, mise en forme, fusion, tri, suppression de doublons, graphique, feuille) passe par le système Annuler/Rétablir (50 niveaux).
- **Langue** : interface, documentation et fonctions de formules en français, avec alias anglais pour les fonctions (`SOMME`/`SUM`, `SI`/`IF`…).
- **Accessibilité débutants** : chaque champ de chaque écran porte une infobulle française explicative ; les icônes (thème système, glyphe dessiné en secours) accompagnent tous les menus ; le menu hamburger ☰ regroupe les fonctionnalités par catégorie.
- **Onboarding & mentions légales** : au premier lancement, un écran de bienvenue (`ui/onboarding.py`) présente les mentions légales — l'utilisateur reste seul responsable des données qu'il saisit — et exige leur acceptation (persistée dans `~/.local/share/Mini-Excel/onboarding.json`) ; il propose aussi d'installer l'application (lanceur bureau via `packaging/install_debian.sh`).

## 🏗️ Architecture

```text
mini_excel/
├── main.py                  Point d'entrée PySide6
├── core/                    Logique métier (sans Qt)
│   ├── cell.py              Cellule, typage, erreurs
│   ├── worksheet.py         Feuille clairsemée (fusions, filtres, MFC, graphiques)
│   ├── workbook.py          Classeur & coordonnées Excel
│   ├── formula_parser.py    Lexer + parseur AST sécurisé
│   ├── formula_engine.py    Registre extensible & 14 fonctions
│   ├── calculation.py       Graphe de dépendances & recalcul ciblé
│   ├── style.py             Styles & formatage numérique/date
│   ├── conditional_format.py Règles de mise en forme conditionnelle
│   ├── data_tools.py        Tri, filtres, recherche, doublons
│   ├── clipboard.py         Copier/Couper/Coller & décalage de formules
│   └── history.py           Annuler / Rétablir
├── charts/chart_manager.py  Modèles de graphiques & rendu Matplotlib
├── fileio/                  Persistance & interopérabilité
│   ├── native_format.py     Format .mxl (ZIP + JSON atomique)
│   ├── autosave.py          Sauvegarde auto & récupération
│   ├── xlsx_helpers.py      Traduction formules/formats Excel
│   ├── import_xlsx.py / export_xlsx.py   OpenPyXL
│   ├── csv_handler.py       Import/Export CSV
│   └── pdf_export.py        Export PDF, aperçu & impression
├── ui/                      Interface PySide6
│   ├── spreadsheet_model.py QAbstractTableModel
│   ├── spreadsheet_view.py  QTableView (fusions, menu contextuel, Alt+glisser)
│   ├── cell_delegate.py     Rendu des bordures
│   ├── chart_panel.py       Panneau de graphiques
│   ├── dialogs.py           Dialogues (Format, CSV, PDF, Tri, Filtre, MFC, Graphique)
│   ├── macro_dialogs.py     Gestionnaire & éditeur de macros (Alt+F8)
│   ├── formula_bar.py       Barre de formule
│   ├── sheet_tabs.py        Onglets multi-feuilles
│   ├── documentation.py     Documentation intégrée (F1, sommaire + recherche)
│   ├── system_settings.py   Paramètres système (version, dates, licences)
│   ├── onboarding.py        Premier lancement, mentions légales, installation
│   └── main_window.py       Fenêtre principale, menus, icônes, autosave
├── packaging/               Intégration Debian 13 (.desktop, icône, install_debian.sh)
└── tests/                   7 modules, 71 tests (pytest)
```

### Flux de données

1. L'utilisateur saisit dans `ui/spreadsheet_view.py` → `ui/spreadsheet_model.py`.
2. Les formules sont parsées par `core/formula_parser.py`, évaluées par `core/formula_engine.py`, avec recalcul ciblé via `core/calculation.py`.
3. Toute mutation passe par `core/history.py` avant d'être appliquée à `core/worksheet.py`.
4. La persistance passe par `fileio/` (`.mxl` natif, import/export `.xlsx`/`.csv`, export `.pdf`).

## 🛠️ Commandes utiles

```bash
# Lancer l'application
bash mini_excel/run_mini_excel.sh

# Lancer la suite de tests complète
python3 -m unittest discover -s mini_excel/tests -v

# Installer (venv + lanceur .desktop + icône)
bash mini_excel/packaging/install_debian.sh

# Dépendances Python
pip install -r mini_excel/requirements.txt
```

## 📝 Conventions de code

- Python 3.11+, annotations de types systématiques.
- Noms de fonctions de formules en français (registre `formula_engine.py`), alias anglais enregistrés via `register_aliases`.
- Erreurs de formule représentées comme valeurs de cellule (`#DIV/0!`, `#REF!`, …), jamais comme exceptions remontant à l'UI.
- Chaque étape fonctionnelle majeure est couverte par un module de test dédié (`test_step1_core.py` … `test_step6_final.py`).
- Les changements visibles par l'utilisateur sont consignés dans le [CHANGELOG](CHANGELOG.md).

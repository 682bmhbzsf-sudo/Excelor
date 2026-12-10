<div align="center">

# 📊 Mini-Excel

**Tableur de bureau autonome, rapide et modulaire pour Linux Debian 13**

![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![PySide6](https://img.shields.io/badge/UI-PySide6%20(Qt6)-41CD52?style=for-the-badge&logo=qt&logoColor=white)
![Debian](https://img.shields.io/badge/OS-Debian%2013-A81D33?style=for-the-badge&logo=debian&logoColor=white)
![Status](https://img.shields.io/badge/Étape-4%20%3A%20Compatibilité%20bureautique-0EA5E9?style=for-the-badge)

</div>

---

## ✨ Présentation

**Mini-Excel** est une application bureautique locale inspirée d'Excel, conçue pour offrir une expérience fluide, fiable et maintenable sans dépendre d'Internet ni d'une suite bureautique lourde.

### 🎯 Principes clés
- ⚡ **Léger & réactif** : grille virtualisée (`QTableView` + `QAbstractTableModel`) et stockage clairsemé (*sparse*) gérant plusieurs milliers de lignes.
- 🔒 **Moteur de formules sécurisé** : parseur lexical & syntaxique (AST) écrit en Python pur, **sans `eval()`**.
- 🧩 **Architecture modulaire** : séparation stricte entre le noyau métier (`core/`), la persistance (`fileio/`) et l'interface graphique (`ui/`).
- 💾 **Format natif `.mxl`** : archive ZIP structurée (`manifest.json` + `sheets/*.json`) avec sauvegarde atomique.

---

## 🗺️ Feuille de route & état d'avancement

| Étape | Module | État | Fonctionnalités principales |
| :---: | :--- | :---: | :--- |
| **1** | 🧱 **Socle fonctionnel** | ✅ Terminé | Fenêtre PySide6, grille `QTableView`, saisie typée, multi-feuilles, format `.mxl` |
| **2** | 🧮 **Moteur de formules** | ✅ Terminé | Parseur AST sans `eval()`, arithmétique, 14 fonctions, références `$`, recalcul ciblé, erreurs |
| **3** | 🎨 **Présentation** | ✅ Terminé | Polices, couleurs, bordures, alignements, formats monétaire / pourcentage / date / personnalisé |
| **4** | 📂 **Compatibilité bureautique** | ✅ Terminé | Import/Export `.xlsx` (OpenPyXL), `.csv`, export PDF, aperçu & impression |
| **5** | 📈 **Fonctions avancées** | ⏳ À venir | Tri, filtres, recherche (`Ctrl+F`), doublons, graphiques Matplotlib, MFC |
| **6** | 🚀 **Finalisation** | ⏳ À venir | Annuler/Rétablir (`Ctrl+Z`/`Y`), copier-coller de plages, autosave, lanceur Debian `.desktop` |

---

## 🧮 Moteur de formules (Étape 2)

Le moteur de calcul (`core/formula_parser.py`, `core/formula_engine.py`, `core/calculation.py`) est totalement indépendant de l'interface graphique.

### ➕ Opérateurs pris en charge
- **Arithmétiques** : `+`, `-`, `*`, `/`, `^`, signes unaires (`+`, `-`), parenthèses `(...)`
- **Comparaisons** : `=`, `<>`, `!=`, `<`, `<=`, `>`, `>=`
- **Texte** : `&` (concaténation)

### 📚 Fonctions intégrées

| Fonction | Syntaxe | Description |
| :--- | :--- | :--- |
| `SOMME` | `=SOMME(B2:B10)` | Somme des valeurs numériques d'une plage ou d'arguments |
| `MOYENNE` | `=MOYENNE(C2:C20)` | Moyenne arithmétique des valeurs numériques |
| `MIN` | `=MIN(A1:A10)` | Plus petite valeur numérique |
| `MAX` | `=MAX(A1:A10)` | Plus grande valeur numérique |
| `NB` | `=NB(A1:A10)` | Nombre de cellules contenant un nombre |
| `NBVAL` | `=NBVAL(A1:A10)` | Nombre de cellules non vides |
| `SI` | `=SI(A2>100;"Oui";"Non")` | Condition logique avec évaluation sélective |
| `ET` | `=ET(A1>0; B1<10)` | Vrai si toutes les conditions sont vraies |
| `OU` | `=OU(A1=1; A1=2)` | Vrai si au moins une condition est vraie |
| `SOMME.SI` | `=SOMME.SI(A2:A20;"Paris";B2:B20)` | Somme conditionnelle selon un critère (`"texte"`, `">100"`, etc.) |
| `NB.SI` | `=NB.SI(A2:A20;">=10")` | Comptage conditionnel selon un critère |
| `ARRONDI` | `=ARRONDI(A1; 2)` | Arrondi à un nombre donné de décimales |
| `AUJOURDHUI` | `=AUJOURDHUI()` | Date du jour |
| `CONCAT` | `=CONCAT(A1;" - ";B1)` | Concaténation de chaînes, cellules et plages |

### 🔗 Références et gestion des erreurs
- **Références** : relatives (`A1`), absolues (`$A$1`), mixtes (`$A1`, `A$1`), plages (`B2:B10`), et inter-feuilles (`Feuille2!A1`).
- **Recalcul incrémental** : graphe de dépendances mettant à jour uniquement les cellules impactées.
- **Codes d'erreur** : `#DIV/0!`, `#REF!`, `#NOM?`, `#VALEUR!`, `#SYNTAXE!`, `#CIRC!`, `#ARG!`.

---

## 🏗️ Architecture du projet

```text
mini_excel/
├── main.py                     🚀 Point d'entrée PySide6
├── requirements.txt            📦 Dépendances Python
├── README.md                   📘 Documentation
├── core/                       🧠 Logique métier (sans dépendance Qt)
│   ├── cell.py                 ▫️ Cellule, typage & erreurs de formule
│   ├── worksheet.py            📋 Feuille clairsemée (lignes/colonnes)
│   ├── workbook.py             📚 Classeur & coordonnées Excel
│   ├── formula_parser.py       🔍 Lexer + Parseur AST sécurisé (sans eval)
│   ├── formula_engine.py       ⚙️ Registre extensible & évaluateur de fonctions
│   ├── calculation.py          🕸️ Graphe de dépendances & recalcul ciblé
│   └── style.py                🎨 Styles de cellule & formateur numérique/date
├── fileio/                     💾 Persistance & compatibilité
│   ├── native_format.py        🗜️ Format natif .mxl (ZIP + JSON, sauvegarde atomique)
│   ├── xlsx_helpers.py         🔁 Traduction formules/formats Excel <-> Mini-Excel
│   ├── import_xlsx.py          📥 Importation .xlsx (OpenPyXL) avec avertissements
│   ├── export_xlsx.py          📤 Exportation .xlsx (OpenPyXL)
│   ├── csv_handler.py          📄 Import/Export CSV (séparateurs, encodages, guillemets)
│   └── pdf_export.py           🖨️ Export PDF, aperçu & impression
├── ui/                         🖥️ Interface graphique PySide6
│   ├── spreadsheet_model.py    🔌 QAbstractTableModel connecté au moteur
│   ├── spreadsheet_view.py     🪟 QTableView (dimensions, raccourcis)
│   ├── cell_delegate.py        🖌️ Rendu des bordures personnalisées
│   ├── dialogs.py              🎛️ Dialogues Format, CSV & Mise en page
│   ├── formula_bar.py          ✍️ Barre d'adresse & formule
│   ├── sheet_tabs.py           📑 Onglets multi-feuilles
│   └── main_window.py          🏠 Fenêtre principale, menus & barre d'outils
└── tests/                      🧪 Suite de tests automatisés
    ├── test_step1_core.py
    ├── test_step2_formulas.py
    ├── test_step3_formatting.py
    └── test_step4_fileio.py
```

---

## ⌨️ Raccourcis clavier disponibles

| Raccourci | Action |
| :--- | :--- |
| `Ctrl + N` | 🆕 Nouveau classeur |
| `Ctrl + O` | 📂 Ouvrir un fichier `.mxl` |
| `Ctrl + S` | 💾 Enregistrer |
| `Ctrl + Maj + S` | 💾 Enregistrer sous |
| `F2` | ✏️ Modifier la cellule active |
| `Suppr` / `Retour` | 🧹 Effacer le contenu des cellules sélectionnées |
| `Ctrl + Q` | 🚪 Quitter l'application |

---

## 🐧 Installation sur Linux Debian 13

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
cd ..
```

---

## 🚀 Lancement

```bash
# Démarrer avec un classeur vierge
python3 -m mini_excel.main

# Ouvrir directement un fichier .mxl
python3 -m mini_excel.main chemin/vers/mon_classeur.mxl
```

---

## 🧪 Tests automatisés

```bash
# Avec pytest (recommandé)
pytest -v mini_excel/tests

# Sans dépendance externe (bibliothèque standard)
python3 -m unittest discover -s mini_excel/tests -v
```

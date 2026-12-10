<div align="center">

# 📊 Mini-Excel

**Tableur de bureau autonome, rapide, modulaire et complet pour Linux Debian 13**

![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![PySide6](https://img.shields.io/badge/UI-PySide6%20(Qt6)-41CD52?style=for-the-badge&logo=qt&logoColor=white)
![OpenPyXL](https://img.shields.io/badge/Excel-OpenPyXL-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Matplotlib](https://img.shields.io/badge/Graphiques-Matplotlib-11557C?style=for-the-badge)
![Debian](https://img.shields.io/badge/OS-Debian%2013-A81D33?style=for-the-badge&logo=debian&logoColor=white)
![Status](https://img.shields.io/badge/Étape-5%20%3A%20Fonctions%20avancées-0EA5E9?style=for-the-badge)

</div>

---

## ✨ Présentation

**Mini-Excel** est un tableur de bureau local inspiré d'Excel, conçu en Python 3 et PySide6 pour fonctionner sur **Linux Debian 13** sans connexion Internet obligatoire.

### 🎯 Points forts
- ⚡ **Grille virtualisée & rapide** : `QTableView` + `QAbstractTableModel` + stockage clairsemé (*sparse*).
- 🔒 **Moteur de formules sûr** : parseur AST récursif descendant écrit en Python pur (**sans `eval()`**) avec graphe de dépendances incrémental.
- 🎨 **Mise en forme complète** : polices, couleurs, bordures, alignements, formats monétaires/pourcentages/dates/personnalisés et **mise en forme conditionnelle**.
- 📊 **Analyse & visualisation** : tri multi-types cohérent par ligne, filtres par colonne, recherche (`Ctrl+F`), suppression des doublons et **graphiques Matplotlib** intégrés aux feuilles.
- 📂 **Interopérabilité bureautique** : format natif `.mxl` (ZIP + JSON atomique), import/export `.xlsx`, `.csv`, export `.pdf` et impression.

---

## 🗺️ Feuille de route & état d'avancement

| Étape | Module | État | Fonctionnalités principales |
| :---: | :--- | :---: | :--- |
| **1** | 🧱 **Socle fonctionnel** | ✅ Terminé | Fenêtre PySide6, grille `QTableView`, saisie typée, multi-feuilles, format `.mxl` |
| **2** | 🧮 **Moteur de formules** | ✅ Terminé | Parseur AST sans `eval()`, arithmétique, 14 fonctions, références `$`, recalcul ciblé, erreurs |
| **3** | 🎨 **Présentation** | ✅ Terminé | Polices, couleurs, bordures, alignements, formats monétaire / pourcentage / date / personnalisé |
| **4** | 📂 **Compatibilité bureautique** | ✅ Terminé | Import/Export `.xlsx` (OpenPyXL), `.csv`, export PDF, aperçu & impression |
| **5** | 📈 **Fonctions avancées** | ✅ Terminé | Tri cohérent, filtres sur colonnes, recherche `Ctrl+F`, doublons, graphiques Matplotlib, MFC |
| **6** | 🚀 **Finalisation** | ⏳ À venir | Annuler/Rétablir (`Ctrl+Z`/`Y`), copier-coller de plages, autosave, lanceur Debian `.desktop` |

---

## 🧮 Moteur de formules

| Fonction | Syntaxe | Description |
| :--- | :--- | :--- |
| `SOMME` | `=SOMME(B2:B10)` | Somme des valeurs numériques |
| `MOYENNE` | `=MOYENNE(C2:C20)` | Moyenne arithmétique |
| `MIN` / `MAX` | `=MIN(A1:A10)` | Minimum / Maximum numérique |
| `NB` / `NBVAL` | `=NB(A1:A10)` | Comptage numérique / non vide |
| `SI` | `=SI(A2>100;"Oui";"Non")` | Condition logique à évaluation sélective |
| `ET` / `OU` | `=ET(A1>0; B1<10)` | Opérateurs logiques |
| `SOMME.SI` | `=SOMME.SI(A2:A20;"Paris";B2:B20)` | Somme conditionnelle |
| `NB.SI` | `=NB.SI(A2:A20;">=10")` | Comptage conditionnel |
| `ARRONDI` | `=ARRONDI(A1; 2)` | Arrondi à *N* décimales |
| `AUJOURDHUI` | `=AUJOURDHUI()` | Date du jour |
| `CONCAT` | `=CONCAT(A1;" - ";B1)` | Concaténation |

> 💡 **Références prises en charge** : relatives (`A1`), absolues (`$A$1`), mixtes (`$A1`, `A$1`), plages (`B2:B10`) et inter-feuilles (`'Feuille 2'!A1`).  
> 🛡️ **Erreurs gérées** : `#DIV/0!`, `#REF!`, `#NOM?`, `#VALEUR!`, `#SYNTAXE!`, `#CIRC!`, `#ARG!`.

---

## 📈 Fonctions avancées (Étape 5)

- 🔽 **Tri & filtres** : tri alphabétique ou numérique (croissant/décroissant) préservant l'intégrité des lignes, filtres par colonne masquant les lignes non correspondantes, réinitialisation instantanée.
- 🔎 **Recherche & doublons** : recherche (`Ctrl+F`) avec navigation et options de casse/cellule entière ; suppression des lignes en double sur les colonnes choisies.
- 📊 **Graphiques intégrés (Matplotlib)** : graphiques **Colonnes**, **Barres**, **Courbes** et **Secteurs**, avec titre, séries, catégories et légende, sauvegardés dans le `.mxl`.
- ✨ **Mise en forme conditionnelle (MFC)** : règles dynamiques (`>`, `>=`, `<`, `<=`, `=`, `<>`, `entre`, `contient`) appliquant couleurs et styles automatiquement.

---

## 🏗️ Architecture du projet

```text
mini_excel/
├── main.py                         🚀 Point d'entrée PySide6
├── requirements.txt                📦 Dépendances Python
├── README.md                       📘 Documentation
├── core/                           🧠 Logique métier (sans dépendance Qt)
│   ├── cell.py                     ▫️ Cellule, typage & erreurs
│   ├── worksheet.py                📋 Feuille clairsemée (lignes, filtres, MFC, graphiques)
│   ├── workbook.py                 📚 Classeur & coordonnées Excel
│   ├── formula_parser.py           🔍 Lexer + Parseur AST sécurisé (sans eval)
│   ├── formula_engine.py           ⚙️ Registre extensible & 14 fonctions
│   ├── calculation.py              🕸️ Graphe de dépendances & recalcul ciblé
│   ├── style.py                    🎨 Styles & formateur numérique/date
│   ├── conditional_format.py       ✨ Règles de mise en forme conditionnelle
│   └── data_tools.py               🔽 Tri cohérent, filtres, recherche & doublons
├── charts/                         📊 Visualisation
│   └── chart_manager.py            📈 Modèles de graphiques & rendu Matplotlib
├── fileio/                         💾 Persistance & compatibilité
│   ├── native_format.py            🗜️ Format natif .mxl (ZIP + JSON atomique)
│   ├── xlsx_helpers.py             🔁 Traduction formules/formats Excel
│   ├── import_xlsx.py              📥 Importation .xlsx (OpenPyXL)
│   ├── export_xlsx.py              📤 Exportation .xlsx (OpenPyXL)
│   ├── csv_handler.py              📄 Import/Export CSV
│   └── pdf_export.py               🖨️ Export PDF, aperçu & impression
├── ui/                             🖥️ Interface graphique PySide6
│   ├── spreadsheet_model.py        🔌 QAbstractTableModel (styles, MFC, calculs)
│   ├── spreadsheet_view.py         🪟 QTableView (lignes masquées, raccourcis)
│   ├── cell_delegate.py            🖌️ Rendu des bordures personnalisées
│   ├── chart_panel.py              📊 Panneau de graphiques intégré à la feuille
│   ├── dialogs.py                  🎛️ Dialogues Format, CSV, PDF, Tri, Filtre, MFC, Graphique
│   ├── formula_bar.py              ✍️ Barre d'adresse & formule
│   ├── sheet_tabs.py               📑 Onglets multi-feuilles
│   └── main_window.py              🏠 Fenêtre principale, menus & barre d'outils
└── tests/                          🧪 Suite de tests automatisés
    ├── test_step1_core.py
    ├── test_step2_formulas.py
    ├── test_step3_formatting.py
    ├── test_step4_fileio.py
    └── test_step5_advanced.py
```

---

## ⌨️ Raccourcis clavier

| Raccourci | Action | Raccourci | Action |
| :--- | :--- | :--- | :--- |
| `Ctrl + N` | 🆕 Nouveau classeur | `Ctrl + B` | **Gras** |
| `Ctrl + O` | 📂 Ouvrir (`.mxl`) | `Ctrl + I` | *Italique* |
| `Ctrl + S` | 💾 Enregistrer | `Ctrl + U` | Souligné |
| `Ctrl + Maj + S` | 💾 Enregistrer sous | `Ctrl + 1` | 🎨 Format de cellule |
| `Ctrl + P` | 🖨️ Imprimer | `Ctrl + F` | 🔎 Rechercher |
| `F2` | ✏️ Modifier la cellule | `Suppr` | 🧹 Effacer le contenu |

---

## 🐧 Installation & lancement sur Linux Debian 13

```bash
# 1. Prérequis système Debian 13
sudo apt update
sudo apt install -y python3 python3-venv python3-pip libegl1 libxkbcommon-x11-0 libxcb-cursor0

# 2. Environnement virtuel et dépendances Python
cd mini_excel
python3 -m venv .venv
source .venv/bin/activate
pip install --upgrade pip
pip install -r requirements.txt
cd ..

# 3. Lancer Mini-Excel
python3 -m mini_excel.main

# 4. Lancer les tests automatisés
pytest -v mini_excel/tests
```

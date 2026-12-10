<div align="center">

<img src="../docs/logo.png" alt="Logo Mini-Excel" width="128"/>

# 📊 Mini-Excel

**Tableur de bureau autonome, rapide, modulaire et complet pour Linux Debian 13**

![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![PySide6](https://img.shields.io/badge/UI-PySide6%20(Qt6)-41CD52?style=for-the-badge&logo=qt&logoColor=white)
![OpenPyXL](https://img.shields.io/badge/Excel-OpenPyXL-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Matplotlib](https://img.shields.io/badge/Graphiques-Matplotlib-11557C?style=for-the-badge)
![Debian](https://img.shields.io/badge/OS-Debian%2013-A81D33?style=for-the-badge&logo=debian&logoColor=white)
![Version](https://img.shields.io/badge/Version-1.1.0-16A34A?style=for-the-badge)
![Licence](https://img.shields.io/badge/Usage-Personnel%20%2F%20%C3%89ducation-64748B?style=for-the-badge)

</div>

---

## 📸 Aperçu de l'application

### Interface principale
Grille virtualisée, barre d'outils iconée, barre de formule avec surlignage des références, onglets multi-feuilles et barre d'état.

![Interface principale](../docs/screenshots/interface-principale.png)

### Menu hamburger ☰
Toutes les fonctionnalités regroupées par catégorie, avec icônes, dans un seul menu accessible depuis la barre d'outils.

| | |
| :---: | :---: |
| ![Menu hamburger](../docs/screenshots/menu-hamburger.png) | ![Documentation intégrée](../docs/screenshots/documentation.png) |
| **Menu hamburger ☰** | **Documentation intégrée (F1)** |

### Paramètres système & licences
Version, dates (version courante, sortie, dernière vérification) et bibliothèques open source avec leurs licences.

| | |
| :---: | :---: |
| ![Paramètres système](../docs/screenshots/parametres-systeme.png) | ![Bibliothèques et licences](../docs/screenshots/licences.png) |
| **Paramètres système** | **Bibliothèques et licences** |

### Onboarding & mentions légales
Écran de premier lancement avec les mentions légales (responsabilité des données) et le bouton **« Installer l'application »** — également disponible dans le menu **Aide**.

![Onboarding](../docs/screenshots/onboarding.png)

---

## ✨ Présentation

**Mini-Excel** est un tableur de bureau local inspiré d'Excel, conçu en Python 3 et PySide6 pour fonctionner quotidiennement sur **Linux Debian 13** sans connexion Internet obligatoire.

### 🎯 Points forts
- 🧭 **Onboarding & accessibilité débutants** : écran de bienvenue avec **mentions légales** (l'utilisateur reste seul responsable de ses données), **infobulles en français sur chaque champ** de chaque écran, **menu hamburger ☰** regroupant toutes les fonctionnalités par catégorie, **documentation intégrée** (F1) et bouton **« Installer l'application »** (raccourci bureau + menu des applications).
- ⚡ **Grille virtualisée & rapide** : `QTableView` + `QAbstractTableModel` + stockage clairsemé (*sparse*), fusion de cellules et menu contextuel.
- ↩️ **Productivité quotidienne** : **Annuler / Rétablir** multi-niveaux (`Ctrl+Z` / `Ctrl+Y`), **Copier / Couper / Coller** de plages avec décalage relatif des formules, déplacement par `Alt + Glisser-déposer` et **sauvegarde automatique** avec récupération après incident.
- 🔒 **Moteur de formules sûr** : parseur AST récursif descendant écrit en Python pur (**sans `eval()`**) avec graphe de dépendances incrémental.
- 🎨 **Mise en forme complète** : polices, couleurs, bordures, alignements, fusion de cellules, formats monétaires/pourcentages/dates/personnalisés et **mise en forme conditionnelle**.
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
| **6** | 🚀 **Finalisation** | ✅ Terminé | Annuler/Rétablir (`Ctrl+Z`/`Y`), copier/couper/coller, fusions, autosave/récupération, lanceur Debian `.desktop` |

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
> 🌐 **Alias anglais** : chaque fonction accepte son équivalent Excel anglais (`SUM`, `AVERAGE`, `IF`, `SUMIF`, `COUNTIF`, `ROUND`, `TODAY`, `CONCATENATE`…).  
> 🛡️ **Erreurs gérées** : `#DIV/0!`, `#REF!`, `#NOM?`, `#VALEUR!`, `#SYNTAXE!`, `#CIRC!`, `#ARG!`.

---

## 🚀 Fonctions avancées & productivité

- ↩️ **Historique complet** : annulation et rétablissement (`Ctrl+Z` / `Ctrl+Y`, jusqu'à 50 actions) couvrant saisies, mises en forme, fusions, tris, doublons, graphiques et feuilles.
- 📋 **Presse-papiers de plages** : `Copier` (`Ctrl+C`), `Couper` (`Ctrl+X`), `Coller` (`Ctrl+V`) avec décalage des références relatives, remplissage de plage et compatibilité TSV système ; déplacement rapide par `Alt + Glisser-déposer`.
- 🔗 **Fusion de cellules** : fusionner / scinder des plages rectangulaires (`Format -> Fusionner / Scinder`) avec persistance dans `.mxl`.
- 🛡️ **Sauvegarde automatique & récupération** : instantané automatique toutes les 60 secondes dans `~/.local/share/Mini-Excel/recovery` et proposition de restauration après arrêt brutal.
- 🔽 **Tri, filtres, recherche & doublons** : tri alphabétique ou numérique cohérent par ligne, filtres par colonne, recherche (`Ctrl+F`) et dédoublonnage.
- 📊 **Graphiques Matplotlib & MFC** : graphiques **Colonnes**, **Barres**, **Courbes** et **Secteurs** intégrés + règles dynamiques de mise en forme conditionnelle.

---

## 🏗️ Architecture du projet

```text
mini_excel/
├── main.py                         🚀 Point d'entrée PySide6
├── run_mini_excel.sh               ▶️ Script de lancement direct
├── requirements.txt                📦 Dépendances Python
├── README.md                       📘 Documentation
├── packaging/                      🐧 Intégration bureau Debian 13
│   ├── mini-excel.desktop          🖥️ Lanceur Freedesktop
│   ├── mini-excel.svg              🎨 Icône vectorielle
│   └── install_debian.sh           ⚙️ Script d'installation utilisateur
├── core/                           🧠 Logique métier (sans dépendance Qt)
│   ├── cell.py                     ▫️ Cellule, typage & erreurs
│   ├── worksheet.py                📋 Feuille clairsemée (fusions, filtres, MFC, graphiques)
│   ├── workbook.py                 📚 Classeur & coordonnées Excel
│   ├── formula_parser.py           🔍 Lexer + Parseur AST sécurisé (sans eval)
│   ├── formula_engine.py           ⚙️ Registre extensible & 14 fonctions
│   ├── calculation.py              🕸️ Graphe de dépendances & recalcul ciblé
│   ├── style.py                    🎨 Styles & formateur numérique/date
│   ├── conditional_format.py       ✨ Règles de mise en forme conditionnelle
│   ├── data_tools.py               🔽 Tri cohérent, filtres, recherche & doublons
│   ├── clipboard.py                📋 Copier / Couper / Coller & décalage de formules
│   ├── macros.py                   🎬 Définitions de macros & bibliothèque personnelle
│   ├── macro_runner.py             ⏺️ Enregistreur & exécuteur de macros
│   ├── command_log.py              🧾 Journal persistant des commandes (Ctrl+H)
│   └── history.py                  ↩️ Historique Annuler / Rétablir
├── charts/                         📊 Visualisation
│   └── chart_manager.py            📈 Modèles de graphiques & rendu Matplotlib
├── fileio/                         💾 Persistance & compatibilité
│   ├── native_format.py            🗜️ Format natif .mxl (ZIP + JSON atomique)
│   ├── autosave.py                 🛡️ Sauvegarde automatique & récupération
│   ├── xlsx_helpers.py             🔁 Traduction formules/formats Excel
│   ├── import_xlsx.py              📥 Importation .xlsx (OpenPyXL)
│   ├── export_xlsx.py              📤 Exportation .xlsx (OpenPyXL)
│   ├── csv_handler.py              📄 Import/Export CSV
│   └── pdf_export.py               🖨️ Export PDF, aperçu & impression
├── ui/                             🖥️ Interface graphique PySide6
│   ├── spreadsheet_model.py        🔌 QAbstractTableModel (styles, MFC, historique)
│   ├── spreadsheet_view.py         🪟 QTableView (fusions, menu contextuel, Alt+glisser)
│   ├── cell_delegate.py            🖌️ Rendu des bordures personnalisées
│   ├── chart_panel.py              📊 Panneau de graphiques intégré à la feuille
│   ├── dialogs.py                  🎛️ Dialogues Format, CSV, PDF, Tri, Filtre, MFC, Graphique
│   ├── macro_dialogs.py            🎬 Gestionnaire & éditeur de macros (Alt+F8)
│   ├── formula_bar.py              ✍️ Barre d'adresse & formule
│   ├── sheet_tabs.py               📑 Onglets multi-feuilles
│   ├── documentation.py            📘 Documentation intégrée (F1) avec sommaire & recherche
│   ├── system_settings.py          ⚙️ Paramètres système (version, dates, licences)
│   ├── onboarding.py               🧭 Premier lancement, mentions légales & installation
│   └── main_window.py              🏠 Fenêtre principale, menus, barre d'outils & autosave
└── tests/                          🧪 Suite de tests automatisés
    ├── test_step1_core.py
    ├── test_step2_formulas.py
    ├── test_step3_formatting.py
    ├── test_step4_fileio.py
    ├── test_step5_advanced.py
    └── test_step6_final.py
```

---

## ⌨️ Raccourcis clavier

| Raccourci | Action | Raccourci | Action |
| :--- | :--- | :--- | :--- |
| `Ctrl + N` | 🆕 Nouveau classeur | `Ctrl + Z` | ↩️ Annuler |
| `Ctrl + O` | 📂 Ouvrir (`.mxl`) | `Ctrl + Y` / `Ctrl + Maj + Z` | ↪️ Rétablir |
| `Ctrl + S` | 💾 Enregistrer | `Ctrl + C` | 📋 Copier |
| `Ctrl + Maj + S` | 💾 Enregistrer sous | `Ctrl + X` | ✂️ Couper |
| `Ctrl + P` | 🖨️ Imprimer | `Ctrl + V` | 📌 Coller |
| `Ctrl + F` | 🔎 Rechercher | `Ctrl + 1` | 🎨 Format de cellule |
| `Ctrl + B` / `I` / `U` | **G** / *I* / S | `Alt + Glisser` | 🔀 Déplacer une plage |
| `F2` | ✏️ Modifier la cellule | `Suppr` | 🧹 Effacer le contenu |

---

## 🐧 Installation & lancement sur Linux Debian 13

### Option A — Paquet `.deb` (recommandé)

Téléchargez [mini-excel_1.1.0_all.deb](https://github.com/682bmhbzsf-sudo/Excelor/releases/download/v1.1.0/mini-excel_1.1.0_all.deb)
depuis la [page des releases](https://github.com/682bmhbzsf-sudo/Excelor/releases)
puis installez-le :

```bash
sudo apt install ./mini-excel_1.1.0_all.deb
```

Le paquet installe l'application sous `/opt/mini-excel`, crée son environnement
Python, ajoute le lanceur `mini-excel`, le raccourci du menu des applications
et l'icône. **La landing page de présentation est embarquée** : elle est
consultable hors ligne depuis Aide → Site web du projet.

### Option B — Depuis les sources

```bash
# 1. Prérequis système Debian 13
sudo apt update
sudo apt install -y python3 python3-venv python3-pip libegl1 libxkbcommon-x11-0 libxcb-cursor0

# 2. Installation complète (environnement virtuel + lanceur .desktop + icône)
bash mini_excel/packaging/install_debian.sh

# Ou lancement direct depuis le dépôt :
bash mini_excel/run_mini_excel.sh

# 3. Lancer la suite complète de tests automatisés (7 modules, 71 tests)
python3 -m pytest mini_excel/tests -v
```

> 💡 **Débutants** : au premier lancement, Mini-Excel affiche un écran de
> bienvenue avec un bouton **« 📲 Installer l'application »** qui exécute
> l'installation pour vous (raccourci dans le menu des applications et sur le
> bureau, avec icône). Le bouton reste disponible à tout moment dans
> **Aide → Installer l'application...**. Sur mobile, ouvrez la version web
> puis utilisez « Ajouter à l'écran d'accueil » de votre navigateur.

---

## 📚 Documentation complémentaire

- 📘 [README](README.md) — présentation, fonctionnalités, installation (ce document)
- 🧭 [CONTEXT](CONTEXT.md) — objectifs, principes de conception, architecture et conventions de code
- 📜 [CHANGELOG](CHANGELOG.md) — historique des versions et changements notables

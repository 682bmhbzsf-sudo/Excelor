"""Documentation complète de Mini-Excel, accessible depuis l'écran principal.

Ouvre une fenêtre d'aide avec un sommaire latéral, un champ de recherche
et le contenu détaillé de chaque fonctionnalité de l'application.
"""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont, QTextDocument
from PySide6.QtWidgets import (
    QDialog,
    QHBoxLayout,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QSplitter,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

_CSS = """
h1 { color: #1d4ed8; font-size: 19pt; margin-bottom: 4px; }
h2 { color: #0f172a; font-size: 14pt; margin-top: 14px; border-bottom: 1px solid #cbd5e1; }
h3 { color: #334155; font-size: 11.5pt; margin-top: 10px; }
p, li { font-size: 10.5pt; }
code, kbd {
    background-color: #e2e8f0; color: #0f172a;
    font-family: 'DejaVu Sans Mono', monospace; font-size: 9.5pt;
    padding: 1px 3px; border-radius: 2px;
}
table { border-collapse: collapse; margin: 6px 0; }
th, td { border: 1px solid #cbd5e1; padding: 3px 8px; font-size: 10pt; text-align: left; }
th { background-color: #f1f5f9; }
.error { color: #dc2626; font-weight: bold; }
.note {
    background-color: #fef9c3; border: 1px solid #facc15;
    padding: 6px 10px; border-radius: 4px;
}
"""

_HEADER = f"""
<style>{_CSS}</style>
"""

_SECTIONS: list[tuple[str, str]] = [
    (
        "Bienvenue",
        """
<h1>📊 Mini-Excel — Documentation</h1>
<p><b>Mini-Excel</b> est un tableur de bureau autonome, léger et complet,
conçu en Python 3 et PySide6 pour fonctionner quotidiennement sous Linux
Debian 13, avec ou sans connexion Internet.</p>

<h2>Points forts</h2>
<ul>
  <li>⚡ <b>Grille virtualisée rapide</b> : stockage clairsemé, fusion de cellules,
      menu contextuel, poignée d'incrémentation.</li>
  <li>🧮 <b>Moteur de formules sûr</b> : parseur AST en Python pur
      (<i>sans eval()</i>), 14 fonctions, graphe de dépendances incrémental.</li>
  <li>🎨 <b>Mise en forme complète</b> : polices, couleurs, bordures, alignements,
      formats numériques et mise en forme conditionnelle (MFC).</li>
  <li>📈 <b>Analyse</b> : tri multi-types, filtres, recherche, doublons,
      graphiques Matplotlib intégrés.</li>
  <li>📂 <b>Interopérabilité</b> : format natif <code>.mxl</code>,
      import/export <code>.xlsx</code> / <code>.csv</code>,
      export <code>.pdf</code> et impression.</li>
  <li>↩️ <b>Productivité</b> : Annuler/Rétablir multi-niveaux, presse-papiers de
      plages, macros avec enregistreur, historique des commandes, sauvegarde
      automatique avec récupération après incident.</li>
</ul>

<div class="note">💡 Utilisez le sommaire à gauche ou la recherche pour naviguer
dans cette documentation. Appuyez sur <kbd>F1</kbd> à tout moment pour la rouvrir.</div>
""",
    ),
    (
        "L'interface",
        """
<h1>L'interface principale</h1>

<h2>Composition de la fenêtre</h2>
<table>
  <tr><th>Zone</th><th>Rôle</th></tr>
  <tr><td><b>Barre de menus</b></td><td>Fichier, Édition, Affichage, Insertion, Format, Données, Macros, Aide — chaque menu et chaque action est précédé d'une icône (thème système, avec glyphe coloré de secours).</td></tr>
  <tr><td><b>Menu hamburger ☰</b></td><td>Bouton à l'extrémité gauche de la barre d'outils : regroupe <b>toutes les fonctionnalités par catégorie</b> dans un seul menu déroulant (Fichier, Édition, Affichage, Insertion, Format, Données, Macros, Aide).</td></tr>
  <tr><td><b>Barre d'outils</b></td><td>Actions fréquentes : nouveau, ouvrir, enregistrer, annuler/rétablir, couper/copier/coller, gras/italique/souligné, couleurs, bordures, alignements, formats € et %, insertion de lignes/colonnes, ajout de feuille. Masquable via Affichage → Barre d'outils.</td></tr>
  <tr><td><b>Barre de formule</b></td><td>Affiche l'adresse de la cellule active, son contenu brut (formule incluse) et une aide syntaxique en direct. Le bouton <kbd>fx</kbd> ouvre le catalogue des fonctions. Masquable via Affichage → Barre de formule.</td></tr>
  <tr><td><b>Grille</b></td><td>Zone de saisie principale, avec en-têtes de lignes et de colonnes, poignée d'incrémentation et menu contextuel (clic droit).</td></tr>
  <tr><td><b>Panneau des graphiques</b></td><td>Panneau latéral listant les graphiques de la feuille. Activé automatiquement à la création d'un graphique, ou via Affichage → Panneau des graphiques.</td></tr>
  <tr><td><b>Onglets de feuilles</b></td><td>Navigation multi-feuilles : clic pour changer de feuille, double-clic pour renommer, menu contextuel pour dupliquer, supprimer ou déplacer.</td></tr>
  <tr><td><b>Paramètres système</b></td><td>Aide → Paramètres système… : version de l'application, date de la version courante, date de sortie officielle, date de la dernière vérification (bouton « Vérifier maintenant ») et liste complète des bibliothèques open source avec leurs licences.</td></tr>
  <tr><td><b>Site web du projet</b></td><td>Aide → Site web du projet… : ouvre dans votre navigateur la page de présentation de Mini-Excel (landing page), servie directement par l'application sans connexion Internet.</td></tr>
  <tr><td><b>Barre d'état</b></td><td>Cellule active et son type (Nombre, Texte, Formule, erreur…), dimensions de la feuille, indicateur <b>● REC</b> pendant un enregistrement de macro, messages temporaires.</td></tr>
</table>

<h2>Astuce</h2>
<p>Le titre de la fenêtre indique le nom du fichier et une étoile <code>*</code>
lorsque le classeur contient des modifications non enregistrées.</p>
""",
    ),
    (
        "Saisie et navigation",
        """
<h1>Saisir et naviguer dans la grille</h1>

<h2>Saisie</h2>
<ul>
  <li><b>Saisie directe</b> : tapez du texte, un nombre, une date ou une formule
      (commençant par <code>=</code>) puis validez avec <kbd>Entrée</kbd>.</li>
  <li><b>Modifier une cellule</b> : double-clic ou <kbd>F2</kbd>.</li>
  <li><b>Effacer</b> : <kbd>Suppr</kbd> ou <kbd>Retour arrière</kbd> sur la sélection.</li>
  <li><b>Annuler une saisie en cours</b> : <kbd>Échap</kbd> (grille ou barre de formule).</li>
  <li><b>Barre de formule</b> : <kbd>Entrée</kbd> valide, <kbd>Échap</kbd> annule,
      <kbd>Tab</kbd> accepte une suggestion de fonction ; les flèches ↑/↓ parcourent
      le popup de fonctions.</li>
</ul>

<h2>Sélection</h2>
<ul>
  <li>Clic + glisser ou <kbd>Shift</kbd>+clic pour sélectionner une plage.</li>
  <li>La <b>poignée bleue</b> en bas à droite de la sélection sert à étendre
      une série (voir <i>Presse-papiers et incrémentation</i>).</li>
</ul>

<h2>Cellules actives et mise en évidence</h2>
<ul>
  <li>Lorsque la barre de formule contient une formule, les cellules qu'elle
      référence sont <b>surlignées dans la grille</b>.</li>
  <li>En cliquant un graphique du panneau, les cellules qui l'alimentent sont
      surlignées et la barre d'état résume sa plage.</li>
</ul>
""",
    ),
    (
        "Classeurs et feuilles",
        """
<h1>Classeurs et feuilles</h1>

<h2>Feuilles</h2>
<ul>
  <li><b>Ajouter</b> : Insertion → Ajouter une feuille, bouton <kbd>+</kbd> des onglets.</li>
  <li><b>Renommer</b> : double-clic sur l'onglet, ou Édition → Renommer la feuille active.</li>
  <li><b>Dupliquer / Supprimer / Déplacer</b> : menu contextuel de l'onglet
      (glisser-déposer pour réordonner). Un classeur doit conserver au moins une feuille.</li>
</ul>

<h2>Lignes et colonnes</h2>
<ul>
  <li><b>Insérer</b> : Insertion → Insérer une ligne / colonne (à la position de la cellule active).</li>
  <li><b>Supprimer</b> : Insertion → Supprimer la ligne / colonne active
      (au moins une ligne et une colonne sont conservées).</li>
</ul>

<h2>Formats de fichiers</h2>
<table>
  <tr><th>Format</th><th>Sens</th><th>Menu</th></tr>
  <tr><td><code>.mxl</code> (natif)</td><td>Ouverture + enregistrement</td><td>Fichier → Nouveau / Ouvrir / Enregistrer (Ctrl+S) / Enregistrer sous (Ctrl+Shift+S)</td></tr>
  <tr><td><code>.xlsx</code></td><td>Import + export du classeur complet</td><td>Fichier → Importer / Exporter</td></tr>
  <tr><td><code>.csv</code></td><td>Import + export de la feuille active (séparateur, encodage au choix)</td><td>Fichier → Importer / Exporter</td></tr>
  <tr><td><code>.pdf</code></td><td>Export de la feuille active</td><td>Fichier → Exporter → Feuille active en PDF</td></tr>
</table>

<div class="note">Lors d'un import/export <code>.xlsx</code>, un message liste les
éléments Excel non intégralement pris en charge (avertissements de compatibilité).</div>

<h2>Impression</h2>
<ul>
  <li><b>Mise en page</b> (orientation, marges, ajustement) : Fichier → Mise en page.</li>
  <li><b>Aperçu</b> : Fichier → Aperçu avant impression.</li>
  <li><b>Imprimer</b> : Fichier → Imprimer (<kbd>Ctrl+P</kbd>).</li>
</ul>
""",
    ),
    (
        "Sauvegarde automatique",
        """
<h1>Sauvegarde automatique et récupération</h1>

<ul>
  <li>Un instantané du classeur est enregistré <b>toutes les 60 secondes</b>
      dès qu'une modification est en attente, dans
      <code>~/.local/share/Mini-Excel/recovery</code>.</li>
  <li>Après un <b>arrêt brutal</b> (coupure, plantage), Mini-Excel détecte la
      sauvegarde orpheline au démarrage suivant et propose de
      <b>restaurer le classeur</b> (document d'origine et date de sauvegarde affichés).</li>
  <li>La sauvegarde de récupération est supprimée dès l'enregistrement normal
      du classeur ou la fermeture propre de l'application.</li>
</ul>

<div class="note">💡 La sauvegarde automatique ne remplace pas Ctrl+S : elle
protège contre les incidents, mais le fichier <code>.mxl</code> reste la
référence.</div>
""",
    ),
    (
        "Formules et fonctions",
        """
<h1>Formules et fonctions</h1>

<h2>Syntaxe</h2>
<p>Une formule commence par <code>=</code>. Exemples :
<code>=SOMME(B2:B10)</code>, <code>=SI(A2&gt;100;"Oui";"Non")</code>,
<code>='Feuille 2'!A1*2</code>.</p>

<h2>Références prises en charge</h2>
<ul>
  <li>Relatives : <code>A1</code></li>
  <li>Absolues : <code>$A$1</code> · Mixtes : <code>$A1</code>, <code>A$1</code></li>
  <li>Plages : <code>B2:B10</code></li>
  <li>Inter-feuilles : <code>'Feuille 2'!A1</code></li>
</ul>

<h2>Catalogue des fonctions</h2>
<table>
  <tr><th>Fonction</th><th>Exemple</th><th>Description</th></tr>
  <tr><td><code>SOMME</code></td><td><code>=SOMME(B2:B10)</code></td><td>Somme des valeurs numériques</td></tr>
  <tr><td><code>MOYENNE</code></td><td><code>=MOYENNE(C2:C20)</code></td><td>Moyenne arithmétique</td></tr>
  <tr><td><code>MIN</code> / <code>MAX</code></td><td><code>=MIN(A1:A10)</code></td><td>Minimum / maximum numérique</td></tr>
  <tr><td><code>NB</code> / <code>NBVAL</code></td><td><code>=NB(A1:A10)</code></td><td>Comptage numérique / non vide</td></tr>
  <tr><td><code>SI</code></td><td><code>=SI(A2&gt;100;"Oui";"Non")</code></td><td>Condition logique à évaluation sélective</td></tr>
  <tr><td><code>ET</code> / <code>OU</code></td><td><code>=ET(A1&gt;0;B1&lt;10)</code></td><td>Opérateurs logiques</td></tr>
  <tr><td><code>SOMME.SI</code></td><td><code>=SOMME.SI(A2:A20;"Paris";B2:B20)</code></td><td>Somme conditionnelle</td></tr>
  <tr><td><code>NB.SI</code></td><td><code>=NB.SI(A2:A20;"&gt;=10")</code></td><td>Comptage conditionnel</td></tr>
  <tr><td><code>ARRONDI</code></td><td><code>=ARRONDI(A1;2)</code></td><td>Arrondi à N décimales</td></tr>
  <tr><td><code>AUJOURDHUI</code></td><td><code>=AUJOURDHUI()</code></td><td>Date du jour</td></tr>
  <tr><td><code>CONCAT</code></td><td><code>=CONCAT(A1;" - ";B1)</code></td><td>Concaténation</td></tr>
</table>

<p>🌐 Chaque fonction accepte son <b>alias anglais</b> Excel
(<code>SUM</code>, <code>AVERAGE</code>, <code>IF</code>, <code>SUMIF</code>,
<code>COUNTIF</code>, <code>ROUND</code>, <code>TODAY</code>,
<code>CONCATENATE</code>…).</p>

<h2>Assistant de fonctions</h2>
<ul>
  <li><b>Catalogue</b> : Aide → Catalogue des fonctions, Insertion → Fonction (fx)
      (<kbd>Shift+F3</kbd>) ou bouton <kbd>fx</kbd> de la barre de formule :
      recherchez une fonction, consultez sa syntaxe et insérez un modèle ou un exemple.</li>
  <li>La saisie dans la barre de formule affiche une <b>autocomplétion</b> des
      fonctions (<kbd>Tab</kbd> pour accepter) et surligne les cellules référencées.</li>
  <li>Le recalcul est <b>incrémental</b> : seules les cellules dépendant d'une
      modification sont recalculées ; les références circulaires sont détectées.</li>
</ul>

<h2>Erreurs de formule</h2>
<table>
  <tr><th>Code</th><th>Signification</th></tr>
  <tr><td class="error">#DIV/0!</td><td>Division par zéro</td></tr>
  <tr><td class="error">#REF!</td><td>Référence invalide (cellule supprimée)</td></tr>
  <tr><td class="error">#NOM?</td><td>Nom de fonction inconnu</td></tr>
  <tr><td class="error">#VALEUR!</td><td>Type de valeur inapproprié</td></tr>
  <tr><td class="error">#SYNTAXE!</td><td>Syntaxe de formule incorrecte</td></tr>
  <tr><td class="error">#CIRC!</td><td>Référence circulaire détectée</td></tr>
  <tr><td class="error">#ARG!</td><td>Argument invalide</td></tr>
</table>
<p>Le code et le message de l'erreur sont affichés dans la barre d'état lorsque
la cellule en erreur est active.</p>
""",
    ),
    (
        "Mise en forme",
        """
<h1>Mise en forme des cellules</h1>

<h2>Dialogue complet</h2>
<p><b>Format → Format de cellule</b> (<kbd>Ctrl+1</kbd>) : police, taille,
gras/italique/souligné, couleurs de texte et de fond, alignements horizontal et
vertical, bordures, format numérique, avec aperçu sur la valeur de la cellule.</p>

<h2>Actions rapides (menu Format et barre d'outils)</h2>
<ul>
  <li><b>Caractère</b> : Gras <kbd>Ctrl+B</kbd>, Italique <kbd>Ctrl+I</kbd>,
      Souligné <kbd>Ctrl+U</kbd> (boutons à bascule reflétant la cellule active).</li>
  <li><b>Couleurs</b> : Couleur du texte…, Couleur de fond…</li>
  <li><b>Alignement</b> : gauche / centre / droite, haut / milieu / bas.</li>
  <li><b>Bordures</b> : toutes, contour extérieur, inférieure, aucune.</li>
  <li><b>Effacer la mise en forme</b> : réinitialise le style de la sélection.</li>
</ul>

<h2>Formats de nombre</h2>
<ul>
  <li>Standard, Nombre (1 234,56), Monétaire (€), Pourcentage (%), Date (JJ/MM/AAAA).</li>
  <li><b>Format personnalisé…</b> : motif libre, ex. <code>#,##0.0 "kg"</code>,
      <code>0.00%</code>, <code>dd/mm/yyyy</code>.</li>
</ul>

<h2>Fusion de cellules</h2>
<ul>
  <li><b>Fusionner</b> : sélectionnez une plage d'au moins deux cellules puis
      Format → Fusionner les cellules (le contenu de la cellule supérieure gauche est conservé).</li>
  <li><b>Scinder</b> : Format → Scinder les cellules sur une plage fusionnée.</li>
  <li>Les fusions sont persistées dans <code>.mxl</code> et exportées vers <code>.xlsx</code>.</li>
</ul>

<h2>Mise en forme conditionnelle (MFC)</h2>
<p><b>Format → Mise en forme conditionnelle…</b> : définissez des règles
dynamiques (opérateurs, seuils, couleurs) appliquées à une plage ; les règles
sont réévaluées à chaque modification et persistées avec le classeur.</p>
""",
    ),
    (
        "Données",
        """
<h1>Trier, filtrer, rechercher, dédoublonner</h1>

<h2>Tri</h2>
<ul>
  <li><b>Tri dialogué</b> : Données → Trier… — choisissez la colonne clé, le sens
      (croissant/décroissant), le mode de comparaison (auto, texte, nombre…) et
      indiquez si la première ligne est un en-tête. Si une plage est sélectionnée,
      le tri est limité à cette plage.</li>
  <li><b>Tri rapide</b> : Données → Tri rapide croissant (A → Z) ou décroissant
      (Z → A) sur la colonne de la cellule active, en-tête exclu.</li>
  <li>Le tri est <b>cohérent par ligne</b> : toutes les cellules d'une ligne
      se déplacent ensemble, et les formules sont recalculées ensuite.</li>
</ul>

<h2>Filtres</h2>
<ul>
  <li>Données → <b>Filtrer la colonne active…</b> : choisissez les valeurs à
      conserver ou un filtre « contient » ; les lignes non retenues sont masquées.</li>
  <li>Données → <b>Effacer tous les filtres</b> réaffiche tout.</li>
</ul>

<h2>Recherche</h2>
<p>Édition → <b>Rechercher…</b> (<kbd>Ctrl+F</kbd>) : recherche dans la feuille
active ou tout le classeur, avec options <b>respect de la casse</b> et
<b>cellule entière</b>. Les résultats sont parcourus avec Suivant/Précédent ;
la cellule trouvée est sélectionnée et défilée à l'écran.</p>

<h2>Doublons</h2>
<p>Données → <b>Supprimer les doublons…</b> : sélectionnez les colonnes clés de
comparaison (et indiquez la présence d'un en-tête) ; les lignes redondantes sont
supprimées et le nombre de lignes retirées est annoncé.</p>
""",
    ),
    (
        "Graphiques",
        """
<h1>Graphiques</h1>

<h2>Créer un graphique</h2>
<ul>
  <li>Sélectionnez une plage (ou laissez la plage de données utilisée être
      détectée) puis Insertion → <b>Graphique…</b> ou le bouton du panneau des
      graphiques.</li>
  <li>Choisissez le type : <b>Colonnes</b>, <b>Barres</b>, <b>Courbes</b> ou
      <b>Secteurs</b>, le titre, les séries et les étiquettes.</li>
  <li>Le graphique est <b>intégré à la feuille</b> : il apparaît dans le panneau
      latéral et est enregistré avec le classeur.</li>
</ul>

<h2>Gérer les graphiques</h2>
<ul>
  <li><b>Sélection</b> : cliquez un graphique du panneau — ses cellules sources
      sont surlignées dans la grille et la barre d'état résume sa plage.</li>
  <li><b>Modifier</b> : bouton d'édition du panneau (rouvre le dialogue avec les
      réglages actuels).</li>
  <li><b>Supprimer</b> : bouton de suppression du panneau (confirmation demandée).</li>
  <li>Le panneau s'ouvre automatiquement à la création d'un graphique ;
      Affichage → Panneau des graphiques le masque/affiche.</li>
</ul>

<p>Les graphiques utilisent <b>Matplotlib</b> pour le rendu.</p>
""",
    ),
    (
        "Presse-papiers",
        """
<h1>Presse-papiers, déplacement et incrémentation</h1>

<h2>Copier / Couper / Coller</h2>
<ul>
  <li><b>Copier</b> <kbd>Ctrl+C</kbd>, <b>Couper</b> <kbd>Ctrl+X</kbd>,
      <b>Coller</b> <kbd>Ctrl+V</kbd> sur des plages entières.</li>
  <li>Les <b>références relatives</b> des formules copiées sont décalées à la
      collage ; les références absolues (<code>$A$1</code>) restent fixes.</li>
  <li>Le presse-papiers est compatible <b>TSV système</b> : collez depuis ou vers
      d'autres applications (tableurs, éditeurs de texte). Si le contenu système
      correspond au dernier copiage interne, la version riche (formules, styles) est utilisée.</li>
</ul>

<h2>Déplacer une plage</h2>
<p>Maintenez <kbd>Alt</kbd> et faites glisser la sélection vers sa destination :
la plage est déplacée (et non copiée), avec décalage des formules relatives.</p>

<h2>Poignée d'incrémentation</h2>
<ul>
  <li>Faites glisser la <b>poignée bleue</b> (coin bas-droit de la sélection) :
      les nombres sont <b>incrémentés</b> (+1, séries), le texte/dates étendus
      et les formules recopiées avec décalage relatif. Un aperçu de la valeur
      suivante s'affiche en info-bulle pendant le glissement.</li>
  <li>Maintenez <kbd>Ctrl</kbd> pendant le glissement pour <b>copier sans
      incrémenter</b> (recopie à l'identique).</li>
  <li><kbd>Ctrl+D</kbd> (« Incrémenter vers le bas (+1) ») : étend la première
      ligne de la sélection vers le bas sur plusieurs lignes.</li>
</ul>
""",
    ),
    (
        "Annuler et historique",
        """
<h1>Annuler / Rétablir et historique des commandes</h1>

<h2>Annuler / Rétablir</h2>
<ul>
  <li><kbd>Ctrl+Z</kbd> annule, <kbd>Ctrl+Y</kbd> (ou <kbd>Ctrl+Shift+Z</kbd>)
      rétablit — jusqu'à <b>50 actions</b>.</li>
  <li>Couvre les saisies, mises en forme, fusions, tris, doublons, graphiques,
      feuilles, collages, déplacements, macros… Le menu Édition affiche la
      description de l'action annulable/rétablissable.</li>
</ul>

<h2>Historique des commandes (Ctrl+H)</h2>
<p>Édition → <b>Historique des commandes…</b> (<kbd>Ctrl+H</kbd>) ouvre le
journal de toutes les commandes et formules tapées :</p>
<ul>
  <li><b>Recherche et filtres</b> par classeur, feuille, catégorie, action ;</li>
  <li><b>Réapplication</b> d'une commande dans la cellule active ou insertion
      dans la barre de formule ;</li>
  <li><b>Export</b> du journal ;</li>
  <li>Option <b>« Conserver l'historique des commandes »</b> (Édition) : elle
      est proposée au premier lancement et modifiable à tout moment.</li>
</ul>

<div class="note">ℹ️ Annuler/Rétablir (sessions en cours) et l'historique des
commandes (journal consultable) sont deux mécanismes distincts et complémentaires.</div>
""",
    ),
    (
        "Macros",
        """
<h1>Macros</h1>

<h2>Enregistrer une macro</h2>
<ol>
  <li>Macros → <b>Enregistrer une macro…</b> (ou via le gestionnaire) : donnez un
      nom, une description, un <b>raccourci</b> optionnel, la <b>portée</b>
      (Classeur ou Perso) et le mode de références (absolu/relatif).</li>
  <li>Effectuez vos actions : saisies, effacements, styles, formats numériques,
      bordures, insertions/suppressions de lignes/colonnes, tris, filtres,
      fusions, incréments… L'indicateur <b>● REC</b> de la barre d'état affiche
      le nom et le nombre d'étapes.</li>
  <li>Macros → <b>Arrêter l'enregistrement</b> : la macro est sauvegardée si au
      moins une étape a été capturée.</li>
</ol>

<h2>Références relatives</h2>
<p>Avec <b>Macros → Utiliser les références relatives</b>, les positions
enregistrées deviennent des <b>décalages par rapport à la cellule active au
début de l'enregistrement</b> : la macro s'adapte à l'endroit où elle est exécutée.
En mode absolu, les adresses exactes sont rejouées telles quelles.</p>

<h2>Exécuter et gérer</h2>
<ul>
  <li><b>Menu Macros</b> : chaque macro enregistrée apparaît avec sa portée
      (<i>[Classeur]</i> enregistrée dans le fichier <code>.mxl</code>,
      <i>[Perso]</i> dans la bibliothèque personnelle
      <code>~/.local/share/Mini-Excel</code>) et son raccourci est actif.</li>
  <li><b>Gestionnaire</b> : Macros → Gestionnaire de macros… (<kbd>Alt+F8</kbd>) :
      exécuter (avec répétition ×N), renommer, modifier, supprimer, exporter.</li>
  <li>L'exécution est <b>annulable en bloc</b> : une seule entrée
      « Macro : nom » dans l'historique — <kbd>Ctrl+Z</kbd> restaure l'état d'avant la macro.</li>
  <li>Si une étape échoue (feuille absente, plage invalide…), l'exécution
      s'interrompt avec un message d'erreur et l'état du classeur est restauré.</li>
</ul>
""",
    ),
    (
        "Raccourcis",
        """
<h1>Raccourcis clavier et souris</h1>

<h2>Fichiers</h2>
<table>
  <tr><th>Raccourci</th><th>Action</th></tr>
  <tr><td><kbd>Ctrl+N</kbd></td><td>Nouveau classeur</td></tr>
  <tr><td><kbd>Ctrl+O</kbd></td><td>Ouvrir…</td></tr>
  <tr><td><kbd>Ctrl+S</kbd></td><td>Enregistrer</td></tr>
  <tr><td><kbd>Ctrl+Shift+S</kbd></td><td>Enregistrer sous…</td></tr>
  <tr><td><kbd>Ctrl+P</kbd></td><td>Imprimer</td></tr>
  <tr><td><kbd>Ctrl+Q</kbd></td><td>Quitter</td></tr>
</table>

<h2>Édition</h2>
<table>
  <tr><th>Raccourci</th><th>Action</th></tr>
  <tr><td><kbd>Ctrl+Z</kbd> / <kbd>Ctrl+Y</kbd> (<kbd>Ctrl+Shift+Z</kbd>)</td><td>Annuler / Rétablir</td></tr>
  <tr><td><kbd>Ctrl+X</kbd> / <kbd>Ctrl+C</kbd> / <kbd>Ctrl+V</kbd></td><td>Couper / Copier / Coller</td></tr>
  <tr><td><kbd>Ctrl+D</kbd></td><td>Incrémenter vers le bas (+1)</td></tr>
  <tr><td><kbd>F2</kbd></td><td>Modifier la cellule</td></tr>
  <tr><td><kbd>Suppr</kbd></td><td>Effacer le contenu</td></tr>
  <tr><td><kbd>Ctrl+F</kbd></td><td>Rechercher…</td></tr>
  <tr><td><kbd>Ctrl+H</kbd></td><td>Historique des commandes…</td></tr>
</table>

<h2>Format et insertion</h2>
<table>
  <tr><th>Raccourci</th><th>Action</th></tr>
  <tr><td><kbd>Ctrl+1</kbd></td><td>Format de cellule…</td></tr>
  <tr><td><kbd>Ctrl+B</kbd> / <kbd>Ctrl+I</kbd> / <kbd>Ctrl+U</kbd></td><td>Gras / Italique / Souligné</td></tr>
  <tr><td><kbd>Shift+F3</kbd></td><td>Catalogue des fonctions (fx)</td></tr>
</table>

<h2>Macros et aide</h2>
<table>
  <tr><th>Raccourci</th><th>Action</th></tr>
  <tr><td><kbd>Alt+F8</kbd></td><td>Gestionnaire de macros</td></tr>
  <tr><td><kbd>F1</kbd></td><td>Documentation complète (cette fenêtre)</td></tr>
</table>

<h2>Souris</h2>
<table>
  <tr><th>Geste</th><th>Action</th></tr>
  <tr><td><kbd>Alt</kbd> + glisser-déposer</td><td>Déplacer la plage sélectionnée</td></tr>
  <tr><td>Glisser la poignée bleue</td><td>Incrémenter / étendre la série</td></tr>
  <tr><td><kbd>Ctrl</kbd> + glisser la poignée</td><td>Recopier sans incrémenter</td></tr>
  <tr><td>Clic droit</td><td>Menu contextuel (couper, copier, coller, incrémenter, formater, insérer, fusionner…)</td></tr>
  <tr><td>Double-clic (cellule)</td><td>Éditer la cellule</td></tr>
  <tr><td>Double-clic (onglet)</td><td>Renommer la feuille</td></tr>
</table>
""",
    ),
    (
        "Dépannage",
        """
<h1>Questions fréquentes et dépannage</h1>

<h2>Formules</h2>
<ul>
  <li><b><span class="error">#NOM?</span></b> : vérifiez l'orthographe de la
      fonction (les alias anglais sont acceptés).</li>
  <li><b><span class="error">#SYNTAXE!</span></b> : le séparateur d'arguments est
      le point-virgule <code>;</code> ; une formule commence par <code>=</code>.</li>
  <li><b><span class="error">#CIRC!</span></b> : la formule se référence
      elle-même, directement ou indirectement.</li>
  <li><b><span class="error">#REF!</span></b> : la cellule référencée a été
      supprimée — corrigez la formule ou annulez (Ctrl+Z).</li>
</ul>

<h2>Fichiers</h2>
<ul>
  <li><b>Le titre affiche « * »</b> : des modifications ne sont pas enregistrées
      (<kbd>Ctrl+S</kbd>).</li>
  <li><b>Une sauvegarde de récupération est proposée au lancement</b> :
      l'application s'est arrêtée brutalement ; acceptez pour retrouver vos
      données, ou refusez pour partir d'un classeur vierge.</li>
  <li><b>Avertissements de compatibilité .xlsx</b> : certains éléments Excel
      (fonctions non supportées, formats exotiques) peuvent être simplifiés ;
      la liste est affichée après l'opération.</li>
</ul>

<h2>Affichage</h2>
<ul>
  <li><b>Lignes masquées</b> : un filtre est actif — Données → Effacer tous les filtres.</li>
  <li><b>Barre d'outils / formule / panneau disparus</b> : menu Affichage.</li>
  <li><b>Indicateur ● REC permanent</b> : un enregistrement de macro est en cours —
      Macros → Arrêter l'enregistrement.</li>
</ul>

<h2>Emplacements des données</h2>
<table>
  <tr><th>Donnée</th><th>Emplacement</th></tr>
  <tr><td>Classeurs</td><td>où vous les enregistrez (<code>.mxl</code>)</td></tr>
  <tr><td>Sauvegardes de récupération</td><td><code>~/.local/share/Mini-Excel/recovery</code></td></tr>
  <tr><td>Macros personnelles et préférences</td><td><code>~/.local/share/Mini-Excel</code></td></tr>
</table>
""",
    ),
]


class DocumentationDialog(QDialog):
    """Fenêtre de documentation complète avec sommaire et recherche."""

    def __init__(self, parent: Any = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Documentation de Mini-Excel")
        self.resize(1000, 720)

        self._titles = [title for title, _ in _SECTIONS]
        self._bodies = [f"{_HEADER}\n{body}" for _, body in _SECTIONS]

        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        search_row = QHBoxLayout()
        self.search_edit = QLineEdit(self)
        self.search_edit.setPlaceholderText(
            "Rechercher dans les titres de sections (ex : filtre, macro, Ctrl+…)"
        )
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(self._filter_sections)
        search_row.addWidget(self.search_edit, stretch=1)

        home_btn = QPushButton("Première page", self)
        home_btn.clicked.connect(self._go_home)
        search_row.addWidget(home_btn)
        layout.addLayout(search_row)

        splitter = QSplitter(Qt.Orientation.Horizontal, self)

        self.section_list = QListWidget(self)
        self.section_list.addItems(self._titles)
        self.section_list.setCurrentRow(0)
        self.section_list.currentRowChanged.connect(self._on_section_changed)
        splitter.addWidget(self.section_list)

        self.browser = QTextBrowser(self)
        self.browser.setOpenExternalLinks(False)
        self.browser.setSearchPaths([])
        font = QFont()
        font.setPointSize(10)
        self.browser.setFont(font)
        splitter.addWidget(self.browser)

        splitter.setSizes([230, 770])
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        layout.addWidget(splitter, stretch=1)

        self._set_document(0)

    # ------------------------------------------------------------------
    # Navigation
    # ------------------------------------------------------------------

    def _set_document(self, row: int) -> None:
        if not 0 <= row < len(self._bodies):
            return
        self.browser.setHtml(self._bodies[row])
        self.browser.verticalScrollBar().setValue(0)

    def _on_section_changed(self, row: int) -> None:
        self._set_document(row)

    def _filter_sections(self, text: str) -> None:
        needle = text.strip().lower()
        for row in range(self.section_list.count()):
            item = self.section_list.item(row)
            title = self._titles[row].lower()
            body = self._bodies[row].lower()
            match = not needle or needle in title or needle in body
            item.setHidden(not match)
        if needle:
            for row in range(self.section_list.count()):
                if not self.section_list.item(row).isHidden():
                    if self.section_list.currentRow() != row:
                        self.section_list.setCurrentRow(row)
                    break

    def _go_home(self) -> None:
        self.search_edit.clear()
        self.section_list.setCurrentRow(0)

    # ------------------------------------------------------------------
    # Ouverture pratique depuis ailleurs dans l'application
    # ------------------------------------------------------------------

    def show_section(self, title: str) -> None:
        """Sélectionne et affiche la section dont le titre commence par `title`."""
        for row, section_title in enumerate(self._titles):
            if section_title.lower().startswith(title.strip().lower()):
                self.search_edit.clear()
                self.section_list.setCurrentRow(row)
                return


def open_documentation(parent: Any = None, section: str | None = None) -> DocumentationDialog:
    """Crée et affiche la fenêtre de documentation (non modale)."""
    dlg = DocumentationDialog(parent)
    if section:
        dlg.show_section(section)
    dlg.setWindowModality(Qt.WindowModality.NonModal)
    dlg.show()
    dlg.raise_()
    dlg.activateWindow()
    return dlg

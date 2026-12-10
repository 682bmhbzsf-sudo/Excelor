// Scénario du tutoriel vidéo Mini-Excel (français).
// La vidéo est tournée sur la page de démonstration statique /demo/ qui
// présente des captures d'écran réelles de l'application (public/tutoriel/).
// Aucune adresse de site ni de dépôt n'est citée dans la narration.
import { defineScenario, type RuntimeStep } from '@nouhailler/video-studio'

export default defineScenario<RuntimeStep>({
  id: 'tutoriel-fr',
  video: {
    title: 'Tutoriel Mini-Excel : apprendre le tableur en 4 minutes',
    language: 'fr',
    voiceEnabled: true,
    resolution: { width: 1920, height: 1080 },
    fps: 30,
    clock: '2026-12-10T21:30:00+01:00',
    intro: {
      title: 'Tutoriel Mini-Excel',
      tagline: 'Votre tableur de bureau, pas à pas',
      narration:
        'Bienvenue dans ce tutoriel Mini-Excel. En quelques minutes, vous allez découvrir ' +
        'les écrans de l’application et apprendre à saisir des formules, mettre en forme ' +
        'vos données, les trier, les filtrer et créer des graphiques. ' +
        'Mini-Excel est un tableur de bureau autonome : vos données restent sur votre ordinateur.',
    },
    outro: {
      title: 'À vous de jouer',
      bullets: [
        'Naviguer dans la grille, la barre de formule et les feuilles',
        'Écrire des formules et choisir une fonction dans le catalogue',
        'Mettre en forme les cellules et appliquer des règles conditionnelles',
        'Trier, filtrer et rechercher dans vos données',
        'Créer des graphiques intégrés à vos feuilles',
        'Macros, historique, documentation F1 et sauvegarde automatique',
      ],
      links: [],
      narration:
        'Vous savez maintenant naviguer dans Mini-Excel, écrire des formules, mettre en forme ' +
        'vos cellules, organiser vos données et créer des graphiques. Explorez aussi les macros, ' +
        'l’historique et la documentation intégrée. La commande d’installation figure dans la ' +
        'documentation du projet. Bonnes feuilles de calcul !',
    },
    firstChapter: 'Premier lancement',
  },
  scenario: {
    name: 'tutoriel-fr',
    label: 'Tutoriel Mini-Excel (FR)',
    steps: [
      // ——— Introduction ———
      { type: 'highlight', target: 'start-btn',
        narrate: 'Le tutoriel parcourt sept chapitres, du premier lancement jusqu’aux fonctions avancées.',
        video: { zoom: 1.15 } },

      // ——— Chapitre 1 : premier lancement ———
      { type: 'navigate', target: 'nav-ch1',
        narrate: 'Commençons par le premier lancement.',
        video: { chapter: 'Premier lancement', transition: 'fade' } },
      { type: 'highlight', target: 'cap-ch1',
        narrate: 'Au premier lancement, Mini-Excel affiche un écran de bienvenue.' },
      { type: 'highlight', target: 'm-legal',
        narrate: 'Cette zone présente les mentions légales. Elle précise un point important : ' +
          'vous restez l’unique responsable des données que vous saisissez dans l’application.',
        video: { zoom: 1.25, readingPause: true } },
      { type: 'highlight', target: 'm-accept',
        narrate: 'Cochez la case d’acceptation, puis cliquez sur « Commencer à utiliser Mini-Excel » ' +
          'pour rejoindre la grille de calcul.',
        video: { zoom: 1.3 } },

      // ——— Chapitre 2 : interface principale ———
      { type: 'navigate', target: 'nav-ch2',
        narrate: 'Voici l’interface principale, celle que vous utiliserez tous les jours.',
        video: { chapter: 'L’interface principale', transition: 'fade' } },
      { type: 'highlight', target: 'm-toolbar',
        narrate: 'En haut, la barre d’outils rassemble les actions courantes : gras, italique, ' +
          'couleurs, alignements, formats monétaire et pourcentage.',
        video: { zoom: 1.3 } },
      { type: 'highlight', target: 'm-formulabar',
        narrate: 'Juste en dessous, la barre de formule affiche le contenu exact de la cellule sélectionnée.',
        video: { zoom: 1.3 } },
      { type: 'highlight', target: 'm-tabs',
        narrate: 'En bas, les onglets permettent de gérer plusieurs feuilles dans le même classeur. ' +
          'Ici, la feuille Budget contient un exemple de dépenses mensuelles.',
        video: { zoom: 1.2 } },
      { type: 'click', target: 'next-ch2',
        narrate: 'Sélectionnons maintenant la cellule E8, qui contient le total général.' },
      { type: 'highlight', target: 'm-cellref',
        narrate: 'À gauche de la barre de formule, la zone de nom indique l’adresse de la cellule : E8.',
        video: { zoom: 1.35 } },
      { type: 'highlight', target: 'm-formula-field',
        narrate: 'Son contenu s’affiche ici : une formule. Nous la décortiquons au chapitre suivant.',
        video: { zoom: 1.35 } },
      { type: 'highlight', target: 'm-cell-e8',
        narrate: 'Dans la grille, la cellule sélectionnée est encadrée et son résultat, quinze mille ' +
          'quarante-cinq, apparaît dans la barre d’état.',
        video: { zoom: 1.3 } },

      // ——— Chapitre 3 : formules et fonctions ———
      { type: 'navigate', target: 'nav-ch3',
        narrate: 'Passons aux formules, la force d’un tableur.',
        video: { chapter: 'Formules et fonctions', transition: 'fade' } },
      { type: 'highlight', target: 'm-somme-range',
        narrate: 'Une formule commence toujours par le signe égal. =SOMME, majuscule E 2, deux-points, ' +
          'E 7 additionne la plage située de la cellule E2 à la cellule E7.',
        video: { zoom: 1.3, readingPause: true } },
      { type: 'highlight', target: 'cap-ch3a',
        narrate: 'Le grand intérêt : si vous modifiez un montant de mars, ce total se recalcule ' +
          'immédiatement, ainsi que tous les totaux du tableau.' },
      { type: 'click', target: 'next-ch3',
        narrate: 'Pour découvrir toutes les fonctions disponibles, ouvrons le catalogue.' },
      { type: 'highlight', target: 'm-catalogue-search',
        narrate: 'La recherche filtre le catalogue en temps réel. Tapez « moyenne » pour retrouver ' +
          'la fonction MOYENNE.',
        video: { zoom: 1.3 } },
      { type: 'highlight', target: 'm-catalogue-list',
        narrate: 'Chaque fiche décrit la fonction, sa catégorie et un exemple. Vous retrouverez SOMME, ' +
          'MOYENNE, MIN, MAX, SI, ET, OU, SOMME.SI, NB.SI, ARRONDI, AUJOURDHUI ou CONCAT. ' +
          'Les noms anglais, comme SUM, fonctionnent aussi.',
        video: { zoom: 1.15, readingPause: true } },

      // ——— Chapitre 4 : mise en forme ———
      { type: 'navigate', target: 'nav-ch4',
        narrate: 'Voyons maintenant la mise en forme.',
        video: { chapter: 'Mise en forme', transition: 'fade' } },
      { type: 'highlight', target: 'm-title-merged',
        narrate: 'Ici, le titre a été fusionné sur plusieurs colonnes et mis en couleurs.',
        video: { zoom: 1.3 } },
      { type: 'highlight', target: 'm-currency-col',
        narrate: 'Les montants utilisent un format monétaire : ils s’affichent en euros, avec deux ' +
          'décimales, même si vous tapez un nombre simple.',
        video: { zoom: 1.3 } },
      { type: 'click', target: 'next-ch4-a',
        narrate: 'Tous ces réglages se trouvent dans la boîte « Format de cellule ».' },
      { type: 'highlight', target: 'm-format-tabs',
        narrate: 'Quatre onglets : police et couleurs, alignement, bordures, et format numérique ' +
          'pour la monnaie, les pourcentages et les dates.',
        video: { zoom: 1.25 } },
      { type: 'click', target: 'next-ch4-b',
        narrate: 'La mise en forme conditionnelle va plus loin : elle colore les cellules automatiquement.' },
      { type: 'highlight', target: 'm-cond-rule',
        narrate: 'La règle active s’applique à la plage B2 à E9 : elle colore en rouge clair les ' +
          'montants inférieurs à mille euros.',
        video: { zoom: 1.25 } },
      { type: 'highlight', target: 'm-cond-newrule',
        narrate: 'Pour créer une règle, choisissez la plage, la condition, la valeur de comparaison ' +
          'et le style appliqué. Idéal pour repérer d’un coup d’œil les petites dépenses.',
        video: { zoom: 1.2, readingPause: true } },

      // ——— Chapitre 5 : trier et filtrer ———
      { type: 'navigate', target: 'nav-ch5',
        narrate: 'Organisons nos données avec le tri et les filtres.',
        video: { chapter: 'Trier et filtrer', transition: 'fade' } },
      { type: 'highlight', target: 'm-tri-col',
        narrate: 'Pour trier, choisissez d’abord la colonne clé : par exemple, les dépenses de mars.',
        video: { zoom: 1.3 } },
      { type: 'highlight', target: 'm-tri-order',
        narrate: 'Puis l’ordre, croissant ou décroissant, et indiquez si la première ligne contient ' +
          'des en-têtes. Les lignes entières sont réorganisées, formules comprises.',
        video: { zoom: 1.25, readingPause: true } },
      { type: 'click', target: 'next-ch5',
        narrate: 'Les filtres masquent temporairement les lignes qui ne vous intéressent pas.' },
      { type: 'highlight', target: 'm-filtre-contains',
        narrate: 'Vous pouvez imposer un texte à contenir.',
        video: { zoom: 1.3 } },
      { type: 'highlight', target: 'm-filtre-values',
        narrate: 'Ou cocher les valeurs à afficher, catégorie par catégorie. Rien n’est supprimé : ' +
          'les lignes masquées réapparaissent en un clic.',
        video: { zoom: 1.2 } },

      // ——— Chapitre 6 : graphiques ———
      { type: 'navigate', target: 'nav-ch6',
        narrate: 'Un tableur sert aussi à visualiser : créons un graphique.',
        video: { chapter: 'Graphiques', transition: 'fade' } },
      { type: 'highlight', target: 'm-chart-panel',
        narrate: 'Après avoir sélectionné les catégories et la colonne de mars, ce graphique en ' +
          'colonnes s’affiche dans un panneau intégré à la feuille.',
        video: { zoom: 1.2, readingPause: true } },
      { type: 'click', target: 'next-ch6',
        narrate: 'La configuration se fait en quelques choix.' },
      { type: 'highlight', target: 'm-chart-type',
        narrate: 'Quatre types : colonnes, barres, courbes et secteurs. On nomme le graphique, on ' +
          'vérifie les catégories et les séries, et le panneau se met à jour.',
        video: { zoom: 1.25 } },

      // ——— Chapitre 7 : productivité et sécurité ———
      { type: 'navigate', target: 'nav-ch7',
        narrate: 'Dernier chapitre : les outils qui font gagner du temps.',
        video: { chapter: 'Productivité et sécurité', transition: 'fade' } },
      { type: 'highlight', target: 'm-macro-actions',
        narrate: 'Les macros enregistrent une série d’actions répétitives, puis la rejouent en un ' +
          'clic, autant de fois que nécessaire.',
        video: { zoom: 1.25 } },
      { type: 'click', target: 'next-ch7-a',
        narrate: 'L’historique des commandes complète ce dispositif.' },
      { type: 'highlight', target: 'm-hist-list',
        narrate: 'Chaque saisie et chaque action est journalisée : date, cellule cible, valeur. ' +
          'Vous pouvez remettre une ancienne formule dans la barre de formule ou exporter ' +
          'l’historique en CSV.',
        video: { zoom: 1.2, readingPause: true } },
      { type: 'click', target: 'next-ch7-b',
        narrate: 'En cas de doute, l’aide est intégrée.' },
      { type: 'highlight', target: 'm-doc-summary',
        narrate: 'La touche F 1 ouvre une documentation complète, consultable hors ligne : ' +
          'formules, mise en forme, données, graphiques et raccourcis.',
        video: { zoom: 1.2 } },
      { type: 'click', target: 'next-ch7-c',
        narrate: 'Enfin, les paramètres système.' },
      { type: 'highlight', target: 'm-param-version',
        narrate: 'Ils affichent la version et les licences. Et pour travailler sereinement, ' +
          'Mini-Excel annule et rétablit jusqu’à cinquante actions, sauvegarde automatiquement ' +
          'votre classeur toutes les soixante secondes et récupère votre travail après un incident.',
        video: { zoom: 1.15, readingPause: true } },
      { type: 'navigate', target: 'goto-outro',
        narrate: 'Vous avez fait le tour des fonctions essentielles.',
        video: { chapter: 'Conclusion', transition: 'fade' } },
      { type: 'highlight', target: 'outro-card', narrate: 'Place à la pratique !' },
    ],
  },
})

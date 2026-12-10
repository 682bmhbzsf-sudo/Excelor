/**
 * Configuration centrale de la landing page Mini-Excel.
 * Modifier les valeurs ici pour faire évoluer les liens sans toucher aux composants.
 */

export const SITE = {
  name: "Mini-Excel",
  tagline: "Votre tableur. Votre ordinateur. Votre liberté.",
  version: "1.1.0",
  repoUrl: "https://github.com/682bmhbzsf-sudo/Excelor",
  docsUrl: "https://github.com/682bmhbzsf-sudo/Excelor#readme",
  installDocsUrl: "https://github.com/682bmhbzsf-sudo/Excelor#installation--lancement-sur-linux-debian-13",
  pythonVersion: "3.11+",
  os: "Debian 13",
  testsCount: 71,
  /**
   * URL de téléchargement direct (GitHub Releases, paquet .deb, …).
   * Release v1.1.0 : paquet Debian « mini-excel_1.1.0_all.deb » (landing page incluse).
   */
  downloadUrl:
    "https://github.com/682bmhbzsf-sudo/Excelor/releases/download/v1.1.0/mini-excel_1.1.0_all.deb",
};

export const INSTALL_STEPS = [
  {
    label: "1. Prérequis système (Debian 13)",
    code: "sudo apt update\nsudo apt install -y python3 python3-venv python3-pip libegl1 libxkbcommon-x11-0 libxcb-cursor0",
  },
  {
    label: "2. Installation complète (lanceur + icône)",
    code: "bash mini_excel/packaging/install_debian.sh",
  },
  {
    label: "Lancement direct depuis le dépôt",
    code: "bash mini_excel/run_mini_excel.sh",
  },
] as const;

/**
 * Installation en une seule commande : le script télécharge le paquet .deb
 * de la release et l'installe (venv et dépendances créés automatiquement).
 */
export const ONE_LINE_INSTALL =
  "curl -fsSL https://raw.githubusercontent.com/682bmhbzsf-sudo/Excelor/main/install.sh | bash";

export interface GalleryImage {
  src: string;
  caption: string;
  description: string;
}

/**
 * Captures d'écran authentiques de l'application (générées depuis Mini-Excel).
 * Ajouter ici les futures captures (mise en forme, graphiques, filtres…)
 * : la galerie et la lightbox se mettent à jour automatiquement.
 */
export const GALLERY: GalleryImage[] = [
  {
    src: "/screenshots/interface-principale.png",
    caption: "Interface principale et grille de calcul",
    description:
      "Grille virtualisée, barre de formules avec surlignage des références, formats de nombres, barre d'outils iconée et onglets multi-feuilles.",
  },
  {
    src: "/screenshots/menu-hamburger.png",
    caption: "Menu hamburger ☰ — tout est à portée de clic",
    description:
      "Toutes les fonctionnalités regroupées par catégorie avec des icônes, pour trouver chaque outil sans fouiller les menus.",
  },
  {
    src: "/screenshots/documentation.png",
    caption: "Documentation intégrée (F1)",
    description:
      "14 sections expliquées pour les débutants, avec sommaire et recherche, accessibles en un clic depuis l'application.",
  },
  {
    src: "/screenshots/parametres-systeme.png",
    caption: "Paramètres système",
    description:
      "Version de l'application, dates (version courante, sortie, dernière vérification) et vérification des dépendances.",
  },
  {
    src: "/screenshots/licences.png",
    caption: "Bibliothèques open source et licences",
    description:
      "Transparence totale : la liste des bibliothèques utilisées et de leurs licences, consultable dans l'application.",
  },
  {
    src: "/screenshots/onboarding.png",
    caption: "Onboarding et mentions légales",
    description:
      "Un écran de bienvenue clair au premier lancement, avec installation de l'application en un clic.",
  },
];

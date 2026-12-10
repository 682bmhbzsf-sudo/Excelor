// Configuration video-studio pour Mini-Excel (Excelor).
// Le tutoriel est tourné sur une page de démonstration statique (public/demo/)
// qui présente des captures d'écran réelles de l'application PySide6.
// Doc : https://github.com/nouhailler/video-studio#readme
import { defineVideoConfig } from '@nouhailler/video-studio'
import presentation from './scenarios/presentation-fr'
import tutorielFr from './scenarios/tutoriel-fr'

export default defineVideoConfig({
  name: 'Mini-Excel',
  app: {
    build: 'npm run build',
    staticDir: 'dist',
  },
  // Moteur injecté : les étapes ciblent des attributs data-demo-id posés
  // dans public/demo/index.html. La capture démarre directement sur /demo/.
  driver: { type: 'runtime', url: '/demo/', targetAttribute: 'data-demo-id' },
  layout: 'desktop',
  scenarios: [presentation, tutorielFr],
  validation: { sourceDirs: ['public/demo'] },
  theme: {
    brand: 'Mini-Excel',
    logo: 'assets/logo.png',
    // Aucune URL affichée : l'adresse du site et du dépôt peut changer.
    colors: { accent: '#1e7a46', accentLight: '#2e9e5b', accentDark: '#145c33' },
    labels: {
      chapter: 'Chapitre',
      tutorial: 'Tutoriel',
      intro: 'Introduction',
      outro: 'Conclusion',
    },
  },
  output: {
    // Rendu 1080p 30 i/s ; marge large pour ne jamais couper le rendu.
    timeoutMs: 300000,
  },
})

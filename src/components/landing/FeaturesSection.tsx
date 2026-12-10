/**
 * Grille des fonctionnalités principales, organisée par famille.
 */
import {BarChart3, Calculator, Paintbrush, ShieldCheck, Table2, Zap} from 'lucide-react';
import Reveal from './Reveal';

const FEATURE_GROUPS = [
  {
    icon: Calculator,
    title: 'Calculs et formules',
    items: [
      'SOMME, MOYENNE, MIN, MAX',
      'SI, ET, OU',
      'SOMME.SI, NB.SI',
      'ARRONDI, AUJOURDHUI, CONCAT',
      'Références relatives, absolues et mixtes',
      'Alias des fonctions en anglais',
    ],
  },
  {
    icon: Paintbrush,
    title: 'Mise en forme',
    items: [
      'Polices et couleurs',
      'Bordures et alignements',
      'Formats monétaires',
      'Pourcentages et dates',
      'Mise en forme conditionnelle',
      'Fusion de cellules',
    ],
  },
  {
    icon: Table2,
    title: 'Gestion des données',
    items: [
      'Tri numérique et alphabétique',
      'Filtres par colonne',
      'Recherche rapide',
      'Suppression des doublons',
      'Gestion de plusieurs feuilles',
    ],
  },
  {
    icon: BarChart3,
    title: 'Graphiques',
    items: [
      'Graphiques en colonnes',
      'Graphiques en barres',
      'Graphiques en courbes',
      'Graphiques circulaires',
      'Graphiques intégrés aux feuilles',
    ],
  },
  {
    icon: Zap,
    title: 'Productivité',
    items: [
      'Annuler et rétablir jusqu\u2019à 50 actions',
      'Copier, couper et coller des plages',
      'Ajustement automatique des références de formules',
      'Déplacement des plages par glisser-déposer',
    ],
  },
  {
    icon: ShieldCheck,
    title: 'Protection du travail',
    items: [
      'Sauvegarde automatique toutes les 60 secondes',
      'Récupération après incident',
      'Enregistrement dans le format natif .mxl',
    ],
  },
];

export default function FeaturesSection() {
  return (
    <section id="fonctionnalites" className="border-y border-slate-200 bg-slate-50 py-20">
      <div className="mx-auto max-w-7xl px-4 sm:px-6">
        <Reveal className="mx-auto max-w-2xl text-center">
          <h2 className="text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl">
            Tout ce dont vous avez besoin <span className="text-brand-600">au quotidien.</span>
          </h2>
          <p className="mt-4 text-lg text-slate-600">
            Des fonctionnalités essentielles, complètes et vérifiées par une suite de tests automatisés.
          </p>
        </Reveal>
        <div className="mt-12 grid gap-6 sm:grid-cols-2 lg:grid-cols-3">
          {FEATURE_GROUPS.map(({icon: Icon, title, items}, index) => (
            <Reveal key={title} delay={index * 0.06}>
              <article className="h-full rounded-xl border border-slate-200 bg-white p-6 shadow-sm">
                <div className="mb-4 flex items-center gap-3">
                  <span className="inline-flex rounded-lg bg-brand-100 p-2.5">
                    <Icon className="h-5 w-5 text-brand-700" />
                  </span>
                  <h3 className="text-base font-semibold text-slate-900">{title}</h3>
                </div>
                <ul className="space-y-2">
                  {items.map((item) => (
                    <li key={item} className="flex items-start gap-2 text-sm text-slate-600">
                      <span className="mt-1.5 h-1.5 w-1.5 shrink-0 rounded-full bg-brand-500" aria-hidden="true" />
                      {item}
                    </li>
                  ))}
                </ul>
              </article>
            </Reveal>
          ))}
        </div>
      </div>
    </section>
  );
}

/**
 * Formats de fichiers pris en charge, avec nuance honnête sur Excel.
 */
import {FileText, FileSpreadsheet, FileCode2, FileDown} from 'lucide-react';
import Reveal from './Reveal';

const FORMATS = [
  {
    icon: FileSpreadsheet,
    extension: '.mxl',
    title: 'Format natif Mini-Excel',
    description: 'Le format de référence du classeur : compact, atomique, fiable.',
    tag: 'Enregistrement',
  },
  {
    icon: FileSpreadsheet,
    extension: '.xlsx',
    title: 'Classeurs Excel',
    description: 'Importation et exportation via OpenPyXL, avec traduction des formules et des formats.',
    tag: 'Import + Export',
    highlight: true,
  },
  {
    icon: FileCode2,
    extension: '.csv',
    title: 'Fichiers CSV',
    description: 'Importation et exportation de la feuille active, séparateur et encodage au choix.',
    tag: 'Import + Export',
  },
  {
    icon: FileDown,
    extension: '.pdf',
    title: 'Documents PDF',
    description: 'Exportation de la feuille active, avec aperçu avant impression et mise en page.',
    tag: 'Export',
  },
];

export default function FormatsSection() {
  return (
    <section id="formats" className="bg-white py-20">
      <div className="mx-auto max-w-7xl px-4 sm:px-6">
        <Reveal className="mx-auto max-w-2xl text-center">
          <h2 className="text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl">
            Travaillez avec <span className="text-brand-600">vos fichiers habituels.</span>
          </h2>
        </Reveal>
        <div className="mt-12 grid gap-6 sm:grid-cols-2 lg:grid-cols-4">
          {FORMATS.map(({icon: Icon, extension, title, description, tag, highlight}, index) => (
            <Reveal key={extension} delay={index * 0.08}>
              <article
                className={
                  highlight
                    ? 'relative h-full rounded-xl border-2 border-brand-500 bg-brand-50/50 p-6 shadow-sm'
                    : 'h-full rounded-xl border border-slate-200 bg-white p-6 shadow-sm'
                }
              >
                {highlight && (
                  <span className="absolute -top-3 left-6 rounded-full bg-brand-600 px-3 py-0.5 text-xs font-semibold text-white">
                    Compatibilité Excel
                  </span>
                )}
                <div className="mb-4 flex items-center gap-3">
                  <Icon className="h-7 w-7 text-brand-600" />
                  <span className="font-mono text-xl font-bold text-slate-900">{extension}</span>
                </div>
                <h3 className="text-sm font-semibold text-slate-900">{title}</h3>
                <p className="mt-1.5 text-sm leading-relaxed text-slate-600">{description}</p>
                <span className="mt-4 inline-block rounded-full bg-slate-100 px-2.5 py-0.5 text-xs font-medium text-slate-600">
                  {tag}
                </span>
              </article>
            </Reveal>
          ))}
        </div>
        <Reveal className="mx-auto mt-8 max-w-3xl text-center" delay={0.1}>
          <p className="text-sm leading-relaxed text-slate-500">
            <strong className="text-slate-700">À noter :</strong> la compatibilité avec les fichiers Excel est une
            compatibilité <em>bureautique</em> couvrant les fonctionnalités prises en charge par Mini-Excel
            (cellules, formules courantes, mise en forme, graphiques). Mini-Excel n&rsquo;est pas affilié à
            Microsoft et ne prétend pas à une compatibilité totale avec toutes les fonctions avancées d&rsquo;Excel.
          </p>
        </Reveal>
      </div>
    </section>
  );
}

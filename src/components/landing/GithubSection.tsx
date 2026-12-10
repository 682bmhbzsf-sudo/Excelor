/**
 * Transparence du projet : stack technique, tests et lien GitHub.
 */
import {Blocks, Braces, CheckCheck, ExternalLink, FileSpreadsheet, FlaskConical, Package} from 'lucide-react';
import Reveal from './Reveal';
import {SITE} from './config';

const STACK = [
  {icon: Braces, label: `Python ${SITE.pythonVersion}`},
  {icon: Package, label: 'PySide6 / Qt6'},
  {icon: FileSpreadsheet, label: 'OpenPyXL'},
  {icon: Blocks, label: 'Matplotlib'},
  {icon: Blocks, label: 'Architecture modulaire'},
];

export default function GithubSection() {
  return (
    <section id="github" className="bg-slate-50 py-20">
      <div className="mx-auto max-w-5xl px-4 sm:px-6">
        <Reveal className="text-center">
          <h2 className="text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl">
            Un logiciel que vous pouvez découvrir <span className="text-brand-600">jusque dans son code.</span>
          </h2>
        </Reveal>

        <Reveal delay={0.1}>
          <div className="mt-10 flex flex-wrap justify-center gap-3">
            {STACK.map(({icon: Icon, label}) => (
              <span
                key={label}
                className="inline-flex items-center gap-2 rounded-full border border-slate-200 bg-white px-4 py-2 text-sm font-medium text-slate-700 shadow-sm"
              >
                <Icon className="h-4 w-4 text-brand-600" />
                {label}
              </span>
            ))}
          </div>
        </Reveal>

        <Reveal delay={0.15}>
          <div className="mx-auto mt-10 max-w-xl rounded-xl border border-brand-200 bg-white p-6 text-center shadow-sm">
            <FlaskConical className="mx-auto h-8 w-8 text-brand-600" />
            <p className="mt-3 text-lg font-semibold text-slate-900">
              <CheckCheck className="mr-1 inline h-5 w-5 text-brand-600" />
              {SITE.testsCount} tests automatisés
            </p>
            <p className="mt-1 text-sm text-slate-600">
              Une suite de tests couvre le moteur de formules, la mise en forme, les fichiers,
              les graphiques, les macros et l&rsquo;interface.
            </p>
          </div>
        </Reveal>

        <Reveal delay={0.2} className="mt-10 text-center">
          <a
            href={SITE.repoUrl}
            target="_blank"
            rel="noopener noreferrer"
            className="inline-flex items-center gap-2 rounded-lg bg-slate-900 px-6 py-3 text-sm font-semibold text-white shadow-sm transition-colors hover:bg-slate-800"
          >
            Voir le projet sur GitHub
            <ExternalLink className="h-4 w-4" />
          </a>
        </Reveal>
      </div>
    </section>
  );
}

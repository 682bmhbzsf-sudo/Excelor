/**
 * Instructions d'installation avec commandes copiables.
 */
import {AlertCircle, BookOpen, Terminal} from 'lucide-react';
import CopyButton from './CopyButton';
import Reveal from './Reveal';
import {INSTALL_STEPS, SITE} from './config';

export default function InstallationSection() {
  return (
    <section id="installation" className="bg-white py-20">
      <div className="mx-auto max-w-4xl px-4 sm:px-6">
        <Reveal className="text-center">
          <h2 className="text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl">
            Prêt à utiliser <span className="text-brand-600">Mini-Excel ?</span>
          </h2>
          <p className="mt-4 text-lg text-slate-600">
            Quelques commandes suffisent pour installer Mini-Excel sur Debian 13.
          </p>
        </Reveal>

        <Reveal delay={0.1}>
          <div className="mt-10 space-y-5">
            {INSTALL_STEPS.map((step) => (
              <div key={step.label} className="rounded-xl border border-slate-800 bg-slate-900 shadow-sm">
                <div className="flex items-center justify-between gap-3 border-b border-slate-800 px-4 py-2.5">
                  <span className="flex items-center gap-2 text-sm font-medium text-slate-300">
                    <Terminal className="h-4 w-4 text-brand-400" />
                    {step.label}
                  </span>
                  <CopyButton text={step.code} />
                </div>
                <pre className="overflow-x-auto px-4 py-3.5 text-sm leading-relaxed">
                  <code className="font-mono text-brand-300">{step.code}</code>
                </pre>
              </div>
            ))}
          </div>
        </Reveal>

        <Reveal delay={0.15} className="mt-8 space-y-3">
          <p className="flex items-start gap-2 text-sm text-slate-600">
            <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-brand-600" />
            Mini-Excel est conçu pour <strong className="text-slate-800">Debian 13</strong> et nécessite{' '}
            <strong className="text-slate-800">Python {SITE.pythonVersion}</strong> ou supérieur.
          </p>
          <p className="text-sm text-slate-600">
            Besoin de plus de détails ? Consultez la{' '}
            <a
              href={SITE.installDocsUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1 font-medium text-brand-700 underline decoration-brand-300 underline-offset-2 hover:text-brand-800"
            >
              documentation d&rsquo;installation
              <BookOpen className="h-3.5 w-3.5" />
            </a>{' '}
            ou la <a href="#documentation" className="font-medium text-brand-700 underline decoration-brand-300 underline-offset-2 hover:text-brand-800">documentation intégrée (F1)</a>.
          </p>
        </Reveal>
      </div>
    </section>
  );
}

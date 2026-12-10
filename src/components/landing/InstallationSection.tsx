/**
 * Instructions d'installation : une seule commande (curl) pour les débutants,
 * méthode manuelle détaillée repliée pour les utilisateurs avancés.
 */
import {MousePointerClick, ShieldCheck, Terminal} from 'lucide-react';
import CopyButton from './CopyButton';
import Reveal from './Reveal';
import {INSTALL_STEPS, ONE_LINE_INSTALL, SITE} from './config';

export default function InstallationSection() {
  return (
    <section id="installation" className="bg-white py-20">
      <div className="mx-auto max-w-4xl px-4 sm:px-6">
        <Reveal className="text-center">
          <h2 className="text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl">
            Prêt à utiliser <span className="text-brand-600">Mini-Excel ?</span>
          </h2>
          <p className="mt-4 text-lg text-slate-600">
            Une seule commande suffit pour installer Mini-Excel sur Debian 13.
          </p>
        </Reveal>

        {/* Installation en une commande */}
        <Reveal delay={0.1}>
          <div className="mt-10 overflow-hidden rounded-xl border-2 border-brand-500 shadow-sm">
            <div className="flex items-center justify-between gap-3 bg-brand-600 px-4 py-2.5">
              <span className="flex items-center gap-2 text-sm font-semibold text-white">
                <MousePointerClick className="h-4 w-4" />
                Installation en une commande — méthode recommandée
              </span>
              <CopyButton text={ONE_LINE_INSTALL} label="Copier la commande" />
            </div>
            <pre className="overflow-x-auto bg-slate-900 px-4 py-3.5 text-sm leading-relaxed">
              <code className="font-mono text-brand-300">{ONE_LINE_INSTALL}</code>
            </pre>
          </div>
          <div className="mt-4 grid gap-3 sm:grid-cols-2">
            <p className="flex items-start gap-2 text-sm text-slate-600">
              <Terminal className="mt-0.5 h-4 w-4 shrink-0 text-brand-600" />
              Ouvrez un terminal, collez cette commande (clic droit → Coller ou
              <kbd className="mx-1 rounded border border-slate-300 px-1 font-mono text-xs">Ctrl + Maj + V</kbd>)
              puis validez avec <kbd className="mx-1 rounded border border-slate-300 px-1 font-mono text-xs">Entrée</kbd>.
            </p>
            <p className="flex items-start gap-2 text-sm text-slate-600">
              <ShieldCheck className="mt-0.5 h-4 w-4 shrink-0 text-brand-600" />
              Le script télécharge le paquet officiel de la release et l&rsquo;installe.
              Votre mot de passe peut être demandé pour l&rsquo;installation — c&rsquo;est tout !
            </p>
          </div>
        </Reveal>

        {/* Méthode manuelle repliée */}
        <Reveal delay={0.15}>
          <details className="group mt-8 rounded-xl border border-slate-200 bg-slate-50">
            <summary className="cursor-pointer list-none px-4 py-3 text-sm font-semibold text-slate-700 transition-colors hover:text-brand-700">
              <span className="mr-2 inline-block transition-transform group-open:rotate-90">▸</span>
              Méthode manuelle (étape par étape, pour utilisateurs avancés)
            </summary>
            <div className="space-y-5 border-t border-slate-200 px-4 py-5">
              {INSTALL_STEPS.map((step) => (
                <div key={step.label} className="overflow-hidden rounded-lg border border-slate-800 bg-slate-900">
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
              <p className="text-sm text-slate-600">
                Vous pouvez aussi télécharger directement le paquet{' '}
                <a
                  href={SITE.downloadUrl ?? '#installation'}
                  className="font-medium text-brand-700 underline decoration-brand-300 underline-offset-2 hover:text-brand-800"
                >
                  mini-excel_1.1.0_all.deb
                </a>{' '}
                puis l&rsquo;installer avec <code className="rounded bg-slate-200 px-1 font-mono text-xs">sudo apt install ./mini-excel_1.1.0_all.deb</code>.
              </p>
            </div>
          </details>
        </Reveal>

        <Reveal delay={0.2} className="mt-8 space-y-3">
          <p className="text-sm text-slate-600">
            Mini-Excel est conçu pour <strong className="text-slate-800">Debian 13</strong> et nécessite{' '}
            <strong className="text-slate-800">Python {SITE.pythonVersion}</strong> ou supérieur
            (installé automatiquement si besoin).
          </p>
          <p className="text-sm text-slate-600">
            Besoin de plus de détails ? Consultez la{' '}
            <a
              href={SITE.installDocsUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="font-medium text-brand-700 underline decoration-brand-300 underline-offset-2 hover:text-brand-800"
            >
              documentation d&rsquo;installation
            </a>{' '}
            ou la documentation intégrée à l&rsquo;application (touche <kbd className="rounded border border-slate-300 px-1 font-mono text-xs">F1</kbd>).
          </p>
        </Reveal>
      </div>
    </section>
  );
}

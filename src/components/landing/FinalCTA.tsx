/**
 * Appel à l'action final.
 */
import {ExternalLink} from 'lucide-react';
import DownloadButton from './DownloadButton';
import Reveal from './Reveal';
import {SITE} from './config';

export default function FinalCTA() {
  return (
    <section className="relative overflow-hidden bg-slate-900 py-20">
      <div className="bg-grid absolute inset-0 opacity-20" aria-hidden="true" />
      <div className="relative mx-auto max-w-3xl px-4 text-center sm:px-6">
        <Reveal>
          <h2 className="text-3xl font-bold tracking-tight text-white sm:text-4xl">
            Reprenez le contrôle de <span className="text-brand-400">vos feuilles de calcul.</span>
          </h2>
          <p className="mt-4 text-lg text-slate-300">
            Découvrez un tableur de bureau autonome, pratique et conçu pour Linux.
          </p>
          <div className="mt-8 flex flex-wrap justify-center gap-4">
            <DownloadButton className="inline-flex items-center justify-center gap-2 rounded-lg bg-brand-500 px-6 py-3 text-sm font-semibold text-white shadow-sm transition-colors hover:bg-brand-400" />
            <a
              href={SITE.repoUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-2 rounded-lg border border-slate-600 px-6 py-3 text-sm font-semibold text-slate-200 transition-colors hover:border-slate-400 hover:text-white"
            >
              Consulter GitHub
              <ExternalLink className="h-4 w-4" />
            </a>
          </div>
        </Reveal>
      </div>
    </section>
  );
}

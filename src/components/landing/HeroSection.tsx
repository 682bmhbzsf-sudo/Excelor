/**
 * Section d'accueil : promesse, boutons d'action et capture authentique.
 */
import {ArrowRight, CheckCircle2, FileSpreadsheet, HardDrive, Wallet} from 'lucide-react';
import DownloadButton from './DownloadButton';
import Reveal from './Reveal';

const ARGUMENTS = [
  {icon: HardDrive, label: '100 % local'},
  {icon: Wallet, label: 'Sans abonnement'},
  {icon: FileSpreadsheet, label: 'Compatible Excel (.xlsx)'},
];

export default function HeroSection() {
  return (
    <section id="accueil" className="bg-grid relative overflow-hidden border-b border-slate-200 bg-gradient-to-b from-brand-50/60 to-white">
      <div className="mx-auto grid max-w-7xl items-center gap-12 px-4 py-16 sm:px-6 lg:grid-cols-2 lg:py-24">
        <Reveal>
          <p className="mb-4 inline-flex items-center rounded-full border border-brand-200 bg-brand-100 px-3 py-1 text-xs font-semibold uppercase tracking-wide text-brand-800">
            Gratuit · Open source · Debian 13
          </p>
          <h1 className="text-4xl font-extrabold leading-tight tracking-tight text-slate-900 sm:text-5xl">
            Votre tableur. <span className="text-brand-600">Votre ordinateur.</span> Votre liberté.
          </h1>
          <p className="mt-5 max-w-xl text-lg leading-relaxed text-slate-600">
            Mini-Excel est un tableur de bureau autonome conçu pour Linux Debian 13.
            Retrouvez les fonctionnalités essentielles d&rsquo;un véritable tableur,
            sans dépendre d&rsquo;un service en ligne ni d&rsquo;un abonnement.
          </p>
          <div className="mt-8 flex flex-wrap items-center gap-4">
            <DownloadButton />
            <a
              href="#fonctionnalites"
              className="inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-6 py-3 text-sm font-semibold text-slate-700 transition-colors hover:border-brand-400 hover:text-brand-700"
            >
              Découvrir les fonctionnalités
              <ArrowRight className="h-4 w-4" />
            </a>
          </div>
          <ul className="mt-8 flex flex-wrap gap-x-8 gap-y-3">
            {ARGUMENTS.map(({icon: Icon, label}) => (
              <li key={label} className="flex items-center gap-2 text-sm font-medium text-slate-700">
                <Icon className="h-4.5 w-4.5 text-brand-600" />
                {label}
              </li>
            ))}
          </ul>
          <p className="mt-6 flex items-start gap-2 text-xs text-slate-500">
            <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-brand-600" />
            Capture d&rsquo;écran authentique de l&rsquo;application (classeur de démonstration).
          </p>
        </Reveal>

        <Reveal delay={0.15} className="relative">
          <div className="absolute -inset-4 rounded-2xl bg-brand-100/60 blur-2xl" aria-hidden="true" />
          <img
            src="/screenshots/interface-principale.png"
            alt="Capture d'écran de Mini-Excel : grille de calcul, barre de formules et formats de nombres"
            className="relative w-full rounded-xl border border-slate-200 shadow-xl"
            width={1280}
            height={800}
            loading="eager"
          />
        </Reveal>
      </div>
    </section>
  );
}

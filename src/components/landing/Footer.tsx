/**
 * Pied de page : logo, description, liens utiles et version.
 */
import {Github, HardDrive} from 'lucide-react';
import {SITE} from './config';

export default function Footer() {
  return (
    <footer className="border-t border-slate-800 bg-slate-950 py-12 text-slate-400">
      <div className="mx-auto max-w-7xl px-4 sm:px-6">
        <div className="grid gap-10 md:grid-cols-3">
          <div>
            <div className="flex items-center gap-2.5">
              <img src="/logo.png" alt="Logo Mini-Excel" className="h-9 w-9" width={36} height={36} />
              <span className="text-lg font-bold text-white">
                Mini-<span className="text-brand-400">Excel</span>
              </span>
            </div>
            <p className="mt-3 max-w-xs text-sm leading-relaxed">
              Tableur de bureau autonome, gratuit et open source, conçu en Python et PySide6
              pour Linux Debian 13. Vos données restent sur votre ordinateur.
            </p>
          </div>

          <nav aria-label="Liens du pied de page">
            <h3 className="text-sm font-semibold uppercase tracking-wide text-slate-200">Liens</h3>
            <ul className="mt-4 space-y-2.5 text-sm">
              <li>
                <a
                  href={SITE.repoUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-2 transition-colors hover:text-brand-400"
                >
                  <Github className="h-4 w-4" />
                  Dépôt GitHub
                </a>
              </li>
              <li>
                <a href={SITE.docsUrl} target="_blank" rel="noopener noreferrer" className="transition-colors hover:text-brand-400">
                  Documentation
                </a>
              </li>
              <li>
                <a href="#installation" className="transition-colors hover:text-brand-400">
                  Installation
                </a>
              </li>
            </ul>
          </nav>

          <div>
            <h3 className="text-sm font-semibold uppercase tracking-wide text-slate-200">Informations</h3>
            <ul className="mt-4 space-y-2.5 text-sm">
              <li>
                Version <span className="font-semibold text-slate-200">{SITE.version}</span>
              </li>
              <li className="flex items-center gap-2">
                <HardDrive className="h-4 w-4 text-brand-500" />
                Fonctionne 100 % en local, sans compte ni abonnement
              </li>
              <li className="text-xs leading-relaxed text-slate-500">
                Logiciel fourni « en l&rsquo;état », sans garantie. L&rsquo;utilisateur reste seul
                responsable des données qu&rsquo;il saisit. Consultez le dépôt pour les mentions légales
                et la licence.
              </li>
            </ul>
          </div>
        </div>

        <div className="mt-10 border-t border-slate-800 pt-6 text-center text-xs text-slate-500">
          © {new Date().getFullYear()} Mini-Excel — conçu pour Debian 13, nécessite Python {SITE.pythonVersion}.
        </div>
      </div>
    </footer>
  );
}

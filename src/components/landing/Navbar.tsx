/**
 * Barre de navigation fixe avec menu mobile (hamburger).
 */
import {Github, Menu, X} from 'lucide-react';
import {useState} from 'react';
import DownloadButton from './DownloadButton';
import {SITE} from './config';

const NAV_LINKS = [
  {href: '#accueil', label: 'Accueil'},
  {href: '#fonctionnalites', label: 'Fonctionnalités'},
  {href: '#captures', label: 'Captures d\u2019écran'},
  {href: '#tutoriel', label: 'Tutoriel vidéo'},
  {href: '#installation', label: 'Installation'},
  {href: SITE.docsUrl, label: 'Documentation', external: true},
];

const isExternal = (href: string) => href.startsWith('http');

export default function Navbar() {
  const [open, setOpen] = useState(false);

  return (
    <header className="sticky top-0 z-40 border-b border-slate-200 bg-white/90 backdrop-blur">
      <nav className="mx-auto flex h-16 max-w-7xl items-center justify-between px-4 sm:px-6" aria-label="Navigation principale">
        <a href="#accueil" className="flex items-center gap-2.5">
          <img src="/logo.png" alt="Logo Mini-Excel" className="h-9 w-9" width={36} height={36} />
          <span className="text-lg font-bold text-slate-900">
            Mini-<span className="text-brand-600">Excel</span>
          </span>
        </a>

        <div className="hidden items-center gap-7 lg:flex">
          {NAV_LINKS.map((link) =>
            isExternal(link.href) ? (
              <a
                key={link.href}
                href={link.href}
                target="_blank"
                rel="noopener noreferrer"
                className="text-sm font-medium text-slate-600 transition-colors hover:text-brand-700"
              >
                {link.label}
              </a>
            ) : (
              <a
                key={link.href}
                href={link.href}
                className="text-sm font-medium text-slate-600 transition-colors hover:text-brand-700"
              >
                {link.label}
              </a>
            ),
          )}
          <a
            href={SITE.repoUrl}
            target="_blank"
            rel="noopener noreferrer"
            className="flex items-center gap-1.5 text-sm font-medium text-slate-600 transition-colors hover:text-brand-700"
          >
            <Github className="h-4 w-4" />
            GitHub
          </a>
          <DownloadButton className="inline-flex items-center rounded-lg bg-brand-600 px-4 py-2 text-sm font-semibold text-white shadow-sm transition-colors hover:bg-brand-700" />
        </div>

        <button
          type="button"
          className="rounded-md p-2 text-slate-700 lg:hidden"
          onClick={() => setOpen((value) => !value)}
          aria-expanded={open}
          aria-label={open ? 'Fermer le menu' : 'Ouvrir le menu'}
        >
          {open ? <X className="h-6 w-6" /> : <Menu className="h-6 w-6" />}
        </button>
      </nav>

      {open && (
        <div className="border-t border-slate-200 bg-white px-4 pb-4 pt-2 lg:hidden">
          {NAV_LINKS.map((link) => (
            <a
              key={link.href}
              href={link.href}
              target={isExternal(link.href) ? '_blank' : undefined}
              rel={isExternal(link.href) ? 'noopener noreferrer' : undefined}
              onClick={() => setOpen(false)}
              className="block rounded-md px-3 py-2.5 text-sm font-medium text-slate-700 hover:bg-brand-50 hover:text-brand-700"
            >
              {link.label}
            </a>
          ))}
          <a
            href={SITE.repoUrl}
            target="_blank"
            rel="noopener noreferrer"
            className="flex items-center gap-2 rounded-md px-3 py-2.5 text-sm font-medium text-slate-700 hover:bg-brand-50 hover:text-brand-700"
          >
            <Github className="h-4 w-4" />
            GitHub
          </a>
          <div className="mt-2 px-3">
            <DownloadButton className="flex w-full items-center justify-center rounded-lg bg-brand-600 px-4 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-brand-700" />
          </div>
        </div>
      )}
    </header>
  );
}

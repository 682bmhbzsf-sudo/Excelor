/**
 * Bouton « Télécharger » centralisé.
 *
 * Tant qu'aucune release GitHub n'est publiée (SITE.downloadUrl === null),
 * le bouton renvoie vers les instructions d'installation de cette page —
 * jamais vers un fichier inexistant.
 */
import {SITE} from './config';

interface DownloadButtonProps {
  className?: string;
  children?: React.ReactNode;
}

export default function DownloadButton({className = '', children}: DownloadButtonProps) {
  const classes =
    className ||
    'inline-flex items-center justify-center gap-2 rounded-lg bg-brand-600 px-6 py-3 text-sm font-semibold text-white shadow-sm transition-colors hover:bg-brand-700';

  if (SITE.downloadUrl) {
    return (
      <a href={SITE.downloadUrl} className={classes}>
        {children ?? 'Télécharger Mini-Excel'}
      </a>
    );
  }

  return (
    <a href="#installation" className={classes} title="Voir les instructions d'installation">
      {children ?? 'Télécharger Mini-Excel'}
    </a>
  );
}

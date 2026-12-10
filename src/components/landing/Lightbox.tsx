/**
 * Agrandissement plein écran d'une capture (lightbox), fermable au clic,
 * à la touche Échap et via le bouton de fermeture.
 */
import {X} from 'lucide-react';
import {useEffect} from 'react';
import type {GalleryImage} from './config';

interface LightboxProps {
  image: GalleryImage | null;
  onClose: () => void;
}

export default function Lightbox({image, onClose}: LightboxProps) {
  useEffect(() => {
    if (!image) {
      return;
    }
    function handleKey(event: KeyboardEvent) {
      if (event.key === 'Escape') {
        onClose();
      }
    }
    document.addEventListener('keydown', handleKey);
    document.body.style.overflow = 'hidden';
    return () => {
      document.removeEventListener('keydown', handleKey);
      document.body.style.overflow = '';
    };
  }, [image, onClose]);

  if (!image) {
    return null;
  }

  return (
    <div
      className="fixed inset-0 z-50 flex flex-col items-center justify-center bg-slate-950/90 p-4"
      role="dialog"
      aria-modal="true"
      aria-label={image.caption}
      onClick={onClose}
    >
      <button
        type="button"
        onClick={onClose}
        className="absolute right-4 top-4 rounded-full bg-slate-800 p-2 text-slate-200 transition-colors hover:bg-slate-700"
        aria-label="Fermer"
      >
        <X className="h-5 w-5" />
      </button>
      <figure className="max-h-full max-w-6xl" onClick={(event) => event.stopPropagation()}>
        <img
          src={image.src}
          alt={image.caption}
          className="max-h-[80vh] w-auto rounded-lg border border-slate-700 shadow-2xl"
        />
        <figcaption className="mt-3 text-center text-sm text-slate-300">
          <span className="font-semibold text-white">{image.caption}</span>
          {' — '}
          {image.description}
        </figcaption>
      </figure>
    </div>
  );
}

/**
 * Galerie de captures d'écran authentiques, avec lightbox au clic.
 * Les images proviennent de docs/screenshots (répertoire public/screenshots).
 */
import {Expand} from 'lucide-react';
import {useState} from 'react';
import Lightbox from './Lightbox';
import Reveal from './Reveal';
import {GALLERY, type GalleryImage} from './config';

export default function ScreenshotsGallery() {
  const [selected, setSelected] = useState<GalleryImage | null>(null);

  return (
    <section id="captures" className="border-y border-slate-200 bg-slate-50 py-20">
      <div className="mx-auto max-w-7xl px-4 sm:px-6">
        <Reveal className="mx-auto max-w-2xl text-center">
          <h2 className="text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl">
            Découvrez Mini-Excel <span className="text-brand-600">en images.</span>
          </h2>
          <p className="mt-4 text-lg text-slate-600">
            Captures d&rsquo;écran authentiques de l&rsquo;application. Cliquez pour agrandir.
          </p>
        </Reveal>
        <div className="mt-12 grid gap-6 sm:grid-cols-2 lg:grid-cols-3">
          {GALLERY.map((image, index) => (
            <Reveal key={image.src} delay={(index % 3) * 0.08}>
              <button
                type="button"
                onClick={() => setSelected(image)}
                className="group block w-full text-left"
                aria-label={`Agrandir : ${image.caption}`}
              >
                <figure className="overflow-hidden rounded-xl border border-slate-200 bg-white shadow-sm transition-shadow group-hover:shadow-md">
                  <div className="relative">
                    <img
                      src={image.src}
                      alt={image.caption}
                      className="aspect-video w-full border-b border-slate-200 object-cover object-top"
                      width={1280}
                      height={800}
                      loading="lazy"
                    />
                    <span className="absolute right-3 top-3 rounded-full bg-slate-900/70 p-2 text-white opacity-0 transition-opacity group-hover:opacity-100">
                      <Expand className="h-4 w-4" />
                    </span>
                  </div>
                  <figcaption className="p-4">
                    <h3 className="text-sm font-semibold text-slate-900">{image.caption}</h3>
                    <p className="mt-1 text-xs leading-relaxed text-slate-500">{image.description}</p>
                  </figcaption>
                </figure>
              </button>
            </Reveal>
          ))}
        </div>
      </div>
      <Lightbox image={selected} onClose={() => setSelected(null)} />
    </section>
  );
}

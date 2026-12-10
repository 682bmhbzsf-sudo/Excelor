/**
 * Section « Tutoriel vidéo » : tutoriel complet Mini-Excel hébergé sur YouTube.
 */
import Reveal from './Reveal';

export default function VideoSection() {
  return (
    <section id="tutoriel" className="border-y border-slate-200 bg-white py-20">
      <div className="mx-auto max-w-4xl px-4 sm:px-6">
        <Reveal className="mx-auto max-w-2xl text-center">
          <h2 className="text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl">
            Apprenez Mini-Excel <span className="text-brand-600">en vidéo.</span>
          </h2>
          <p className="mt-4 text-lg text-slate-600">
            Un tutoriel complet de six minutes&nbsp;: premier lancement, formules, mise en
            forme, tri et filtres, graphiques et outils de productivité.
          </p>
        </Reveal>
        <Reveal delay={0.1} className="mt-10">
          <div className="overflow-hidden rounded-xl border border-slate-200 shadow-md">
            <div className="relative aspect-video">
              <iframe
                className="absolute inset-0 h-full w-full"
                src="https://www.youtube.com/embed/FdqGGIbQqKo?si=jVqJlV24lNOtX60y"
                title="Tutoriel Mini-Excel : apprendre le tableur en 4 minutes"
                allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share"
                referrerPolicy="strict-origin-when-cross-origin"
                allowFullScreen
                loading="lazy"
              />
            </div>
          </div>
          <p className="mt-4 text-center text-sm text-slate-500">
            Chapitrage disponible dans la lecture YouTube&nbsp;: suivez les chapitres dans
            l&rsquo;ordre ou sautez directement à la fonction qui vous intéresse.
          </p>
        </Reveal>
      </div>
    </section>
  );
}

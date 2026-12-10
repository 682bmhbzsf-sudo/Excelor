/**
 * Les quatre avantages structurants de Mini-Excel.
 */
import {FolderLock, FunctionSquare, FileOutput, Wrench} from 'lucide-react';
import Reveal from './Reveal';

const BENEFITS = [
  {
    icon: FolderLock,
    title: 'Vos données restent chez vous',
    description:
      'Travaillez localement sur votre ordinateur. Aucune connexion Internet permanente n\u2019est nécessaire.',
  },
  {
    icon: FunctionSquare,
    title: 'Un véritable moteur de formules',
    description:
      'Utilisez les principales fonctions de calcul, les références de cellules, les plages et les formules conditionnelles.',
  },
  {
    icon: FileOutput,
    title: 'Une compatibilité bureautique',
    description: 'Importez et exportez vos fichiers Excel, CSV et PDF.',
  },
  {
    icon: Wrench,
    title: 'Un logiciel pensé pour durer',
    description:
      'Une architecture modulaire, un code Python et une application conçue pour fonctionner sous Linux Debian 13.',
  },
];

export default function BenefitsSection() {
  return (
    <section id="avantages" className="bg-white py-20">
      <div className="mx-auto max-w-7xl px-4 sm:px-6">
        <Reveal className="mx-auto max-w-2xl text-center">
          <h2 className="text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl">
            La simplicité d&rsquo;un tableur, <span className="text-brand-600">sans les contraintes.</span>
          </h2>
        </Reveal>
        <div className="mt-12 grid gap-6 sm:grid-cols-2 lg:grid-cols-4">
          {BENEFITS.map(({icon: Icon, title, description}, index) => (
            <Reveal key={title} delay={index * 0.08}>
              <article className="h-full rounded-xl border border-slate-200 bg-white p-6 shadow-sm transition-shadow hover:shadow-md">
                <div className="mb-4 inline-flex rounded-lg bg-brand-100 p-3">
                  <Icon className="h-6 w-6 text-brand-700" />
                </div>
                <h3 className="mb-2 text-base font-semibold text-slate-900">{title}</h3>
                <p className="text-sm leading-relaxed text-slate-600">{description}</p>
              </article>
            </Reveal>
          ))}
        </div>
      </div>
    </section>
  );
}

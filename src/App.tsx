/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import Navbar from './components/landing/Navbar';
import HeroSection from './components/landing/HeroSection';
import BenefitsSection from './components/landing/BenefitsSection';
import FeaturesSection from './components/landing/FeaturesSection';
import FormatsSection from './components/landing/FormatsSection';
import ScreenshotsGallery from './components/landing/ScreenshotsGallery';
import VideoSection from './components/landing/VideoSection';
import InstallationSection from './components/landing/InstallationSection';
import GithubSection from './components/landing/GithubSection';
import FinalCTA from './components/landing/FinalCTA';
import Footer from './components/landing/Footer';

export default function App() {
  return (
    <div className="min-h-screen bg-white font-sans text-slate-700">
      <Navbar />
      <main>
        <HeroSection />
        <BenefitsSection />
        <FeaturesSection />
        <FormatsSection />
        <ScreenshotsGallery />
        <VideoSection />
        <InstallationSection />
        <GithubSection />
        <FinalCTA />
      </main>
      <Footer />
    </div>
  );
}

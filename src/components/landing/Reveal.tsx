/**
 * Enveloppe d'apparition discrète au défilement (motion, déjà présent dans le projet).
 */
import {motion} from 'motion/react';
import type {ReactNode} from 'react';

interface RevealProps {
  children: ReactNode;
  delay?: number;
  className?: string;
}

export default function Reveal({children, delay = 0, className}: RevealProps) {
  return (
    <motion.div
      className={className}
      initial={{opacity: 0, y: 24}}
      whileInView={{opacity: 1, y: 0}}
      viewport={{once: true, margin: '-60px'}}
      transition={{duration: 0.5, ease: 'easeOut', delay}}
    >
      {children}
    </motion.div>
  );
}

/**
 * Bouton de copie de commande avec retour visuel « copié ».
 */
import {Check, Copy} from 'lucide-react';
import {useState} from 'react';

interface CopyButtonProps {
  text: string;
  label?: string;
}

export default function CopyButton({text, label = 'Copier la commande'}: CopyButtonProps) {
  const [copied, setCopied] = useState(false);

  async function handleCopy() {
    try {
      await navigator.clipboard.writeText(text);
    } catch {
      // Repli pour les navigateurs/contexts sans API presse-papiers asynchrone.
      const area = document.createElement('textarea');
      area.value = text;
      document.body.appendChild(area);
      area.select();
      document.execCommand('copy');
      document.body.removeChild(area);
    }
    setCopied(true);
    window.setTimeout(() => setCopied(false), 2000);
  }

  return (
    <button
      type="button"
      onClick={handleCopy}
      className="inline-flex items-center gap-1.5 rounded-md border border-slate-600/60 bg-slate-800 px-2.5 py-1 text-xs font-medium text-slate-200 transition-colors hover:bg-slate-700"
      aria-live="polite"
    >
      {copied ? <Check className="h-3.5 w-3.5 text-brand-400" /> : <Copy className="h-3.5 w-3.5" />}
      {copied ? 'Copié !' : label}
    </button>
  );
}

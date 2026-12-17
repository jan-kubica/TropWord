import { useRef } from 'react';
import { useModalFocus } from './useModalFocus';
import { Keyboard, X } from 'lucide-react';

interface ShortcutsHelpModalProps {
  onClose: () => void;
}

const SHORTCUT_ROWS = [
  { keyLabel: 'J', description: 'Przejdź do następnej zmiany' },
  { keyLabel: 'K', description: 'Przejdź do poprzedniej zmiany' },
  { keyLabel: 'A', description: 'Przyjmij zaznaczoną zmianę' },
  { keyLabel: 'R', description: 'Odrzuć zaznaczoną zmianę' },
  { keyLabel: '/', description: 'Otwórz wyszukiwanie i filtry w panelu zmian' },
  { keyLabel: '⌘K / Ctrl+K', description: 'Otwórz paletę poleceń' },
  { keyLabel: '⌘⇧. / Ctrl+Shift+.', description: 'Zleć Asystentowi zaznaczony fragment' },
  { keyLabel: '⌘⇧↵ / Ctrl+Shift+Enter', description: 'Wyślij otwarte zadania do nasłuchującego Asystenta' },
  { keyLabel: '⌘⌥R / Ctrl+Alt+R', description: 'Pokaż lub ukryj pasek formatowania' },
  { keyLabel: '⌘\\ / Ctrl+\\', description: 'Pokaż lub ukryj konspekt dokumentu' },
  { keyLabel: '⌘S / Ctrl+S', description: 'Zapisz kopię roboczą' },
  { keyLabel: '?', description: 'Pokaż lub zamknij tę listę skrótów' },
  { keyLabel: 'Esc', description: 'Zamknij otwarte okno lub menu' },
] as const;

export function ShortcutsHelpModal({ onClose }: ShortcutsHelpModalProps) {
  const closeBtnRef = useRef<HTMLButtonElement>(null);
  const dialogRef = useRef<HTMLDivElement>(null);
  useModalFocus(dialogRef, closeBtnRef);

  return (
    <div
      ref={dialogRef}
      role="dialog"
      aria-modal="true"
      aria-labelledby="shortcuts-help-title"
      data-testid="shortcuts-help-modal"
      className="fixed inset-0 z-50 bg-scrim flex items-center justify-center p-4"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="w-full max-w-md bg-card border border-rule rounded-[12px] shadow-dialog overflow-hidden">
        <div className="px-5 py-3.5 border-b border-rule flex items-center justify-between gap-3">
          <div className="flex items-center gap-2 min-w-0">
            <Keyboard className="w-4 h-4 text-muted shrink-0" aria-hidden="true" />
            <h2 id="shortcuts-help-title" className="text-dialog-title font-medium text-heading">
              Skróty klawiaturowe recenzji
            </h2>
          </div>
          <button
            ref={closeBtnRef}
            type="button"
            onClick={onClose}
            aria-label="Zamknij pomoc skrótów klawiaturowych"
            className="p-1.5 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors shrink-0"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <div className="px-5 py-4 space-y-3">
          <dl className="divide-y divide-rule border border-rule rounded-ui overflow-hidden">
            {SHORTCUT_ROWS.map((row) => (
              <div
                key={row.keyLabel}
                className="px-3.5 py-2.5 bg-paper flex items-center justify-between gap-4 text-label"
              >
                <dt className="text-ink">{row.description}</dt>
                <dd className="shrink-0">
                  <kbd className="inline-flex items-center justify-center min-w-[28px] px-2 py-0.5 font-mono text-meta font-medium text-heading bg-surface border border-edge rounded-ui">
                    {row.keyLabel}
                  </kbd>
                </dd>
              </div>
            ))}
          </dl>

          <p className="text-meta text-muted leading-relaxed">
            Skróty działają poza treścią dokumentu i polami tekstowymi (nie kolidują z pisaniem ani polskimi znakami z klawiszem Alt). Przyjęcie i odrzucenie podlegają tym samym zabezpieczeniom co przyciski w panelu.
          </p>
        </div>

        <div className="px-5 py-3 bg-surface border-t border-rule flex justify-end">
          <button
            type="button"
            onClick={onClose}
            className="px-3 py-1.5 text-label font-medium action-secondary transition-colors"
          >
            Zamknij
          </button>
        </div>
      </div>
    </div>
  );
}

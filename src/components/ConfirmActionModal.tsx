import React from 'react';
import { X } from 'lucide-react';

export interface ConfirmActionConfig {
  title: string;
  description: string;
  details?: string[];
  confirmLabel: string;
  tone?: 'primary' | 'danger';
  onConfirm: () => Promise<void> | void;
}

interface ConfirmActionModalProps {
  config: ConfirmActionConfig | null;
  busy: boolean;
  onClose: () => void;
}

export const ConfirmActionModal: React.FC<ConfirmActionModalProps> = ({
  config,
  busy,
  onClose,
}) => {
  if (!config) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="confirm-modal-title"
    >
      <div className="w-full max-w-md rounded-lg border border-slate-200 bg-white shadow-xl">
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4">
          <h2
            id="confirm-modal-title"
            className="font-display text-base font-semibold text-slate-900"
          >
            {config.title}
          </h2>
          <button
            type="button"
            onClick={onClose}
            disabled={busy}
            aria-label="Close confirmation dialog"
            className="rounded p-1 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700 disabled:opacity-50"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="space-y-4 px-6 py-5 text-sm text-slate-600">
          <p className="leading-relaxed">{config.description}</p>
          {config.details && config.details.length > 0 && (
            <ul className="space-y-1.5 border-t border-slate-100 pt-3 text-xs text-slate-600">
              {config.details.map((item, idx) => (
                <li key={idx} className="flex items-start gap-2">
                  <span className="mt-1.5 h-1 w-1 shrink-0 bg-[#1B365D]" aria-hidden="true" />
                  <span>{item}</span>
                </li>
              ))}
            </ul>
          )}
        </div>

        <div className="flex items-center justify-end gap-3 border-t border-slate-200 bg-slate-50 px-6 py-3.5 rounded-b-lg">
          <button
            type="button"
            onClick={onClose}
            disabled={busy}
            className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-100 disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            Cancel
          </button>
          <button
            type="button"
            onClick={() => void config.onConfirm()}
            disabled={busy}
            className={`rounded-md px-4 py-2 text-xs font-semibold text-white transition-colors disabled:opacity-60 whitespace-nowrap shrink-0 ${
              config.tone === 'danger'
                ? 'bg-red-700 hover:bg-red-800'
                : 'bg-[#1B365D] hover:bg-[#142947]'
            }`}
          >
            {busy ? 'Processing...' : config.confirmLabel}
          </button>
        </div>
      </div>
    </div>
  );
};

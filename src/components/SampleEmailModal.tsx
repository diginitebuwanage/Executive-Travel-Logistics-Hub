import React, { useState } from 'react';
import { FileText, Mail, X } from 'lucide-react';

const DEFAULT_SUBJECT = 'Fwd: BA London flight receipt + urgent Thursday changes';
const DEFAULT_BODY = [
  'Team — forwarding a quick brain dump before my next call:',
  '',
  '1) Attached is my British Airways receipt for Thursday (Dec 10) to London Heathrow. Please log the flight number, PNR, seat, and arrival time.',
  "2) Urgent: Move Thursday's London Board Sync from 10:00 AM GMT to 3:00 PM GMT so I have buffer after landing.",
  '3) Let The Savoy know I need early bag drop around 10:30 AM GMT.',
  '',
  'Please reply to confirm once logged.',
].join('\n');

interface SampleEmailModalProps {
  open: boolean;
  userEmail: string;
  inputLabel?: string;
  busy: boolean;
  onClose: () => void;
  onSend: (payload: { subject: string; body: string; autoLabel: boolean }) => Promise<void>;
}

export const SampleEmailModal: React.FC<SampleEmailModalProps> = ({
  open,
  userEmail,
  inputLabel = 'Exec-Brain-Dump',
  busy,
  onClose,
  onSend,
}) => {
  const [subject, setSubject] = useState(DEFAULT_SUBJECT);
  const [body, setBody] = useState(DEFAULT_BODY);
  const [autoLabel, setAutoLabel] = useState(true);

  if (!open) return null;

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    await onSend({ subject, body, autoLabel });
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="sample-email-title"
    >
      <form
        onSubmit={handleSubmit}
        className="w-full max-w-xl rounded-lg border border-slate-200 bg-white shadow-xl"
      >
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4">
          <div>
            <h2
              id="sample-email-title"
              className="font-display text-base font-semibold text-slate-900"
            >
              Confirm Sample Executive Email &amp; Flight PDF
            </h2>
            <p className="mt-1 text-xs text-slate-500">
              Sends a real email with an attached British Airways PDF receipt to your inbox
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            disabled={busy}
            aria-label="Close modal"
            className="rounded p-1 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="space-y-4 px-6 py-5">
          <div className="flex flex-wrap items-center gap-x-4 gap-y-1 border-b border-slate-100 pb-3 text-xs text-slate-600">
            <span className="inline-flex items-center gap-1.5">
              <Mail className="h-3.5 w-3.5 text-slate-400" />
              Recipient: <strong className="font-medium text-slate-900">{userEmail}</strong>
            </span>
            <span aria-hidden="true">·</span>
            <span className="inline-flex items-center gap-1.5 font-mono text-[11px] text-slate-700">
              <FileText className="h-3.5 w-3.5 text-[#1B365D]" />
              BA204_Flight_Receipt_XK92LP.pdf
            </span>
          </div>

          <div>
            <label htmlFor="sample-subject" className="block text-xs font-medium text-slate-700">
              Subject
            </label>
            <input
              id="sample-subject"
              type="text"
              required
              value={subject}
              onChange={(e) => setSubject(e.target.value)}
              className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 text-sm text-slate-900 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
            />
          </div>

          <div>
            <label htmlFor="sample-body" className="block text-xs font-medium text-slate-700">
              Email Body
            </label>
            <textarea
              id="sample-body"
              rows={7}
              required
              value={body}
              onChange={(e) => setBody(e.target.value)}
              className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 text-sm leading-relaxed text-slate-900 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
            />
          </div>

          <label className="flex cursor-pointer items-start gap-2.5 text-xs text-slate-700">
            <input
              type="checkbox"
              checked={autoLabel}
              onChange={(e) => setAutoLabel(e.target.checked)}
              className="mt-0.5 h-4 w-4 rounded border-slate-300 text-[#1B365D] focus:ring-[#1B365D]"
            />
            <span>
              Automatically apply the <span className="font-mono font-medium">{inputLabel}</span>{' '}
              Gmail label so it enters the AI triage queue immediately
            </span>
          </label>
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
            type="submit"
            disabled={busy}
            className="rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] disabled:opacity-60 whitespace-nowrap shrink-0"
          >
            {busy ? 'Sending Email...' : 'Confirm & Send Email'}
          </button>
        </div>
      </form>
    </div>
  );
};

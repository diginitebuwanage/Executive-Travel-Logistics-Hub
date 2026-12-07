import React from 'react';
import {
  CheckCircle2,
  Circle,
  HelpCircle,
  Play,
  Send,
  Settings as SettingsIcon,
} from 'lucide-react';
import type { WorkspaceSettings } from '../types/logistics';

interface InstructionsTabProps {
  spreadsheetId: string;
  sheetTitle: string;
  rowsCount: number;
  queuedCount: number;
  autoTriageEnabled: boolean;
  settings: WorkspaceSettings;
  onNavigate: (view: 'ledger' | 'queue' | 'instructions' | 'settings') => void;
  onOpenSampleModal: () => void;
  onRunTriage: () => void;
}

export const InstructionsTab: React.FC<InstructionsTabProps> = ({
  spreadsheetId,
  sheetTitle,
  rowsCount,
  queuedCount,
  autoTriageEnabled,
  settings,
  onNavigate,
  onOpenSampleModal,
  onRunTriage,
}) => {
  const steps = [
    {
      num: '01',
      title: 'Emails Arrive & Sort Into Categories Automatically',
      done: rowsCount > 0 || queuedCount > 0,
      description: `Incoming travel emails, PDFs, screenshots, and calendar invites are scanned automatically and placed into Flight, Hotel, Ground, and Meeting in chronological order.`,
      actionLabel: rowsCount > 0 ? 'View Categories' : 'Send Test Email',
      onAction: rowsCount > 0 ? () => onNavigate('ledger') : onOpenSampleModal,
    },
    {
      num: '02',
      title: 'Sync to Google Sheets & Label in Gmail',
      done: Boolean(spreadsheetId) && queuedCount === 0 && rowsCount > 0,
      description: `Click "Sync to Sheet & Stage Drafts" (or turn on Auto-Triage in Settings) to log bookings into your Google Sheet, apply "${settings.inputLabel}" + "${settings.processedLabel}", and stage confirmation drafts.`,
      actionLabel: queuedCount > 0 ? `Sync ${queuedCount} Email(s)` : spreadsheetId ? `Connected: ${sheetTitle}` : 'Connect Sheet',
      onAction: queuedCount > 0 ? onRunTriage : () => onNavigate('settings'),
    },
    {
      num: '03',
      title: 'Review & Send Staged Confirmation Drafts',
      done: Boolean(spreadsheetId) && rowsCount > 0,
      description:
        'Click any booking row to review or edit the staged Gmail reply. Sending it emails the reply and marks all linked Pending rows Confirmed.',
      actionLabel: 'Open Hub Ledger',
      onAction: () => onNavigate('ledger'),
    },
    {
      num: '04',
      title: 'Optional: Enable 24/7 Cloud Automation',
      done: autoTriageEnabled,
      description:
        'Turn on Auto-Triage while the app is open, or copy the Google Apps Script in Settings into your Sheet so triage runs 24/7 when the tab is closed.',
      actionLabel: 'Open Settings',
      onAction: () => onNavigate('settings'),
    },
  ];

  const faqs = [
    {
      q: 'Do I have to label emails manually in Gmail?',
      a: 'No. By default the app scans travel emails in your Inbox (plus any sender you add under Executive Sender Email(s) in Settings) and applies the Gmail labels automatically when synced.',
    },
    {
      q: 'What happens if emails arrive out of chronological order?',
      a: 'Bookings are sorted chronologically by Date and Start Time automatically regardless of when the emails were forwarded.',
    },
    {
      q: 'Are confirmation replies ever sent automatically?',
      a: 'No. Replies are always saved as Gmail Drafts first so you can review and approve them with one click.',
    },
  ];

  return (
    <div className="mt-6 space-y-6">
      {/* Quickstart Guide */}
      <section className="rounded-lg border border-slate-200 bg-white p-6">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div>
            <h2 className="font-display text-lg font-semibold text-slate-900">
              How It Works
            </h2>
            <p className="mt-1 text-xs text-slate-600">
              Automated Gmail intake, Gemini category sorting, Google Sheets sync, and human-approved draft replies.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onOpenSampleModal}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <Send className="h-3.5 w-3.5" />
              Send Test Email
            </button>
            <button
              type="button"
              onClick={() => onNavigate('settings')}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#1B365D] px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] whitespace-nowrap shrink-0"
            >
              <SettingsIcon className="h-3.5 w-3.5" />
              Settings
            </button>
          </div>
        </div>

        <ol className="mt-5 divide-y divide-slate-200 border-t border-slate-200">
          {steps.map((step) => (
            <li
              key={step.num}
              className="flex flex-col gap-3 py-4 sm:flex-row sm:items-center sm:justify-between"
            >
              <div className="flex items-start gap-3">
                {step.done ? (
                  <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-700" />
                ) : (
                  <Circle className="mt-0.5 h-4 w-4 shrink-0 text-slate-300" />
                )}
                <div>
                  <div className="text-sm font-semibold text-slate-900">
                    <span className="mr-2 font-mono text-xs text-[#1B365D]">{step.num}.</span>
                    {step.title}
                  </div>
                  <p className="mt-1 max-w-2xl text-xs leading-relaxed text-slate-600">
                    {step.description}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={step.onAction}
                className="self-start rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 sm:self-center whitespace-nowrap shrink-0"
              >
                {step.actionLabel}
              </button>
            </li>
          ))}
        </ol>
      </section>

      {/* Bottom Grid: Statuses + Quick Answers */}
      <section className="grid grid-cols-1 gap-6 lg:grid-cols-2">
        <div className="rounded-lg border border-slate-200 bg-white p-6">
          <h3 className="font-display text-base font-semibold text-slate-900">
            Booking Statuses
          </h3>
          <div className="mt-4 divide-y divide-slate-200 text-xs text-slate-600">
            <div className="pb-3">
              <div className="font-semibold text-emerald-800">Confirmed</div>
              <p className="mt-0.5 leading-relaxed">
                Verified reservation. Linked Pending rows become Confirmed automatically when you send the staged draft reply.
              </p>
            </div>
            <div className="py-3">
              <div className="font-semibold text-amber-800">Pending</div>
              <p className="mt-0.5 leading-relaxed">
                Awaiting confirmation or assistant review before finalizing.
              </p>
            </div>
            <div className="pt-3">
              <div className="font-semibold text-red-800">Urgent Change</div>
              <p className="mt-0.5 leading-relaxed">
                Reschedule, cancellation, or conflict flagged for manual follow-up until resolved.
              </p>
            </div>
          </div>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-6">
          <div className="flex items-center gap-2">
            <HelpCircle className="h-4 w-4 text-[#1B365D]" />
            <h3 className="font-display text-base font-semibold text-slate-900">
              Quick Answers
            </h3>
          </div>

          <dl className="mt-4 divide-y divide-slate-200">
            {faqs.map((item) => (
              <div key={item.q} className="py-3 first:pt-1 last:pb-0">
                <dt className="text-sm font-semibold text-slate-900">{item.q}</dt>
                <dd className="mt-1 text-xs leading-relaxed text-slate-600">{item.a}</dd>
              </div>
            ))}
          </dl>

          <div className="mt-5 flex justify-end border-t border-slate-200 pt-4">
            <button
              type="button"
              onClick={onRunTriage}
              className="inline-flex items-center gap-1.5 text-xs font-semibold text-[#1B365D] hover:underline whitespace-nowrap shrink-0"
            >
              <Play className="h-3.5 w-3.5" />
              Sync Now
            </button>
          </div>
        </div>
      </section>
    </div>
  );
};

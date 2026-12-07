import React, { useEffect, useState } from 'react';
import { ExternalLink, MailCheck, Save, Send, X } from 'lucide-react';
import { STATUS_OPTIONS, type BookingStatus, type HubRow } from '../types/logistics';

interface RowDetailDrawerProps {
  row: HubRow | null;
  siblingRows: HubRow[];
  inputLabel?: string;
  busy: boolean;
  onClose: () => void;
  onRequestStatusChange: (row: HubRow, newStatus: BookingStatus) => void;
  onRequestSaveDraft: (row: HubRow, editedBody: string) => void;
  onRequestSendDraft: (row: HubRow, editedBody: string) => void;
  onRequestSyncThread?: (threadId: string) => void;
}

export const RowDetailDrawer: React.FC<RowDetailDrawerProps> = ({
  row,
  siblingRows,
  inputLabel = 'Exec-Brain-Dump',
  busy,
  onClose,
  onRequestStatusChange,
  onRequestSaveDraft,
  onRequestSendDraft,
  onRequestSyncThread,
}) => {
  const [draftBody, setDraftBody] = useState('');

  useEffect(() => {
    setDraftBody(row?.draftBody ?? '');
  }, [row]);

  if (!row) return null;

  const isGmailPreview = row.source === 'gmail';

  const isSafeThreadUrl =
    row.threadUrl.startsWith('https://mail.google.com/') ||
    row.threadUrl.startsWith('https://');

  const linkedPendingCount = siblingRows.filter((r) => r.status === 'Pending').length;

  return (
    <div
      className="fixed inset-0 z-40 flex justify-end bg-slate-900/35"
      role="dialog"
      aria-modal="true"
      aria-labelledby="drawer-title"
    >
      <div className="flex h-full w-full max-w-xl flex-col border-l border-slate-200 bg-white shadow-2xl">
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500">
              <span className="font-mono font-semibold text-[#1B365D]">{row.tripId}</span>
              <span aria-hidden="true">·</span>
              <span>{row.category}</span>
              <span aria-hidden="true">·</span>
              <span className="font-mono tabular-nums">{row.date || 'TBD'}</span>
              <span aria-hidden="true">·</span>
              <span>{isGmailPreview ? 'Gmail Auto-Categorized' : `Row ${row.rowNumber}`}</span>
            </div>
            <h2
              id="drawer-title"
              className="mt-1 font-display text-base font-semibold text-slate-900 leading-snug"
            >
              {row.providerCarrier || row.routeLocation}
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close detail panel"
            className="rounded p-1.5 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 space-y-6 overflow-y-auto px-6 py-5">
          {/* Booking Metadata */}
          <div className="grid grid-cols-1 gap-4 border-b border-slate-200 pb-5 sm:grid-cols-2">
            <div>
              <div className="text-xs font-medium text-slate-500">Route / Location</div>
              <div className="mt-1 text-sm font-medium text-slate-900">{row.routeLocation}</div>
            </div>
            <div>
              <div className="text-xs font-medium text-slate-500">Time &amp; Timezone</div>
              <div className="mt-1 font-mono text-xs text-slate-800 tabular-nums">
                {row.timeTz || 'TBD'}
              </div>
            </div>
            <div>
              <div className="text-xs font-medium text-slate-500">Confirmation #</div>
              <div className="mt-1 font-mono text-sm font-semibold text-slate-900">
                {row.confirmationNumber || 'TBD'}
              </div>
            </div>
            <div>
              <div className="text-xs font-medium text-slate-500">Cost</div>
              <div className="mt-1 font-mono text-sm font-semibold text-slate-900 tabular-nums">
                {row.costFormatted}
              </div>
            </div>
            <div>
              <label
                htmlFor="drawer-status-select"
                className="block text-xs font-medium text-slate-500"
              >
                Booking Status
              </label>
              {isGmailPreview ? (
                <div className="mt-1 rounded-md border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-medium text-slate-700">
                  {row.status} · Not synced to Sheet
                </div>
              ) : (
                <select
                  id="drawer-status-select"
                  value={row.status}
                  disabled={busy}
                  onChange={(e) => onRequestStatusChange(row, e.target.value as BookingStatus)}
                  className="mt-1 w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-800 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
                >
                  {STATUS_OPTIONS.map((opt) => (
                    <option key={opt} value={opt}>
                      {opt}
                    </option>
                  ))}
                </select>
              )}
            </div>
            <div className="flex items-end">
              {isSafeThreadUrl && (
                <a
                  href={row.threadUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-[#1B365D] transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
                >
                  Open Gmail Thread
                  <ExternalLink className="h-3.5 w-3.5" />
                </a>
              )}
            </div>
          </div>

          {/* Action / Notes */}
          <div>
            <h3 className="text-xs font-semibold text-slate-700">Action / Notes</h3>
            <p className="mt-2 whitespace-pre-wrap rounded-md border border-slate-200 bg-slate-50 px-4 py-3 text-sm leading-relaxed text-slate-800">
              {row.actionNotes || 'No operational notes recorded.'}
            </p>
          </div>

          {/* Linked Bookings from the Same Email Thread */}
          {siblingRows.length > 1 && (
            <div className="border-t border-slate-200 pt-4">
              <h3 className="text-xs font-semibold text-slate-700">
                Linked Bookings from Same Email Thread ({siblingRows.length})
              </h3>
              <ul className="mt-2 divide-y divide-slate-100 rounded-md border border-slate-200">
                {siblingRows.map((sib) => (
                  <li
                    key={sib.rowNumber}
                    className="flex items-center justify-between gap-2 px-3 py-2 text-xs"
                  >
                    <span className="truncate text-slate-800">
                      <span className="font-mono text-slate-500">Row {sib.rowNumber}</span>
                      {' · '}
                      <span className="font-medium">{sib.category}</span>
                      {' · '}
                      {sib.providerCarrier}
                    </span>
                    <span
                      className={`shrink-0 font-medium ${
                        sib.status === 'Confirmed'
                          ? 'text-emerald-700'
                          : sib.status === 'Pending'
                            ? 'text-amber-700'
                            : 'text-red-700'
                      }`}
                    >
                      {sib.status}
                    </span>
                  </li>
                ))}
              </ul>
            </div>
          )}

          {/* Staged Gmail Draft Review */}
          <div className="border-t border-slate-200 pt-5">
            <div className="flex items-center justify-between gap-2">
              <h3 className="text-xs font-semibold text-slate-900">
                Staged Gmail Draft Reply
              </h3>
              {row.draftId ? (
                <span className="text-xs font-medium text-blue-800">
                  Draft staged for human review
                </span>
              ) : (
                <span className="inline-flex items-center gap-1 text-xs text-slate-500">
                  <MailCheck className="h-3.5 w-3.5 text-emerald-700" />
                  {row.status === 'Confirmed'
                    ? 'Booking confirmed'
                    : 'No linked Gmail draft for this row'}
                </span>
              )}
            </div>

            {row.draftId ? (
              <div className="mt-3 space-y-3">
                <div className="text-xs text-slate-500">
                  To: <span className="text-slate-800">{row.draftTo || 'Recipient'}</span>
                </div>
                <textarea
                  rows={8}
                  value={draftBody}
                  onChange={(e) => setDraftBody(e.target.value)}
                  disabled={busy}
                  className="w-full rounded-md border border-slate-300 px-3.5 py-2.5 text-sm leading-relaxed text-slate-900 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
                />
                {linkedPendingCount > 0 && (
                  <p className="text-xs text-slate-500">
                    Approving &amp; sending will mark{' '}
                    <strong className="font-semibold text-slate-800">
                      {linkedPendingCount} linked Pending row{linkedPendingCount > 1 ? 's' : ''}
                    </strong>{' '}
                    as Confirmed. Urgent Change rows stay flagged for manual follow-up.
                  </p>
                )}
                <div className="flex flex-wrap items-center justify-end gap-2.5">
                  <button
                    type="button"
                    disabled={busy || !draftBody.trim()}
                    onClick={() => onRequestSaveDraft(row, draftBody)}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    <Save className="h-3.5 w-3.5" />
                    Save Draft
                  </button>
                  <button
                    type="button"
                    disabled={busy || !draftBody.trim()}
                    onClick={() => onRequestSendDraft(row, draftBody)}
                    className="inline-flex items-center gap-1.5 rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    <Send className="h-3.5 w-3.5" />
                    Approve &amp; Send Reply
                  </button>
                </div>
              </div>
            ) : isGmailPreview ? (
              <div className="mt-3 space-y-3">
                <p className="text-xs leading-relaxed text-slate-600">
                  This booking was automatically extracted from Gmail into your{' '}
                  <strong className="font-semibold text-slate-900">{row.category}</strong> category.
                  Sync it to save the row into Google Sheets and stage the Gmail confirmation draft
                  below.
                </p>
                {row.suggestedReply && (
                  <div className="rounded-md border border-slate-200 bg-slate-50 px-3.5 py-2.5 text-xs leading-relaxed text-slate-700 whitespace-pre-wrap">
                    {row.suggestedReply}
                  </div>
                )}
                {row.threadId && onRequestSyncThread && (
                  <div className="flex justify-end">
                    <button
                      type="button"
                      disabled={busy}
                      onClick={() => onRequestSyncThread(row.threadId!)}
                      className="inline-flex items-center gap-1.5 rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] disabled:opacity-50 whitespace-nowrap shrink-0"
                    >
                      <Send className="h-3.5 w-3.5" />
                      Sync to Sheet &amp; Stage Draft
                    </button>
                  </div>
                )}
              </div>
            ) : (
              <p className="mt-2 text-xs text-slate-500">
                Rows imported from your template spreadsheet do not have an originating Gmail draft.
                Newly triaged emails from <span className="font-mono">{inputLabel}</span> attach
                a staged confirmation draft directly to each created row.
              </p>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

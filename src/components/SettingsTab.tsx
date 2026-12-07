import React, { useEffect, useState } from 'react';
import {
  ArrowUpRight,
  Check,
  Copy,
  FileSpreadsheet,
  RotateCcw,
  Save,
  SlidersHorizontal,
  Timer,
  Unlink,
} from 'lucide-react';
import {
  DEFAULT_WORKSPACE_SETTINGS,
  type IntakeScope,
  type PollingIntervalSeconds,
  type SortOrder,
  type WorkspaceSettings,
  type WorkspaceSetupResult,
} from '../types/logistics';

const GMAIL_LABEL_REGEX = /^[a-zA-Z0-9 _./-]{1,64}$/;
const SHEET_TAB_REGEX = /^[^[\]*?:/\\'\r\n]{1,50}$/;

interface SettingsTabProps {
  spreadsheetId: string;
  sheetMeta: WorkspaceSetupResult | null;
  sheetInput: string;
  onChangeSheetInput: (value: string) => void;
  seedTemplateRows: boolean;
  onChangeSeedTemplateRows: (checked: boolean) => void;
  settings: WorkspaceSettings;
  onSaveSettings: (next: WorkspaceSettings) => void;
  onRequestSetupEnvironment: (existingIdInput?: string, overrideSheetName?: string) => void;
  onRequestClearConnection: () => void;
  autoTriageEnabled: boolean;
  countdownSec: number;
  onToggleAutoTriage: () => void;
  busyAction: boolean;
  appsScriptPreview: string;
  copiedScript: boolean;
  showScriptCode: boolean;
  onToggleShowScript: () => void;
  onCopyAppsScript: () => void;
}

export const SettingsTab: React.FC<SettingsTabProps> = ({
  spreadsheetId,
  sheetMeta,
  sheetInput,
  onChangeSheetInput,
  seedTemplateRows,
  onChangeSeedTemplateRows,
  settings,
  onSaveSettings,
  onRequestSetupEnvironment,
  onRequestClearConnection,
  autoTriageEnabled,
  countdownSec,
  onToggleAutoTriage,
  busyAction,
  appsScriptPreview,
  copiedScript,
  showScriptCode,
  onToggleShowScript,
  onCopyAppsScript,
}) => {
  const [draftSettings, setDraftSettings] = useState<WorkspaceSettings>(settings);
  const [validationError, setValidationError] = useState<string | null>(null);

  useEffect(() => {
    setDraftSettings(settings);
  }, [settings]);

  const hasUnsavedChanges =
    draftSettings.inputLabel.trim() !== settings.inputLabel ||
    draftSettings.processedLabel.trim() !== settings.processedLabel ||
    draftSettings.sheetName.trim() !== settings.sheetName ||
    draftSettings.pollingSeconds !== settings.pollingSeconds ||
    draftSettings.defaultSortOrder !== settings.defaultSortOrder ||
    draftSettings.intakeScope !== settings.intakeScope ||
    draftSettings.executiveEmails.trim() !== settings.executiveEmails ||
    draftSettings.autoMoveFromInbox !== settings.autoMoveFromInbox;

  const handleSubmitPreferences = (e: React.FormEvent) => {
    e.preventDefault();
    const inputLabel = draftSettings.inputLabel.trim();
    const processedLabel = draftSettings.processedLabel.trim();
    const sheetName = draftSettings.sheetName.trim();

    if (!GMAIL_LABEL_REGEX.test(inputLabel)) {
      setValidationError(
        'Input Gmail label must be 1–64 characters using letters, numbers, spaces, hyphens, underscores, slashes, or dots.'
      );
      return;
    }
    if (!GMAIL_LABEL_REGEX.test(processedLabel)) {
      setValidationError(
        'Processed Gmail label must be 1–64 characters using letters, numbers, spaces, hyphens, underscores, slashes, or dots.'
      );
      return;
    }
    if (inputLabel.toLowerCase() === processedLabel.toLowerCase()) {
      setValidationError('Input and Processed Gmail labels must be different.');
      return;
    }
    if (!SHEET_TAB_REGEX.test(sheetName)) {
      setValidationError(
        'Sheet tab name must be 1–50 characters and cannot contain brackets, quotes, colons, slashes, asterisks, or question marks.'
      );
      return;
    }

    setValidationError(null);
    onSaveSettings({
      ...draftSettings,
      inputLabel,
      processedLabel,
      sheetName,
      executiveEmails: draftSettings.executiveEmails.trim(),
    });
  };

  const handleResetDefaults = () => {
    setValidationError(null);
    setDraftSettings(DEFAULT_WORKSPACE_SETTINGS);
    onSaveSettings(DEFAULT_WORKSPACE_SETTINGS);
  };

  const resolvedDraftTab = SHEET_TAB_REGEX.test(draftSettings.sheetName.trim())
    ? draftSettings.sheetName.trim()
    : settings.sheetName;

  return (
    <div className="mt-6 space-y-6">
      {/* Current Google Sheet Connection Status Banner */}
      <section className="rounded-lg border border-slate-200 bg-white p-6">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="flex items-start gap-3">
            <FileSpreadsheet className="mt-0.5 h-5 w-5 shrink-0 text-[#1B365D]" />
            <div>
              <h2 className="font-display text-base font-semibold text-slate-900">
                Google Sheet Connection
              </h2>
              {spreadsheetId ? (
                <div className="mt-1 space-y-1 text-xs text-slate-600">
                  <div>
                    <span className="font-semibold text-slate-900">
                      {sheetMeta?.spreadsheetTitle || 'Executive Travel & Logistics Hub'}
                    </span>
                    <span aria-hidden="true"> · </span>
                    <span className="font-mono">
                      Tab: {sheetMeta?.sheetName || settings.sheetName}
                    </span>
                  </div>
                  <div className="font-mono text-[11px] text-slate-500 break-all">
                    Spreadsheet ID: {spreadsheetId}
                  </div>
                </div>
              ) : (
                <p className="mt-1 text-xs text-slate-500">
                  No Google Sheet connected yet. Create a new Hub spreadsheet or connect an existing
                  one below.
                </p>
              )}
            </div>
          </div>

          {spreadsheetId && (
            <div className="flex flex-wrap items-center gap-2.5 shrink-0">
              <a
                href={
                  sheetMeta?.spreadsheetUrl ||
                  `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`
                }
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-[#1B365D] transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
              >
                Open in Sheets
                <ArrowUpRight className="h-3.5 w-3.5" />
              </a>
              <button
                type="button"
                disabled={busyAction}
                onClick={onRequestClearConnection}
                className="inline-flex items-center gap-1.5 rounded-md border border-red-200 bg-white px-3.5 py-2 text-xs font-medium text-red-700 transition-colors hover:bg-red-50 disabled:opacity-50 whitespace-nowrap shrink-0"
              >
                <Unlink className="h-3.5 w-3.5" />
                Disconnect Sheet
              </button>
            </div>
          )}
        </div>

        <div className="mt-6 grid grid-cols-1 gap-6 border-t border-slate-200 pt-6 lg:grid-cols-2">
          <div>
            <h3 className="font-display text-sm font-semibold text-slate-900">
              Create New Hub Sheet
            </h3>
            <p className="mt-1.5 text-xs leading-relaxed text-slate-600">
              Creates a formatted Google Sheet on tab{' '}
              <span className="font-mono">{resolvedDraftTab}</span> with live totals and verifies
              your Gmail labels.
            </p>
            <label className="mt-3.5 flex cursor-pointer items-center gap-2 text-xs text-slate-700">
              <input
                type="checkbox"
                checked={seedTemplateRows}
                onChange={(e) => onChangeSeedTemplateRows(e.target.checked)}
                className="h-4 w-4 rounded border-slate-300 text-[#1B365D] focus:ring-[#1B365D]"
              />
              <span>Include sample starter bookings</span>
            </label>
            <button
              type="button"
              disabled={busyAction}
              onClick={() => onRequestSetupEnvironment(undefined, resolvedDraftTab)}
              className="mt-4 rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              Create New Hub Sheet
            </button>
          </div>

          <div>
            <h3 className="font-display text-sm font-semibold text-slate-900">
              Connect Existing Google Sheet
            </h3>
            <p className="mt-1.5 text-xs leading-relaxed text-slate-600">
              Paste your Google Sheets URL or ID to connect and format it without overwriting your
              existing rows.
            </p>
            <div className="mt-4 flex flex-col gap-2.5 sm:flex-row">
              <input
                type="text"
                value={sheetInput}
                onChange={(e) => onChangeSheetInput(e.target.value)}
                placeholder="https://docs.google.com/spreadsheets/d/..."
                aria-label="Google Spreadsheet URL or ID"
                className="flex-1 rounded-md border border-slate-300 px-3 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
              />
              <button
                type="button"
                disabled={busyAction || !sheetInput.trim()}
                onClick={() => onRequestSetupEnvironment(sheetInput, resolvedDraftTab)}
                className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-800 transition-colors hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0"
              >
                Connect &amp; Format
              </button>
            </div>
          </div>
        </div>
      </section>

      {/* Gmail Labels, Polling Cadence & Ledger Preferences */}
      <section className="rounded-lg border border-slate-200 bg-white p-6">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="flex items-start gap-3">
            <SlidersHorizontal className="mt-0.5 h-5 w-5 shrink-0 text-[#1B365D]" />
            <div>
              <h2 className="font-display text-base font-semibold text-slate-900">
                Gmail Labels, Polling &amp; Ledger Preferences
              </h2>
              <p className="mt-1 text-xs text-slate-600">
                Customize the Gmail intake/processed labels, target Google Sheet tab name, default
                sorting, and automatic polling interval.
              </p>
            </div>
          </div>
          {hasUnsavedChanges && (
            <span className="font-mono text-xs font-medium text-amber-700">Unsaved changes</span>
          )}
        </div>

        <form onSubmit={handleSubmitPreferences} className="mt-6 space-y-5">
          {validationError && (
            <div
              role="alert"
              className="rounded-md border border-red-200 bg-red-50 px-4 py-2.5 text-xs text-red-900"
            >
              {validationError}
            </div>
          )}

          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-3">
            <div>
              <label
                htmlFor="setting-input-label"
                className="block text-xs font-medium text-slate-700"
              >
                Gmail Intake Label
              </label>
              <input
                id="setting-input-label"
                type="text"
                value={draftSettings.inputLabel}
                onChange={(e) =>
                  setDraftSettings((prev) => ({ ...prev, inputLabel: e.target.value }))
                }
                placeholder="Exec-Brain-Dump"
                className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 font-mono text-xs text-slate-900 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
              />
              <p className="mt-1 text-[11px] text-slate-500">
                Threads scanned for unprocessed travel emails
              </p>
            </div>

            <div>
              <label
                htmlFor="setting-processed-label"
                className="block text-xs font-medium text-slate-700"
              >
                Gmail Processed Label
              </label>
              <input
                id="setting-processed-label"
                type="text"
                value={draftSettings.processedLabel}
                onChange={(e) =>
                  setDraftSettings((prev) => ({ ...prev, processedLabel: e.target.value }))
                }
                placeholder="Exec-Processed"
                className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 font-mono text-xs text-slate-900 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
              />
              <p className="mt-1 text-[11px] text-slate-500">
                Applied after extraction to prevent duplicate rows
              </p>
            </div>

            <div>
              <label
                htmlFor="setting-sheet-tab"
                className="block text-xs font-medium text-slate-700"
              >
                Target Sheet Tab Name
              </label>
              <input
                id="setting-sheet-tab"
                type="text"
                value={draftSettings.sheetName}
                onChange={(e) =>
                  setDraftSettings((prev) => ({ ...prev, sheetName: e.target.value }))
                }
                placeholder="Hub"
                className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 font-mono text-xs text-slate-900 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
              />
              <p className="mt-1 text-[11px] text-slate-500">
                Falls back to the first worksheet if tab is missing
              </p>
            </div>

            <div>
              <label
                htmlFor="setting-polling-cadence"
                className="block text-xs font-medium text-slate-700"
              >
                Auto-Triage Polling Interval
              </label>
              <select
                id="setting-polling-cadence"
                value={draftSettings.pollingSeconds}
                onChange={(e) =>
                  setDraftSettings((prev) => ({
                    ...prev,
                    pollingSeconds: Number(e.target.value) as PollingIntervalSeconds,
                  }))
                }
                className="mt-1.5 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-800 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
              >
                <option value={30}>Every 30 seconds</option>
                <option value={60}>Every 60 seconds (Default)</option>
                <option value={120}>Every 2 minutes</option>
                <option value={300}>Every 5 minutes</option>
              </select>
            </div>

            <div>
              <label
                htmlFor="setting-default-sort"
                className="block text-xs font-medium text-slate-700"
              >
                Default Ledger Sort Order
              </label>
              <select
                id="setting-default-sort"
                value={draftSettings.defaultSortOrder}
                onChange={(e) =>
                  setDraftSettings((prev) => ({
                    ...prev,
                    defaultSortOrder: e.target.value as SortOrder,
                  }))
                }
                className="mt-1.5 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-800 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
              >
                <option value="chronological">Chronological (Date &amp; Time)</option>
                <option value="tripId">Trip ID (TRP-101, TRP-102…)</option>
                <option value="sheetOrder">Google Sheet Row Order</option>
              </select>
            </div>

            <div>
              <label
                htmlFor="setting-intake-scope"
                className="block text-xs font-medium text-slate-700"
              >
                Gmail Intake Source
              </label>
              <select
                id="setting-intake-scope"
                value={draftSettings.intakeScope}
                onChange={(e) =>
                  setDraftSettings((prev) => ({
                    ...prev,
                    intakeScope: e.target.value as IntakeScope,
                  }))
                }
                className="mt-1.5 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-800 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
              >
                <option value="labelAndInbox">
                  Label ({draftSettings.inputLabel.trim() || 'Exec-Brain-Dump'}) + Inbox Travel Emails
                </option>
                <option value="labelOnly">
                  Configured Label Only ({draftSettings.inputLabel.trim() || 'Exec-Brain-Dump'})
                </option>
              </select>
              <p className="mt-1 text-[11px] text-slate-500">
                Controls whether recent Inbox travel/itinerary emails are auto-categorized alongside your intake label
              </p>
            </div>

            <div>
              <label
                htmlFor="setting-executive-emails"
                className="block text-xs font-medium text-slate-700"
              >
                Executive Sender Email(s) (Optional)
              </label>
              <input
                id="setting-executive-emails"
                type="text"
                value={draftSettings.executiveEmails}
                onChange={(e) =>
                  setDraftSettings((prev) => ({ ...prev, executiveEmails: e.target.value }))
                }
                placeholder="exec@company.com, ceo@company.com"
                className="mt-1.5 w-full rounded-md border border-slate-300 px-3 py-2 font-mono text-xs text-slate-900 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
              />
              <p className="mt-1 text-[11px] text-slate-500">
                Auto-captures every email from these senders without needing manual Gmail labeling
              </p>
            </div>
          </div>

          <label className="flex cursor-pointer items-center gap-2.5 rounded-md border border-slate-200 bg-slate-50/70 px-3.5 py-2.5 text-xs text-slate-700">
            <input
              type="checkbox"
              checked={draftSettings.autoMoveFromInbox}
              onChange={(e) =>
                setDraftSettings((prev) => ({ ...prev, autoMoveFromInbox: e.target.checked }))
              }
              className="h-4 w-4 rounded border-slate-300 text-[#1B365D] focus:ring-[#1B365D]"
            />
            <span>
              Automatically apply{' '}
              <span className="font-mono text-slate-900">
                {draftSettings.inputLabel.trim() || 'Exec-Brain-Dump'}
              </span>{' '}
              +{' '}
              <span className="font-mono text-slate-900">
                {draftSettings.processedLabel.trim() || 'Exec-Processed'}
              </span>{' '}
              and move triaged emails out of Gmail Inbox
            </span>
          </label>

          <div className="flex flex-wrap items-center justify-between gap-4 border-t border-slate-200 pt-4">
            <button
              type="button"
              onClick={handleResetDefaults}
              className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-500 transition-colors hover:text-slate-900 whitespace-nowrap shrink-0"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              Reset to Defaults
            </button>
            <button
              type="submit"
              className="inline-flex items-center gap-1.5 rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] whitespace-nowrap shrink-0"
            >
              <Save className="h-3.5 w-3.5" />
              Save Preferences
            </button>
          </div>
        </form>

        {/* In-App Polling Control */}
        <div className="mt-6 flex flex-wrap items-center justify-between gap-4 rounded-md border border-slate-200 bg-slate-50 px-4 py-3.5">
          <div className="flex items-start gap-2.5">
            <Timer className="mt-0.5 h-4 w-4 shrink-0 text-[#1B365D]" />
            <div>
              <div className="text-xs font-semibold text-slate-900">
                In-App Auto-Triage Polling
              </div>
              <p className="mt-0.5 text-xs text-slate-600">
                {autoTriageEnabled
                  ? `Active: scanning "${settings.inputLabel}" every ${settings.pollingSeconds}s (next run in ${countdownSec}s).`
                  : `Paused: enable to check "${settings.inputLabel}" every ${settings.pollingSeconds}s while this dashboard is open.`}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onToggleAutoTriage}
            className={`rounded-md px-4 py-2 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
              autoTriageEnabled
                ? 'bg-slate-900 text-white hover:bg-slate-800'
                : 'border border-slate-300 bg-white text-slate-800 hover:bg-slate-100'
            }`}
          >
            {autoTriageEnabled
              ? `Pause Auto-Triage (${countdownSec}s)`
              : `Enable ${settings.pollingSeconds}s Auto-Triage`}
          </button>
        </div>
      </section>

      {/* 24/7 Cloud Automation (Google Apps Script Companion) */}
      <section className="rounded-lg border border-slate-200 bg-white p-6">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div>
            <h2 className="font-display text-base font-semibold text-slate-900">
              24/7 Cloud Automation (Apps Script)
            </h2>
            <p className="mt-1 max-w-2xl text-xs leading-relaxed text-slate-600">
              Optional: paste this script into your Google Sheet (<span className="font-mono">Extensions → Apps Script</span>) to keep triage running 24/7 even when your browser tab is closed.
            </p>
          </div>
          <div className="flex items-center gap-2.5 shrink-0">
            <button
              type="button"
              onClick={onToggleShowScript}
              className="rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              {showScriptCode ? 'Hide Setup & Code' : 'View Setup & Code'}
            </button>
            <button
              type="button"
              onClick={onCopyAppsScript}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] whitespace-nowrap shrink-0"
            >
              {copiedScript ? (
                <>
                  <Check className="h-3.5 w-3.5" />
                  Copied Script
                </>
              ) : (
                <>
                  <Copy className="h-3.5 w-3.5" />
                  Copy Apps Script
                </>
              )}
            </button>
          </div>
        </div>

        {showScriptCode && (
          <div className="mt-4 space-y-4 border-t border-slate-200 pt-4">
            <ol className="grid grid-cols-1 gap-3 text-xs text-slate-600 sm:grid-cols-3">
              <li>
                <strong className="font-semibold text-slate-900">1. Paste Script:</strong> Open{' '}
                <span className="font-mono">Extensions → Apps Script</span> in your Sheet, paste the
                copied code, save, and reload your Sheet.
              </li>
              <li>
                <strong className="font-semibold text-slate-900">2. Add Key:</strong> Copy your API
                key from{' '}
                <a
                  href="https://aistudio.google.com/apikey"
                  target="_blank"
                  rel="noopener noreferrer"
                  className="font-medium text-[#1B365D] underline"
                >
                  aistudio.google.com/apikey
                </a>{' '}
                and run <span className="font-mono">⚡ Logistics Hub → Set Gemini API Key</span>.
              </li>
              <li>
                <strong className="font-semibold text-slate-900">3. Run &amp; Automate:</strong> Run{' '}
                <span className="font-mono">⚡ Logistics Hub → Run AI Triage Once</span> to verify a
                new row + Gmail Draft, then enable the 1-minute trigger.
              </li>
            </ol>
            <pre className="max-h-80 overflow-auto rounded-md border border-slate-200 bg-slate-900 p-4 font-mono text-[11px] leading-relaxed text-slate-100">
              <code>{appsScriptPreview}</code>
            </pre>
          </div>
        )}
      </section>
    </div>
  );
};

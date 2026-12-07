import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  AlertTriangle,
  ArrowUpDown,
  ArrowUpRight,
  BookOpen,
  Building2,
  Calendar,
  Car,
  CheckCircle2,
  Clock,
  Download,
  FileSpreadsheet,
  FileText,
  Image as ImageIcon,
  Inbox,
  Layers,
  LayoutGrid,
  List,
  LogOut,
  Mail,
  Menu,
  Plane,
  Play,
  RefreshCw,
  Search,
  Send,
  Settings,
  Timer,
  X,
} from 'lucide-react';
import { ConfirmActionModal, type ConfirmActionConfig } from './components/ConfirmActionModal';
import { GoogleSignInButton } from './components/GoogleSignInButton';
import { InstructionsTab } from './components/InstructionsTab';
import { RowDetailDrawer } from './components/RowDetailDrawer';
import { SampleEmailModal } from './components/SampleEmailModal';
import { SettingsTab } from './components/SettingsTab';
import {
  AuthExpiredError,
  extractSpreadsheetGid,
  extractSpreadsheetId,
  workspaceApi,
} from './lib/apiClient';
import { buildAppsScriptCode } from './lib/appsScriptTemplate';
import { createDemoQueue, createDemoRows, DEMO_SHEET_META } from './lib/demoData';
import { googleSignIn, initAuth, logout } from './lib/firebaseAuth';
import {
  CATEGORY_OPTIONS,
  DEFAULT_WORKSPACE_SETTINGS,
  STATUS_OPTIONS,
  type AttachmentKind,
  type BookingCategory,
  type BookingStatus,
  type HubRow,
  type PollingIntervalSeconds,
  type QueuedEmail,
  type SortOrder,
  type WorkspaceSettings,
  type WorkspaceSetupResult,
} from './types/logistics';

type ActiveView = 'ledger' | 'queue' | 'instructions' | 'settings';
type StatusFilter = 'All' | BookingStatus;
type CategoryFilter = 'All' | BookingCategory;

const STORAGE_SHEET_KEY = 'exec_hub_spreadsheet_id';
const STORAGE_SHEET_META_KEY = 'exec_hub_spreadsheet_meta';
const STORAGE_SETTINGS_KEY = 'exec_hub_settings_v1';

function readStoredMeta(): WorkspaceSetupResult | null {
  try {
    const raw = localStorage.getItem(STORAGE_SHEET_META_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as WorkspaceSetupResult;
    if (parsed?.spreadsheetId) return parsed;
    return null;
  } catch {
    return null;
  }
}

function readStoredSettings(): WorkspaceSettings {
  try {
    const raw = localStorage.getItem(STORAGE_SETTINGS_KEY);
    if (!raw) return DEFAULT_WORKSPACE_SETTINGS;
    const parsed = JSON.parse(raw) as Partial<WorkspaceSettings>;
    const validPoll: PollingIntervalSeconds =
      parsed.pollingSeconds === 30 ||
      parsed.pollingSeconds === 60 ||
      parsed.pollingSeconds === 120 ||
      parsed.pollingSeconds === 300
        ? parsed.pollingSeconds
        : DEFAULT_WORKSPACE_SETTINGS.pollingSeconds;
    const validSort: SortOrder =
      parsed.defaultSortOrder === 'chronological' ||
      parsed.defaultSortOrder === 'tripId' ||
      parsed.defaultSortOrder === 'sheetOrder'
        ? parsed.defaultSortOrder
        : DEFAULT_WORKSPACE_SETTINGS.defaultSortOrder;

    return {
      inputLabel:
        typeof parsed.inputLabel === 'string' && parsed.inputLabel.trim()
          ? parsed.inputLabel.trim()
          : DEFAULT_WORKSPACE_SETTINGS.inputLabel,
      processedLabel:
        typeof parsed.processedLabel === 'string' && parsed.processedLabel.trim()
          ? parsed.processedLabel.trim()
          : DEFAULT_WORKSPACE_SETTINGS.processedLabel,
      sheetName:
        typeof parsed.sheetName === 'string' && parsed.sheetName.trim()
          ? parsed.sheetName.trim()
          : DEFAULT_WORKSPACE_SETTINGS.sheetName,
      pollingSeconds: validPoll,
      defaultSortOrder: validSort,
      intakeScope: parsed.intakeScope === 'labelOnly' ? 'labelOnly' : 'labelAndInbox',
      executiveEmails:
        typeof parsed.executiveEmails === 'string' ? parsed.executiveEmails.trim() : '',
      autoMoveFromInbox:
        typeof parsed.autoMoveFromInbox === 'boolean'
          ? parsed.autoMoveFromInbox
          : DEFAULT_WORKSPACE_SETTINGS.autoMoveFromInbox,
    };
  } catch {
    return DEFAULT_WORKSPACE_SETTINGS;
  }
}

function sanitizeCsvCell(value: string | number): string {
  const str = String(value ?? '');
  const trimmedStart = str.trimStart();
  const safe = /^[=+\-@\t\r]/.test(trimmedStart) ? `'${str}` : str;
  return `"${safe.replace(/"/g, '""')}"`;
}

function formatUsd(amount: number): string {
  return new Intl.NumberFormat('en-US', {
    style: 'currency',
    currency: 'USD',
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(amount);
}

function parseSortDate(dateStr: string): number {
  const match = dateStr.trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) return Number.MAX_SAFE_INTEGER;
  return Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
}

function parseStartMinutes(timeTz: string): number {
  const match = timeTz.match(/(\d{1,2}):(\d{2})\s*(AM|PM)?/i);
  if (!match) return 9999;
  let hours = Number(match[1]);
  const minutes = Number(match[2]);
  const period = match[3]?.toUpperCase();
  if (period === 'PM' && hours < 12) hours += 12;
  if (period === 'AM' && hours === 12) hours = 0;
  return hours * 60 + minutes;
}

function CategoryIcon({ category }: { category: BookingCategory }) {
  if (category === 'Flight') return <Plane className="h-3.5 w-3.5 text-[#1B365D]" />;
  if (category === 'Hotel') return <Building2 className="h-3.5 w-3.5 text-[#1B365D]" />;
  if (category === 'Ground') return <Car className="h-3.5 w-3.5 text-[#1B365D]" />;
  return <Calendar className="h-3.5 w-3.5 text-[#1B365D]" />;
}

function AttachmentIcon({ kind }: { kind: AttachmentKind }) {
  if (kind === 'image') return <ImageIcon className="h-3.5 w-3.5 text-[#1B365D]" />;
  if (kind === 'calendar') return <Calendar className="h-3.5 w-3.5 text-[#1B365D]" />;
  return <FileText className="h-3.5 w-3.5 text-[#1B365D]" />;
}

export default function App() {
  const [user, setUser] = useState<User | null>(null);
  const [needsAuth, setNeedsAuth] = useState(true);
  const [isLoggingIn, setIsLoggingIn] = useState(false);
  const [demoMode, setDemoMode] = useState(false);

  const [activeView, setActiveView] = useState<ActiveView>('ledger');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  const [spreadsheetId, setSpreadsheetId] = useState<string>(() => {
    try {
      return localStorage.getItem(STORAGE_SHEET_KEY) || '';
    } catch {
      return '';
    }
  });
  const [sheetMeta, setSheetMeta] = useState<WorkspaceSetupResult | null>(() => readStoredMeta());
  const [sheetInput, setSheetInput] = useState<string>(() => {
    try {
      return localStorage.getItem(STORAGE_SHEET_KEY) || '';
    } catch {
      return '';
    }
  });
  const [settings, setSettings] = useState<WorkspaceSettings>(() => readStoredSettings());
  const [seedTemplateRows, setSeedTemplateRows] = useState(true);

  const [sheetRows, setSheetRows] = useState<HubRow[]>([]);
  const [gmailRows, setGmailRows] = useState<HubRow[]>([]);
  const [queue, setQueue] = useState<QueuedEmail[]>([]);
  const [loadingData, setLoadingData] = useState(false);
  const [categorizingGmail, setCategorizingGmail] = useState(false);
  const [busyAction, setBusyAction] = useState(false);

  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('All');
  const [categoryFilter, setCategoryFilter] = useState<CategoryFilter>('All');
  const [sortOrder, setSortOrder] = useState<SortOrder>(() => readStoredSettings().defaultSortOrder);
  const [ledgerViewMode, setLedgerViewMode] = useState<'grouped' | 'table'>('grouped');

  const [selectedRow, setSelectedRow] = useState<HubRow | null>(null);
  const [sampleModalOpen, setSampleModalOpen] = useState(false);
  const [confirmConfig, setConfirmConfig] = useState<ConfirmActionConfig | null>(null);

  const [autoTriageEnabled, setAutoTriageEnabled] = useState(false);
  const [countdownSec, setCountdownSec] = useState<number>(() => readStoredSettings().pollingSeconds);

  const [copiedScript, setCopiedScript] = useState(false);
  const [showScriptCode, setShowScriptCode] = useState(false);

  const [notice, setNotice] = useState<{ type: 'success' | 'error'; text: string } | null>(null);
  const scannedThreadIdsRef = useRef<Set<string>>(new Set());
  const demoTimeoutRef = useRef<number | null>(null);

  const rows = useMemo(() => {
    const sheetThreadIds = new Set(
      sheetRows.map((r) => r.threadId).filter((id): id is string => Boolean(id))
    );
    const unsyncedGmail = gmailRows.filter((g) => !g.threadId || !sheetThreadIds.has(g.threadId));
    return [...sheetRows, ...unsyncedGmail];
  }, [gmailRows, sheetRows]);

  const showNotice = useCallback((type: 'success' | 'error', text: string) => {
    setNotice({ type, text });
  }, []);

  const handleApiError = useCallback(
    (err: unknown) => {
      if (err instanceof AuthExpiredError) {
        setNeedsAuth(true);
        setAutoTriageEnabled(false);
        showNotice('error', err.message);
        return;
      }
      const message = err instanceof Error ? err.message : 'Operation failed.';
      showNotice('error', message);
    },
    [showNotice]
  );

  useEffect(() => {
    const unsub = initAuth(
      (authedUser) => {
        setUser(authedUser);
        setNeedsAuth(false);
        setDemoMode(false);
      },
      () => {
        setNeedsAuth(true);
        setAutoTriageEnabled(false);
      }
    );
    return () => {
      unsub();
      if (demoTimeoutRef.current !== null) {
        window.clearTimeout(demoTimeoutRef.current);
      }
    };
  }, []);

  const persistSheetMeta = useCallback((meta: WorkspaceSetupResult) => {
    setSpreadsheetId(meta.spreadsheetId);
    setSheetInput(meta.spreadsheetId);
    setSheetMeta(meta);
    try {
      localStorage.setItem(STORAGE_SHEET_KEY, meta.spreadsheetId);
      localStorage.setItem(STORAGE_SHEET_META_KEY, JSON.stringify(meta));
    } catch {
      // Ignore storage quota errors
    }
  }, []);

  const startDemoMode = useCallback(() => {
    if (demoTimeoutRef.current !== null) {
      window.clearTimeout(demoTimeoutRef.current);
    }
    setDemoMode(true);
    setActiveView('ledger');
    setLedgerViewMode('grouped');
    setSearchQuery('');
    setStatusFilter('All');
    setCategoryFilter('All');
    setSelectedRow(null);
    setConfirmConfig(null);
    setSheetRows([]);
    setGmailRows([]);
    setQueue(createDemoQueue());
    setCategorizingGmail(true);
    setNotice(null);

    demoTimeoutRef.current = window.setTimeout(() => {
      setGmailRows(createDemoRows());
      setCategorizingGmail(false);
      showNotice(
        'success',
        'Demo: Scanned 4 sample executive emails from Gmail and auto-categorized 8 items across Flight, Hotel, Ground, and Meeting.'
      );
    }, 850);
  }, [showNotice]);

  const refreshWorkspaceData = useCallback(
    async (targetSheetId?: string, overrideSettings?: WorkspaceSettings) => {
      if (demoMode) {
        startDemoMode();
        return;
      }
      if (needsAuth) return;
      const activeId = targetSheetId !== undefined ? targetSheetId : spreadsheetId;
      const activeSettings = overrideSettings ?? settings;
      setLoadingData(true);
      let loadedSheetRows: HubRow[] = [];
      try {
        const [queueRes, rowsRes] = await Promise.all([
          workspaceApi.getQueue({
            inputLabel: activeSettings.inputLabel,
            processedLabel: activeSettings.processedLabel,
            intakeScope: activeSettings.intakeScope,
            executiveEmails: activeSettings.executiveEmails,
          }),
          activeId
            ? workspaceApi.getRows(activeId, { sheetName: activeSettings.sheetName })
            : Promise.resolve({ rows: [] as HubRow[] }),
        ]);
        loadedSheetRows = rowsRes.rows;
        setQueue(queueRes.queue);
        setSheetRows(loadedSheetRows);
        setSelectedRow((prev) =>
          prev && prev.source !== 'gmail'
            ? loadedSheetRows.find((r) => r.rowNumber === prev.rowNumber) ?? null
            : prev
        );
      } catch (err) {
        handleApiError(err);
        setLoadingData(false);
        return;
      } finally {
        setLoadingData(false);
      }

      // Automatically fetch unprocessed Gmail threads and categorize them onto the dashboard (read-only)
      setCategorizingGmail(true);
      try {
        const sheetThreadIds = loadedSheetRows
          .map((r) => r.threadId)
          .filter((id): id is string => Boolean(id));
        const skipThreadIds = Array.from(
          new Set([...sheetThreadIds, ...Array.from(scannedThreadIdsRef.current)])
        );

        let maxTripNum = 100;
        const tripSummaries: string[] = [];
        for (const r of loadedSheetRows) {
          const match = r.tripId.match(/TRP-(\d+)/i);
          if (match) {
            const n = Number.parseInt(match[1], 10);
            if (n > maxTripNum) maxTripNum = n;
          }
          if (r.tripId && tripSummaries.length < 15) {
            tripSummaries.push(`${r.tripId}: ${r.category} | ${r.date} | ${r.routeLocation}`);
          }
        }

        const catRes = await workspaceApi.autoCategorizeGmail({
          inputLabel: activeSettings.inputLabel,
          processedLabel: activeSettings.processedLabel,
          intakeScope: activeSettings.intakeScope,
          executiveEmails: activeSettings.executiveEmails,
          skipThreadIds,
          existingTripsContext: tripSummaries.join('\n'),
          startTripNum: maxTripNum + 1,
        });

        for (const id of catRes.skippedThreadIds) {
          scannedThreadIdsRef.current.add(id);
        }
        for (const row of catRes.rows) {
          if (row.threadId) scannedThreadIdsRef.current.add(row.threadId);
        }

        const sheetThreadSet = new Set(sheetThreadIds);
        setGmailRows((prev) => {
          const incomingThreadIds = new Set(
            catRes.rows.map((r) => r.threadId).filter((id): id is string => Boolean(id))
          );
          const preserved = prev.filter(
            (r) =>
              (!r.threadId || !incomingThreadIds.has(r.threadId)) &&
              (!r.threadId || !sheetThreadSet.has(r.threadId))
          );
          const merged = [...preserved, ...catRes.rows];
          return merged.map((r, idx) => ({ ...r, rowNumber: -(idx + 1) }));
        });

        if (catRes.rows.length > 0) {
          showNotice(
            'success',
            `Fetched ${catRes.matchedThreads} email(s) from Gmail and placed ${catRes.rows.length} item(s) into dashboard categories.`
          );
        } else if (catRes.errors.length > 0) {
          showNotice('error', `Gmail auto-categorization notice: ${catRes.errors[0]}`);
        }
      } catch (err) {
        if (err instanceof AuthExpiredError) {
          handleApiError(err);
        } else {
          const message = err instanceof Error ? err.message : 'Gmail scan failed.';
          showNotice('error', message);
        }
      } finally {
        setCategorizingGmail(false);
      }
    },
    [demoMode, handleApiError, needsAuth, settings, showNotice, spreadsheetId, startDemoMode]
  );

  const exitDemoMode = useCallback(() => {
    if (demoTimeoutRef.current !== null) {
      window.clearTimeout(demoTimeoutRef.current);
    }
    setDemoMode(false);
    setCategorizingGmail(false);
    setSelectedRow(null);
    setConfirmConfig(null);
    setSheetRows([]);
    setGmailRows([]);
    setQueue([]);
    setNotice(null);
    if (!needsAuth) {
      void refreshWorkspaceData();
    }
  }, [needsAuth, refreshWorkspaceData]);

  useEffect(() => {
    if (!needsAuth && !demoMode) {
      void refreshWorkspaceData();
    }
  }, [demoMode, needsAuth, refreshWorkspaceData]);

  // Configurable Auto-Triage Polling
  const runningAutoRef = useRef(false);
  useEffect(() => {
    if (demoMode || !autoTriageEnabled || needsAuth || !spreadsheetId) {
      return;
    }
    const timer = window.setInterval(() => {
      setCountdownSec((prev) => {
        if (prev <= 1) {
          if (!runningAutoRef.current) {
            runningAutoRef.current = true;
            void (async () => {
              try {
                const res = await workspaceApi.runTriage(spreadsheetId, {
                  inputLabel: settings.inputLabel,
                  processedLabel: settings.processedLabel,
                  sheetName: settings.sheetName,
                  intakeScope: settings.intakeScope,
                  executiveEmails: settings.executiveEmails,
                  autoMoveFromInbox: settings.autoMoveFromInbox,
                });
                if (res.processedCount > 0) {
                  showNotice(
                    'success',
                    `Auto-triage processed ${res.processedCount} email(s), logged ${res.bookingsAdded} booking row(s) to ${settings.sheetName}, and staged Gmail drafts.`
                  );
                }
                await refreshWorkspaceData(spreadsheetId);
              } catch (err) {
                handleApiError(err);
              } finally {
                runningAutoRef.current = false;
              }
            })();
          }
          return settings.pollingSeconds;
        }
        return prev - 1;
      });
    }, 1000);

    return () => window.clearInterval(timer);
  }, [
    autoTriageEnabled,
    demoMode,
    handleApiError,
    needsAuth,
    refreshWorkspaceData,
    settings.autoMoveFromInbox,
    settings.executiveEmails,
    settings.inputLabel,
    settings.intakeScope,
    settings.pollingSeconds,
    settings.processedLabel,
    settings.sheetName,
    showNotice,
    spreadsheetId,
  ]);

  const handleLogin = async () => {
    setIsLoggingIn(true);
    setNotice(null);
    try {
      const result = await googleSignIn();
      setUser(result.user);
      setNeedsAuth(false);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Google Sign-In failed.';
      showNotice('error', msg);
    } finally {
      setIsLoggingIn(false);
    }
  };

  const handleSignOut = async () => {
    setAutoTriageEnabled(false);
    await logout();
    setUser(null);
    setNeedsAuth(true);
    setSheetRows([]);
    setGmailRows([]);
    scannedThreadIdsRef.current.clear();
    setQueue([]);
    setSelectedRow(null);
  };

  const handleSaveSettings = (next: WorkspaceSettings) => {
    const rescanNeeded =
      next.inputLabel !== settings.inputLabel ||
      next.processedLabel !== settings.processedLabel ||
      next.intakeScope !== settings.intakeScope ||
      next.executiveEmails !== settings.executiveEmails;
    if (rescanNeeded) {
      scannedThreadIdsRef.current.clear();
      setGmailRows([]);
    }
    setSettings(next);
    setSortOrder(next.defaultSortOrder);
    setCountdownSec(next.pollingSeconds);
    try {
      localStorage.setItem(STORAGE_SETTINGS_KEY, JSON.stringify(next));
    } catch {
      // Ignore storage quota errors
    }
    showNotice(
      'success',
      `Saved settings (Input: "${next.inputLabel}", Processed: "${next.processedLabel}", Tab: "${next.sheetName}", Poll: ${next.pollingSeconds}s).`
    );
    void refreshWorkspaceData(spreadsheetId, next);
  };

  const requestClearConnection = () => {
    if (!spreadsheetId) return;
    setConfirmConfig({
      title: 'Disconnect Google Sheet',
      description:
        'Unlink this spreadsheet from the dashboard? Your Google Sheet and Gmail labels remain untouched in Google Drive and Gmail.',
      details: [`Spreadsheet: ${sheetMeta?.spreadsheetTitle || spreadsheetId}`],
      confirmLabel: 'Disconnect Sheet',
      tone: 'danger',
      onConfirm: () => {
        setAutoTriageEnabled(false);
        setSpreadsheetId('');
        setSheetMeta(null);
        setSheetInput('');
        setSheetRows([]);
        setSelectedRow(null);
        try {
          localStorage.removeItem(STORAGE_SHEET_KEY);
          localStorage.removeItem(STORAGE_SHEET_META_KEY);
        } catch {
          // Ignore storage quota errors
        }
        setConfirmConfig(null);
        showNotice('success', 'Disconnected Google Sheet from this dashboard.');
      },
    });
  };

  const requestSetupEnvironment = (existingIdInput?: string, overrideSheetName?: string) => {
    if (demoMode) {
      showNotice(
        'error',
        'Demo Mode runs locally. Click "Connect Google Workspace" in the demo banner to create or link a real Google Sheet.'
      );
      return;
    }
    const parsedId = existingIdInput ? extractSpreadsheetId(existingIdInput) : undefined;
    const parsedGid = existingIdInput ? extractSpreadsheetGid(existingIdInput) : undefined;
    if (existingIdInput && !parsedId) {
      showNotice('error', 'Enter a valid Google Sheets URL or Spreadsheet ID.');
      return;
    }

    const activeSheetTab = overrideSheetName?.trim() || settings.sheetName;

    setConfirmConfig({
      title: parsedId
        ? 'Format Existing Google Sheet & Gmail Labels'
        : 'Create Hub Google Sheet & Gmail Labels',
      description: parsedId
        ? `This will apply the Executive Travel & Logistics Hub layout on ${
            parsedGid !== undefined ? `the linked worksheet tab (gid ${parsedGid})` : `tab "${activeSheetTab}"`
          } (KPI formulas in M4:P5, B9:K9 booking columns, M9:O14 category breakdown, status/category dropdowns) without overwriting existing booking rows, and ensure Gmail labels exist.`
        : `This will create a new Google Spreadsheet titled "Executive Travel & Logistics Hub" in your Drive (tab "${activeSheetTab}") with live KPI formulas, category spend breakdown, dropdown validations, and Gmail labels.`,
      details: [
        `Gmail Labels: ${settings.inputLabel}, ${settings.processedLabel}`,
        parsedGid !== undefined
          ? `Target Tab: Linked URL gid ${parsedGid} (B9:K9 Bookings, M4:P5 KPIs, M9:O14 Rollups)`
          : `Target Tab: ${activeSheetTab} (B9:K9 Bookings, M4:P5 KPIs, M9:O14 Rollups)`,
        ...(!parsedId && seedTemplateRows
          ? ['Seed Data: 10 initial bookings (TRP-101 & TRP-102, $9,165.00)']
          : []),
      ],
      confirmLabel: parsedId ? 'Format Sheet & Labels' : 'Create Sheet & Labels',
      onConfirm: async () => {
        setBusyAction(true);
        try {
          const setup = await workspaceApi.setupEnvironment({
            spreadsheetId: parsedId ?? undefined,
            sheetGid: parsedGid,
            seedTemplate: !parsedId ? seedTemplateRows : false,
            inputLabel: settings.inputLabel,
            processedLabel: settings.processedLabel,
            sheetName: activeSheetTab,
          });
          persistSheetMeta(setup);
          if (setup.sheetName && setup.sheetName !== settings.sheetName) {
            const synced = { ...settings, sheetName: setup.sheetName };
            setSettings(synced);
            try {
              localStorage.setItem(STORAGE_SETTINGS_KEY, JSON.stringify(synced));
            } catch {
              // Ignore storage quota errors
            }
          }
          setConfirmConfig(null);
          showNotice(
            'success',
            `Connected to "${setup.spreadsheetTitle}" (tab "${setup.sheetName}") and verified Gmail labels.`
          );
          await refreshWorkspaceData(setup.spreadsheetId, {
            ...settings,
            sheetName: setup.sheetName,
          });
          setActiveView('ledger');
        } catch (err) {
          setConfirmConfig(null);
          handleApiError(err);
        } finally {
          setBusyAction(false);
        }
      },
    });
  };

  const requestSyncGmailToWorkspace = (targetThreadIds?: string[]) => {
    const unsyncedThreads =
      targetThreadIds && targetThreadIds.length > 0
        ? targetThreadIds
        : Array.from(
            new Set(
              gmailRows
                .map((r) => r.threadId)
                .filter((id): id is string => Boolean(id))
            )
          );

    if (demoMode && unsyncedThreads.length === 0) {
      showNotice(
        'success',
        'All demo emails are already synced to the Demo Sheet. Click "Replay Demo" to run again.'
      );
      return;
    }

    const pendingCount = unsyncedThreads.length > 0 ? unsyncedThreads.length : queue.length;
    const creatingNewSheet = !spreadsheetId;

    setConfirmConfig({
      title: creatingNewSheet
        ? 'Create Hub Sheet, Sync Categories & Stage Drafts'
        : 'Sync Categorized Gmail Bookings to Sheet & Drafts',
      description: creatingNewSheet
        ? `Create a new "Executive Travel & Logistics Hub" Google Sheet (tab "${settings.sheetName}"), save ${pendingCount} Gmail thread(s) into B10:K, stage Gmail confirmation Drafts, and apply "${settings.processedLabel}".`
        : `Write ${pendingCount} Gmail thread(s) into "${sheetMeta?.spreadsheetTitle || spreadsheetId}" (${settings.sheetName}!B10:K), stage Gmail Draft confirmation replies, and apply "${settings.processedLabel}".`,
      details: [
        creatingNewSheet
          ? `New Google Sheet: Executive Travel & Logistics Hub (${settings.sheetName})`
          : `Target Spreadsheet: ${sheetMeta?.spreadsheetTitle || spreadsheetId} (${settings.sheetName})`,
        `Gmail Threads to Sync: ${pendingCount}`,
        settings.autoMoveFromInbox
          ? `Gmail Labels: Apply ${settings.inputLabel} + ${settings.processedLabel} & move out of Inbox`
          : `Gmail Labels: Apply ${settings.inputLabel} + ${settings.processedLabel}`,
      ],
      confirmLabel: creatingNewSheet ? 'Create Sheet & Sync' : 'Sync to Sheet & Drafts',
      onConfirm: async () => {
        if (demoMode) {
          const targetSet = new Set(unsyncedThreads);
          const toSync = gmailRows.filter((r) => r.threadId && targetSet.has(r.threadId));
          const startNum = 10 + sheetRows.length;
          const syncedNew: HubRow[] = toSync.map((r, idx) => ({
            ...r,
            rowNumber: startNum + idx,
            source: 'sheet',
            draftId: r.threadId ? `demo-draft-${r.threadId}` : 'demo-draft',
            draftSubject: `Re: ${r.emailSubject || `${r.tripId} Logistics Confirmation`}`,
            draftBody:
              r.suggestedReply ||
              `Confirmed ${r.category} booking (${r.providerCarrier}, Ref: ${r.confirmationNumber}).`,
          }));
          setSheetRows((prev) => [...prev, ...syncedNew]);
          setGmailRows((prev) => prev.filter((r) => !r.threadId || !targetSet.has(r.threadId)));
          setQueue((prev) => prev.filter((q) => !targetSet.has(q.threadId)));
          setSelectedRow(null);
          setConfirmConfig(null);
          showNotice(
            'success',
            `Demo: Synced ${syncedNew.length} row(s) to Demo Sheet and staged Gmail Draft replies for review.`
          );
          return;
        }

        setBusyAction(true);
        try {
          let activeSheetId = spreadsheetId;
          let activeTabName = settings.sheetName;

          if (!activeSheetId) {
            const setup = await workspaceApi.setupEnvironment({
              seedTemplate: false,
              inputLabel: settings.inputLabel,
              processedLabel: settings.processedLabel,
              sheetName: settings.sheetName,
            });
            persistSheetMeta(setup);
            activeSheetId = setup.spreadsheetId;
            activeTabName = setup.sheetName;
          }

          const res = await workspaceApi.runTriage(activeSheetId, {
            inputLabel: settings.inputLabel,
            processedLabel: settings.processedLabel,
            sheetName: activeTabName,
            intakeScope: settings.intakeScope,
            executiveEmails: settings.executiveEmails,
            autoMoveFromInbox: settings.autoMoveFromInbox,
            threadIds: unsyncedThreads.length > 0 ? unsyncedThreads : undefined,
          });

          const syncedSet = new Set(res.items.map((item) => item.threadId));
          setGmailRows((prev) => prev.filter((r) => !r.threadId || !syncedSet.has(r.threadId)));
          setSelectedRow(null);
          setConfirmConfig(null);

          if (res.processedCount === 0 && res.errors.length === 0) {
            showNotice(
              'success',
              `No unprocessed travel threads remaining under "${settings.inputLabel}".`
            );
          } else if (res.errors.length > 0) {
            showNotice(
              'error',
              `Synced ${res.processedCount} thread(s) with ${res.errors.length} error(s): ${res.errors[0]}`
            );
          } else {
            showNotice(
              'success',
              `Synced ${res.processedCount} email(s), logged ${res.bookingsAdded} booking row(s) to ${activeTabName}, and staged Gmail Draft(s).`
            );
          }

          await refreshWorkspaceData(activeSheetId, {
            ...settings,
            sheetName: activeTabName,
          });
        } catch (err) {
          setConfirmConfig(null);
          handleApiError(err);
        } finally {
          setBusyAction(false);
        }
      },
    });
  };

  const requestRunTriage = () => {
    requestSyncGmailToWorkspace();
  };

  const handleToggleAutoTriage = () => {
    if (demoMode) {
      showNotice(
        'error',
        'Auto-Triage polling requires a live Google Workspace connection. Use "Replay Demo" to re-run the example extraction.'
      );
      return;
    }
    if (autoTriageEnabled) {
      setAutoTriageEnabled(false);
      showNotice('success', 'Automatic triage polling paused.');
      return;
    }
    if (!spreadsheetId) {
      showNotice('error', 'Set up or connect a Google Sheet before enabling Auto-Triage.');
      setActiveView('settings');
      return;
    }
    setConfirmConfig({
      title: `Enable ${settings.pollingSeconds}s Auto-Triage`,
      description: `While this dashboard remains open, it will automatically check your "${settings.inputLabel}" Gmail label every ${settings.pollingSeconds} seconds, extract Trip bookings from PDFs, images, and calendar invites into your Google Sheet, and stage Gmail Draft replies.`,
      details: [
        `Polling interval: Every ${settings.pollingSeconds} seconds`,
        'Human-in-the-loop: Replies are staged as Gmail Drafts, never auto-sent',
        'Tip: For 24/7 execution when closed, copy the Apps Script companion in Settings',
      ],
      confirmLabel: `Enable ${settings.pollingSeconds}s Auto-Triage`,
      onConfirm: () => {
        setCountdownSec(settings.pollingSeconds);
        setAutoTriageEnabled(true);
        setConfirmConfig(null);
        showNotice('success', `${settings.pollingSeconds}-second Auto-Triage is active.`);
      },
    });
  };

  const handleSendSampleEmail = async (payload: {
    subject: string;
    body: string;
    autoLabel: boolean;
  }) => {
    setBusyAction(true);
    try {
      const res = await workspaceApi.sendSampleEmail({
        ...payload,
        inputLabel: settings.inputLabel,
      });
      setSampleModalOpen(false);
      showNotice(
        'success',
        `Sample email with BA204_Flight_Receipt_XK92LP.pdf sent to ${res.recipient}${
          res.labeled ? ` and labeled "${settings.inputLabel}".` : '.'
        }`
      );
      await refreshWorkspaceData();
    } catch (err) {
      handleApiError(err);
    } finally {
      setBusyAction(false);
    }
  };

  const requestStatusChange = (row: HubRow, newStatus: BookingStatus) => {
    if (row.status === newStatus) return;
    setConfirmConfig({
      title: demoMode ? 'Update Demo Booking Status' : 'Update Google Sheet Status',
      description: `Update row ${row.rowNumber} (${row.tripId} · ${row.providerCarrier}) status${demoMode ? ' in this demo preview' : ' in your Google Sheet'}?`,
      details: [`Current status: ${row.status}`, `New status: ${newStatus}`],
      confirmLabel: 'Update Status',
      onConfirm: async () => {
        if (demoMode) {
          setSheetRows((prev) =>
            prev.map((r) => (r.rowNumber === row.rowNumber ? { ...r, status: newStatus } : r))
          );
          setSelectedRow((prev) =>
            prev && prev.rowNumber === row.rowNumber ? { ...prev, status: newStatus } : prev
          );
          setConfirmConfig(null);
          showNotice('success', `Demo: Updated row ${row.rowNumber} status to "${newStatus}".`);
          return;
        }
        setBusyAction(true);
        try {
          await workspaceApi.updateStatus(spreadsheetId, row.rowNumber, newStatus, {
            sheetName: settings.sheetName,
          });
          setConfirmConfig(null);
          showNotice('success', `Updated row ${row.rowNumber} status to "${newStatus}".`);
          await refreshWorkspaceData();
        } catch (err) {
          setConfirmConfig(null);
          handleApiError(err);
        } finally {
          setBusyAction(false);
        }
      },
    });
  };

  const requestSaveDraft = (row: HubRow, editedBody: string) => {
    if (!row.draftId || !row.threadId) return;
    setConfirmConfig({
      title: demoMode ? 'Save Demo Draft Reply' : 'Overwrite Gmail Draft',
      description: `Save your updated reply text to the staged Gmail draft for ${row.tripId} (${row.providerCarrier})?`,
      details: [`Recipient: ${row.draftTo || 'Thread sender'}`],
      confirmLabel: 'Save Draft',
      onConfirm: async () => {
        if (demoMode) {
          setSheetRows((prev) =>
            prev.map((r) => (r.threadId === row.threadId ? { ...r, draftBody: editedBody } : r))
          );
          setSelectedRow((prev) => (prev ? { ...prev, draftBody: editedBody } : prev));
          setConfirmConfig(null);
          showNotice('success', 'Demo: Saved updated reply to staged draft.');
          return;
        }
        setBusyAction(true);
        try {
          await workspaceApi.saveDraft({
            draftId: row.draftId!,
            threadId: row.threadId!,
            to: row.draftTo || '',
            subject: row.draftSubject || `Re: ${row.tripId} Logistics Confirmation`,
            body: editedBody,
          });
          setConfirmConfig(null);
          showNotice('success', 'Saved updated reply to Gmail Drafts.');
          await refreshWorkspaceData();
        } catch (err) {
          setConfirmConfig(null);
          handleApiError(err);
        } finally {
          setBusyAction(false);
        }
      },
    });
  };

  const requestSendDraft = (row: HubRow, editedBody: string) => {
    if (!row.draftId) return;

    const linkedRows = row.threadId
      ? rows.filter((r) => r.threadId === row.threadId)
      : [row];
    const pendingRowsToConfirm = linkedRows.filter((r) => r.status === 'Pending');
    const targetRowNumbers = pendingRowsToConfirm.map((r) => r.rowNumber);

    const details = [
      `To: ${row.draftTo || 'Thread sender'}`,
      `Subject: ${row.draftSubject || `Re: ${row.tripId} Logistics Confirmation`}`,
      ...(pendingRowsToConfirm.length > 0
        ? pendingRowsToConfirm.map(
            (r) => `Mark Confirmed: Row ${r.rowNumber} (${r.category} · ${r.providerCarrier})`
          )
        : ['No linked Pending rows to update (Urgent Change rows remain flagged)']),
    ];

    setConfirmConfig({
      title: 'Approve & Send Gmail Reply',
      description:
        pendingRowsToConfirm.length > 0
          ? `Send this confirmation reply via Gmail and mark ${pendingRowsToConfirm.length} linked Pending row(s) as "Confirmed" in your Google Sheet?`
          : 'Send this confirmation reply via Gmail?',
      details,
      confirmLabel: 'Send Email & Confirm',
      onConfirm: async () => {
        if (demoMode) {
          const targetSet = new Set(targetRowNumbers);
          setSheetRows((prev) =>
            prev.map((r) => {
              const updatedStatus = targetSet.has(r.rowNumber) ? ('Confirmed' as BookingStatus) : r.status;
              if (r.threadId === row.threadId) {
                return { ...r, status: updatedStatus, draftId: '', draftBody: editedBody };
              }
              return { ...r, status: updatedStatus };
            })
          );
          setSelectedRow(null);
          setConfirmConfig(null);
          showNotice(
            'success',
            targetRowNumbers.length > 0
              ? `Demo: Reply approved and marked ${targetRowNumbers.length} linked Pending row(s) Confirmed.`
              : 'Demo: Confirmation reply approved.'
          );
          return;
        }
        setBusyAction(true);
        try {
          const res = await workspaceApi.sendDraftAndApprove({
            draftId: row.draftId!,
            spreadsheetId,
            rowNumbers: targetRowNumbers,
            sheetName: settings.sheetName,
            threadId: row.threadId,
            to: row.draftTo,
            subject: row.draftSubject,
            editedBody,
          });
          setConfirmConfig(null);
          showNotice(
            'success',
            res.updatedRows.length > 0
              ? `Reply sent and marked ${res.updatedRows.length} linked Pending row(s) Confirmed.`
              : 'Confirmation reply sent via Gmail.'
          );
          await refreshWorkspaceData();
        } catch (err) {
          setConfirmConfig(null);
          handleApiError(err);
        } finally {
          setBusyAction(false);
        }
      },
    });
  };

  const handleCopyAppsScript = async () => {
    const code = buildAppsScriptCode({
      spreadsheetId: spreadsheetId || undefined,
      inputLabel: settings.inputLabel,
      processedLabel: settings.processedLabel,
      sheetName: settings.sheetName,
    });
    try {
      await navigator.clipboard.writeText(code);
      setCopiedScript(true);
      showNotice('success', 'Copied 24/7 Google Apps Script code to clipboard.');
      window.setTimeout(() => setCopiedScript(false), 2500);
    } catch {
      setShowScriptCode(true);
      showNotice('error', 'Clipboard unavailable—copy the script from the code block below.');
    }
  };

  const filteredAndSortedRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const filtered = rows.filter((row) => {
      if (statusFilter !== 'All' && row.status !== statusFilter) return false;
      if (categoryFilter !== 'All' && row.category !== categoryFilter) return false;
      if (!q) return true;
      return (
        row.tripId.toLowerCase().includes(q) ||
        row.routeLocation.toLowerCase().includes(q) ||
        row.providerCarrier.toLowerCase().includes(q) ||
        row.confirmationNumber.toLowerCase().includes(q) ||
        row.actionNotes.toLowerCase().includes(q)
      );
    });

    const sorted = [...filtered];
    if (sortOrder === 'chronological') {
      sorted.sort((a, b) => {
        const dDiff = parseSortDate(a.date) - parseSortDate(b.date);
        if (dDiff !== 0) return dDiff;
        const tDiff = parseStartMinutes(a.timeTz) - parseStartMinutes(b.timeTz);
        if (tDiff !== 0) return tDiff;
        return a.rowNumber - b.rowNumber;
      });
    } else if (sortOrder === 'tripId') {
      sorted.sort((a, b) => {
        const tripCmp = a.tripId.localeCompare(b.tripId);
        if (tripCmp !== 0) return tripCmp;
        const dDiff = parseSortDate(a.date) - parseSortDate(b.date);
        if (dDiff !== 0) return dDiff;
        return a.rowNumber - b.rowNumber;
      });
    } else {
      sorted.sort((a, b) => a.rowNumber - b.rowNumber);
    }
    return sorted;
  }, [categoryFilter, rows, searchQuery, sortOrder, statusFilter]);

  const selectedSiblingRows = useMemo(() => {
    if (!selectedRow?.threadId) return selectedRow ? [selectedRow] : [];
    return rows.filter((r) => r.threadId === selectedRow.threadId);
  }, [rows, selectedRow]);

  const metrics = useMemo(() => {
    const totalBookings = rows.length;
    const urgentPending = rows.filter(
      (r) => r.status === 'Urgent Change' || r.status === 'Pending'
    ).length;
    const confirmedCount = rows.filter((r) => r.status === 'Confirmed').length;
    const confirmedRate =
      totalBookings > 0 ? `${((confirmedCount / totalBookings) * 100).toFixed(1)}%` : '0.0%';
    const totalSpend = rows.reduce((sum, r) => sum + r.cost, 0);

    const byCategory = CATEGORY_OPTIONS.map((cat) => {
      const matching = rows.filter((r) => r.category === cat);
      return {
        category: cat,
        count: matching.length,
        spend: matching.reduce((sum, r) => sum + r.cost, 0),
      };
    });

    return {
      totalBookings,
      urgentPending,
      confirmedRate,
      totalSpendFormatted: formatUsd(totalSpend),
      byCategory,
    };
  }, [rows]);

  const handleDownloadCsv = () => {
    if (filteredAndSortedRows.length === 0) return;
    const headers = [
      'Trip ID',
      'Category',
      'Date',
      'Time & TZ',
      'Route / Location',
      'Provider / Carrier',
      'Confirmation #',
      'Cost',
      'Status',
      'Action / Notes',
      'Gmail Thread',
    ];
    const lines = [
      headers.map(sanitizeCsvCell).join(','),
      ...filteredAndSortedRows.map((row) =>
        [
          row.tripId,
          row.category,
          row.date,
          row.timeTz,
          row.routeLocation,
          row.providerCarrier,
          row.confirmationNumber,
          row.cost.toFixed(2),
          row.status,
          row.actionNotes,
          row.threadUrl || '',
        ]
          .map(sanitizeCsvCell)
          .join(',')
      ),
    ];
    const blob = new Blob([lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'executive-logistics-hub.csv';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    showNotice('success', `Exported ${filteredAndSortedRows.length} booking row(s) to CSV.`);
  };

  const appsScriptPreview = useMemo(
    () =>
      buildAppsScriptCode({
        spreadsheetId: spreadsheetId || undefined,
        inputLabel: settings.inputLabel,
        processedLabel: settings.processedLabel,
        sheetName: sheetMeta?.sheetName || settings.sheetName,
        intakeScope: settings.intakeScope,
        executiveEmails: settings.executiveEmails,
        autoMoveFromInbox: settings.autoMoveFromInbox,
      }),
    [
      settings.inputLabel,
      settings.processedLabel,
      settings.sheetName,
      settings.intakeScope,
      settings.executiveEmails,
      settings.autoMoveFromInbox,
      sheetMeta?.sheetName,
      spreadsheetId,
    ]
  );

  const activeSheetUrl = demoMode
    ? DEMO_SHEET_META.spreadsheetUrl
    : spreadsheetId
      ? sheetMeta?.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`
      : '';

  if (needsAuth && !demoMode) {
    return (
      <div className="min-h-screen bg-slate-50 text-slate-900">
        <header className="border-b border-slate-200 bg-white">
          <div className="mx-auto flex max-w-5xl items-center justify-between gap-6 px-6 py-4">
            <a
              href="/"
              className="font-display text-lg font-bold tracking-tight text-[#1B365D] whitespace-nowrap shrink-0"
            >
              Executive Logistics Hub
            </a>
            <button
              type="button"
              onClick={handleLogin}
              disabled={isLoggingIn}
              className="rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              {isLoggingIn ? 'Connecting...' : 'Sign in'}
            </button>
          </div>
        </header>

        <main className="mx-auto max-w-5xl px-6 py-14 lg:py-20">
          {notice && (
            <div
              role="alert"
              className={`mb-8 flex items-center justify-between gap-4 rounded-md border px-4 py-3 text-sm ${
                notice.type === 'error'
                  ? 'border-red-200 bg-red-50 text-red-900'
                  : 'border-emerald-200 bg-emerald-50 text-emerald-900'
              }`}
            >
              <span>{notice.text}</span>
              <button
                type="button"
                onClick={() => setNotice(null)}
                aria-label="Dismiss notice"
                className="text-current opacity-70 hover:opacity-100"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
          )}

          <div className="grid grid-cols-1 items-center gap-10 lg:grid-cols-12">
            <div className="lg:col-span-7">
              <h1 className="max-w-xl font-display text-3xl font-bold tracking-tight text-slate-900 sm:text-5xl [text-wrap:balance]">
                Turn messy executive travel emails into an organized itinerary
              </h1>
              <p className="mt-4 max-w-lg text-base leading-relaxed text-slate-600">
                Automatically scans Gmail for flights, hotels, ground transport, and meetings,
                organizes everything chronologically, syncs to Google Sheets, and drafts replies
                for your approval.
              </p>

              <div className="mt-8 flex flex-wrap items-center gap-3">
                <GoogleSignInButton onClick={handleLogin} disabled={isLoggingIn} />
                <button
                  type="button"
                  onClick={startDemoMode}
                  disabled={isLoggingIn}
                  className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-4 py-2.5 text-sm font-medium text-[#1B365D] transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
                >
                  <Play className="h-4 w-4" />
                  Run Interactive Demo
                </button>
              </div>
            </div>

            <div className="rounded-lg border border-slate-200 bg-white p-6 lg:col-span-5">
              <h2 className="font-display text-sm font-semibold text-slate-900">
                How It Works
              </h2>

              <div className="mt-4 divide-y divide-slate-200 text-sm">
                <div className="pb-3.5">
                  <div className="text-xs font-semibold text-[#1B365D]">
                    1. Automatic Gmail Intake
                  </div>
                  <p className="mt-1 text-slate-600">
                    Reads forwarded travel receipts, PDFs, screenshots, and calendar invites in any
                    order.
                  </p>
                </div>

                <div className="py-3.5">
                  <div className="text-xs font-semibold text-[#1B365D]">
                    2. Instant Category Sorting
                  </div>
                  <p className="mt-1 text-slate-600">
                    Organizes every booking into Flight, Hotel, Ground, and Meeting chronologically.
                  </p>
                </div>

                <div className="pt-3.5">
                  <div className="text-xs font-semibold text-[#1B365D]">
                    3. Sheet Sync &amp; Draft Review
                  </div>
                  <p className="mt-1 text-slate-600">
                    Updates your Google Sheet and stages Gmail confirmation drafts for your approval.
                  </p>
                </div>
              </div>
            </div>
          </div>
        </main>
      </div>
    );
  }

  const navItems: { id: ActiveView; label: string; icon: React.ReactNode; count?: number }[] = [
    {
      id: 'ledger',
      label: 'Hub Ledger',
      icon: <FileSpreadsheet className="h-4 w-4" />,
      count: rows.length,
    },
    {
      id: 'queue',
      label: 'Intake Queue',
      icon: <Inbox className="h-4 w-4" />,
      count: queue.length,
    },
    {
      id: 'instructions',
      label: 'Instructions',
      icon: <BookOpen className="h-4 w-4" />,
    },
    {
      id: 'settings',
      label: 'Settings',
      icon: <Settings className="h-4 w-4" />,
    },
  ];

  return (
    <div className="flex min-h-screen bg-slate-50 text-slate-900">
      {/* Desktop Sidebar */}
      <aside className="hidden w-64 shrink-0 flex-col border-r border-slate-200 bg-white lg:flex">
        <div className="border-b border-slate-200 px-5 py-4">
          <div className="font-display text-base font-bold tracking-tight text-[#1B365D] whitespace-nowrap">
            Executive Logistics Hub
          </div>
        </div>

        <nav className="flex-1 space-y-1 px-3 py-4">
          {navItems.map((item) => {
            const active = activeView === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => setActiveView(item.id)}
                className={`flex w-full items-center justify-between rounded-md px-3 py-2.5 text-sm font-medium transition-colors whitespace-nowrap ${
                  active
                    ? 'bg-[#1B365D] text-white'
                    : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
                }`}
              >
                <span className="inline-flex items-center gap-2.5">
                  {item.icon}
                  <span>{item.label}</span>
                </span>
                {typeof item.count === 'number' && (
                  <span
                    className={`font-mono text-xs tabular-nums ${
                      active ? 'text-white/80' : 'text-slate-400'
                    }`}
                  >
                    {item.count}
                  </span>
                )}
              </button>
            );
          })}
        </nav>

        <div className="border-t border-slate-200 px-5 py-4">
          <div className="text-xs font-medium text-slate-500">Connected Google Sheet</div>
          {spreadsheetId ? (
            <div className="mt-1.5 space-y-1">
              <div className="truncate text-xs font-semibold text-slate-900">
                {sheetMeta?.spreadsheetTitle || 'Executive Travel & Logistics Hub'}
              </div>
              <div className="truncate font-mono text-[11px] text-slate-500">
                Tab: {sheetMeta?.sheetName || settings.sheetName} · {spreadsheetId.slice(0, 12)}…
              </div>
              <a
                href={activeSheetUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1 pt-1 text-xs font-medium text-[#1B365D] hover:underline"
              >
                Open in Sheets
                <ArrowUpRight className="h-3.5 w-3.5" />
              </a>
            </div>
          ) : (
            <button
              type="button"
              onClick={() => setActiveView('settings')}
              className="mt-1.5 text-xs font-medium text-[#1B365D] hover:underline"
            >
              Configure Sheet &amp; Labels →
            </button>
          )}
        </div>

        <div className="border-t border-slate-200 px-5 py-4">
          <div className="truncate text-xs font-medium text-slate-800">
            {demoMode ? 'Demo Preview Account' : user?.email || 'Workspace User'}
          </div>
          <button
            type="button"
            onClick={() => {
              if (demoMode) {
                exitDemoMode();
              } else {
                void handleSignOut();
              }
            }}
            className="mt-2 inline-flex items-center gap-1.5 text-xs font-medium text-slate-500 transition-colors hover:text-slate-900"
          >
            <LogOut className="h-3.5 w-3.5" />
            {demoMode ? 'Exit Demo' : 'Sign out'}
          </button>
        </div>
      </aside>

      {/* Mobile Drawer */}
      {mobileMenuOpen && (
        <div className="fixed inset-0 z-50 flex lg:hidden">
          <div
            className="fixed inset-0 bg-slate-900/40"
            onClick={() => setMobileMenuOpen(false)}
          />
          <aside className="relative flex w-72 max-w-full flex-col bg-white shadow-xl">
            <div className="flex items-center justify-between border-b border-slate-200 px-5 py-4">
              <span className="font-display text-base font-bold text-[#1B365D]">
                Executive Logistics Hub
              </span>
              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                aria-label="Close navigation menu"
                className="rounded p-1 text-slate-500"
              >
                <X className="h-5 w-5" />
              </button>
            </div>
            <nav className="flex-1 space-y-1 px-3 py-4">
              {navItems.map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => {
                    setActiveView(item.id);
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center justify-between rounded-md px-3 py-2.5 text-sm font-medium ${
                    activeView === item.id
                      ? 'bg-[#1B365D] text-white'
                      : 'text-slate-600 hover:bg-slate-100'
                  }`}
                >
                  <span className="inline-flex items-center gap-2.5">
                    {item.icon}
                    <span>{item.label}</span>
                  </span>
                  {typeof item.count === 'number' && (
                    <span className="font-mono text-xs tabular-nums">{item.count}</span>
                  )}
                </button>
              ))}
            </nav>
            <div className="border-t border-slate-200 px-5 py-4">
              <div className="text-xs font-medium text-slate-500">Connected Google Sheet</div>
              {spreadsheetId ? (
                <div className="mt-1.5 space-y-1">
                  <div className="truncate text-xs font-semibold text-slate-900">
                    {sheetMeta?.spreadsheetTitle || 'Executive Travel & Logistics Hub'}
                  </div>
                  <div className="truncate font-mono text-[11px] text-slate-500">
                    Tab: {sheetMeta?.sheetName || settings.sheetName}
                  </div>
                  <a
                    href={activeSheetUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-1 pt-1 text-xs font-medium text-[#1B365D] hover:underline"
                  >
                    Open in Sheets
                    <ArrowUpRight className="h-3.5 w-3.5" />
                  </a>
                </div>
              ) : (
                <button
                  type="button"
                  onClick={() => {
                    setActiveView('settings');
                    setMobileMenuOpen(false);
                  }}
                  className="mt-1.5 text-xs font-medium text-[#1B365D] hover:underline"
                >
                  Configure Sheet &amp; Labels →
                </button>
              )}
            </div>
            <div className="border-t border-slate-200 px-5 py-4">
              <div className="truncate text-xs text-slate-700">
                {demoMode ? 'Demo Preview Account' : user?.email}
              </div>
              <button
                type="button"
                onClick={() => {
                  if (demoMode) {
                    exitDemoMode();
                    setMobileMenuOpen(false);
                  } else {
                    void handleSignOut();
                  }
                }}
                className="mt-2 inline-flex items-center gap-1.5 text-xs font-medium text-slate-500"
              >
                <LogOut className="h-3.5 w-3.5" />
                {demoMode ? 'Exit Demo' : 'Sign out'}
              </button>
            </div>
          </aside>
        </div>
      )}

      {/* Main Content */}
      <div className="flex min-w-0 flex-1 flex-col">
        <header className="flex items-center justify-between gap-4 border-b border-slate-200 bg-white px-6 py-3.5">
          <div className="flex min-w-0 items-center gap-3">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              aria-label="Open menu"
              className="rounded-md p-1.5 text-slate-600 hover:bg-slate-100 lg:hidden"
            >
              <Menu className="h-5 w-5" />
            </button>
            <div className="truncate text-sm text-slate-500">
              <span className="font-medium text-slate-900">Logistics Hub</span>
              <span className="mx-2" aria-hidden="true">
                /
              </span>
              <span>
                {activeView === 'ledger'
                  ? 'Hub Ledger'
                  : activeView === 'queue'
                    ? `Intake Queue (${queue.length})`
                    : activeView === 'instructions'
                      ? 'Instructions'
                      : 'Settings'}
              </span>
            </div>
          </div>

          <div className="flex items-center gap-2.5 shrink-0">
            <button
              type="button"
              onClick={() => void refreshWorkspaceData()}
              disabled={loadingData || busyAction}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${loadingData ? 'animate-spin' : ''}`} />
              Refresh
            </button>
            <button
              type="button"
              onClick={requestRunTriage}
              disabled={busyAction}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              <Play className="h-3.5 w-3.5" />
              Run AI Triage{queue.length > 0 ? ` (${queue.length})` : ''}
            </button>
          </div>
        </header>

        <main className="flex-1 p-6 lg:p-8">
          {demoMode && (
            <div className="mb-6 flex flex-wrap items-center justify-between gap-3 rounded-lg border border-[#1B365D]/30 bg-white px-4 py-3">
              <div className="text-xs text-slate-700">
                <strong className="font-semibold text-[#1B365D]">Interactive Demo Mode:</strong>{' '}
                Showing 4 sample executive emails (PDF receipt, thread, .ics invite, screenshot)
                auto-categorized into Flight, Hotel, Ground &amp; Meeting.
              </div>
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={startDemoMode}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
                >
                  <RefreshCw className="h-3.5 w-3.5" />
                  Replay Demo
                </button>
                {needsAuth ? (
                  <button
                    type="button"
                    onClick={() => {
                      exitDemoMode();
                      void handleLogin();
                    }}
                    className="rounded-md bg-[#1B365D] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#142947] whitespace-nowrap shrink-0"
                  >
                    Connect Google Workspace
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={exitDemoMode}
                    className="rounded-md bg-[#1B365D] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#142947] whitespace-nowrap shrink-0"
                  >
                    Return to Live Account
                  </button>
                )}
              </div>
            </div>
          )}

          {notice && (
            <div
              role="status"
              className={`mb-6 flex items-center justify-between gap-4 rounded-md border px-4 py-3 text-sm ${
                notice.type === 'error'
                  ? 'border-red-200 bg-red-50 text-red-900'
                  : 'border-emerald-200 bg-emerald-50 text-emerald-900'
              }`}
            >
              <span>{notice.text}</span>
              <button
                type="button"
                onClick={() => setNotice(null)}
                aria-label="Dismiss notification"
                className="text-current opacity-70 hover:opacity-100"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
          )}

          {/* Top KPI Strip matching M4:P5 */}
          <section
            aria-label="Hub KPIs"
            className="grid grid-cols-2 divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white sm:grid-cols-4 sm:divide-x sm:divide-y-0"
          >
            <div className="px-5 py-4">
              <div className="text-xs font-medium text-slate-500">Total Bookings</div>
              <div className="mt-1.5 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                {metrics.totalBookings}
              </div>
              <div className="mt-1 text-xs text-slate-500">
                {queue.length} pending in Gmail queue
              </div>
            </div>
            <div className="px-5 py-4">
              <div className="text-xs font-medium text-slate-500">Urgent / Pending</div>
              <div className="mt-1.5 font-mono text-2xl font-semibold text-amber-700 tabular-nums">
                {metrics.urgentPending}
              </div>
              <div className="mt-1 text-xs text-slate-500">Requires review or update</div>
            </div>
            <div className="px-5 py-4">
              <div className="text-xs font-medium text-slate-500">Confirmed Rate</div>
              <div className="mt-1.5 font-mono text-2xl font-semibold text-emerald-700 tabular-nums">
                {metrics.confirmedRate}
              </div>
              <div className="mt-1 text-xs text-slate-500">Verified reservations</div>
            </div>
            <div className="px-5 py-4">
              <div className="text-xs font-medium text-slate-500">Total Travel Spend</div>
              <div className="mt-1.5 font-mono text-2xl font-semibold text-[#1B365D] tabular-nums">
                {metrics.totalSpendFormatted}
              </div>
              <div className="mt-1 text-xs text-slate-500">Across all Trip IDs</div>
            </div>
          </section>

          {/* Category Breakdown Strip matching M9:O14 — always visible */}
          <section
            aria-label="Category Spend Breakdown"
            className="mt-4 grid grid-cols-2 divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white sm:grid-cols-4 sm:divide-x sm:divide-y-0"
          >
            {metrics.byCategory.map((item) => {
              const activeCat = categoryFilter === item.category;
              return (
                <button
                  key={item.category}
                  type="button"
                  onClick={() =>
                    setCategoryFilter((prev) =>
                      prev === item.category ? 'All' : item.category
                    )
                  }
                  className={`flex items-center justify-between px-4 py-3 text-left transition-colors hover:bg-slate-50 ${
                    activeCat ? 'bg-slate-100 ring-1 ring-inset ring-[#1B365D]/30' : ''
                  }`}
                >
                  <span className="inline-flex items-center gap-2 text-xs font-medium text-slate-800">
                    <CategoryIcon category={item.category} />
                    <span>{item.category}</span>
                    <span className="font-mono text-[11px] text-slate-500 tabular-nums">
                      ({item.count})
                    </span>
                  </span>
                  <span className="font-mono text-xs font-semibold text-slate-900 tabular-nums">
                    {formatUsd(item.spend)}
                  </span>
                </button>
              );
            })}
          </section>

          {categorizingGmail && (
            <div className="mt-4 flex items-center justify-between rounded-md border border-slate-200 bg-white px-4 py-2.5 text-xs text-slate-700">
              <span className="inline-flex items-center gap-2">
                <RefreshCw className="h-3.5 w-3.5 animate-spin text-[#1B365D]" />
                Reading Gmail emails and categorizing bookings into Flight, Hotel, Ground, and
                Meeting…
              </span>
            </div>
          )}

          {gmailRows.length > 0 && (
            <div className="mt-4 flex flex-wrap items-center justify-between gap-3 rounded-lg border border-[#1B365D]/25 bg-white px-4 py-3">
              <div className="text-xs text-slate-700">
                <strong className="font-semibold text-[#1B365D]">
                  {gmailRows.length} booking item{gmailRows.length > 1 ? 's' : ''}
                </strong>{' '}
                auto-categorized from Gmail on your dashboard. Sync to save rows into Google Sheets
                and stage Gmail Draft replies.
              </div>
              <button
                type="button"
                disabled={busyAction}
                onClick={() => requestSyncGmailToWorkspace()}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#1B365D] px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] disabled:opacity-60 whitespace-nowrap shrink-0"
              >
                <Play className="h-3.5 w-3.5" />
                {spreadsheetId
                  ? 'Sync to Sheet & Stage Drafts'
                  : 'Create Sheet, Sync & Stage Drafts'}
              </button>
            </div>
          )}

          {/* VIEW 1: HUB LEDGER */}
          {activeView === 'ledger' && (
            <section className="mt-6 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-slate-200 bg-white px-4 py-3">
                <div className="flex flex-wrap items-center gap-2.5">
                  <div className="relative">
                    <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                    <input
                      type="search"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Search bookings..."
                      className="w-48 rounded-md border border-slate-300 py-1.5 pl-8 pr-3 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#1B365D] focus:outline-none focus:ring-1 focus:ring-[#1B365D]"
                    />
                  </div>

                  <select
                    aria-label="Filter by status"
                    value={statusFilter}
                    onChange={(e) => setStatusFilter(e.target.value as StatusFilter)}
                    className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 focus:border-[#1B365D] focus:outline-none"
                  >
                    <option value="All">All Statuses</option>
                    {STATUS_OPTIONS.map((opt) => (
                      <option key={opt} value={opt}>
                        {opt}
                      </option>
                    ))}
                  </select>

                  <div className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-700">
                    <ArrowUpDown className="h-3.5 w-3.5 text-slate-400" />
                    <select
                      aria-label="Sort bookings"
                      value={sortOrder}
                      onChange={(e) => setSortOrder(e.target.value as SortOrder)}
                      className="bg-transparent text-xs font-medium text-slate-700 focus:outline-none"
                    >
                      <option value="chronological">Date &amp; Time</option>
                      <option value="tripId">Trip ID</option>
                      <option value="sheetOrder">Sheet Row</option>
                    </select>
                  </div>

                  <div className="flex items-center gap-1 rounded-md bg-slate-100 p-1">
                    <button
                      type="button"
                      onClick={() => setLedgerViewMode('grouped')}
                      className={`inline-flex items-center gap-1 rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                        ledgerViewMode === 'grouped'
                          ? 'bg-white text-slate-900 shadow-sm'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      <LayoutGrid className="h-3 w-3" />
                      By Category
                    </button>
                    <button
                      type="button"
                      onClick={() => setLedgerViewMode('table')}
                      className={`inline-flex items-center gap-1 rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                        ledgerViewMode === 'table'
                          ? 'bg-white text-slate-900 shadow-sm'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      <List className="h-3 w-3" />
                      Table
                    </button>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  {spreadsheetId && (
                    <a
                      href={activeSheetUrl}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-[#1B365D] transition-colors hover:bg-slate-50 lg:hidden whitespace-nowrap shrink-0"
                    >
                      Open Sheet
                      <ArrowUpRight className="h-3.5 w-3.5" />
                    </a>
                  )}
                  <button
                    type="button"
                    onClick={handleDownloadCsv}
                    disabled={filteredAndSortedRows.length === 0}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    <Download className="h-3.5 w-3.5" />
                    Export CSV
                  </button>
                  <button
                    type="button"
                    onClick={() => setSampleModalOpen(true)}
                    disabled={busyAction}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
                  >
                    <Send className="h-3.5 w-3.5" />
                    Test Email
                  </button>
                  <button
                    type="button"
                    onClick={handleToggleAutoTriage}
                    className={`inline-flex items-center gap-1.5 rounded-md border px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                      autoTriageEnabled
                        ? 'border-[#1B365D] bg-[#1B365D]/10 text-[#1B365D]'
                        : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    <Timer className="h-3.5 w-3.5" />
                    {autoTriageEnabled ? `Auto (${countdownSec}s)` : 'Auto: Off'}
                  </button>
                </div>
              </div>

              {(loadingData || categorizingGmail) && rows.length === 0 ? (
                <div className="rounded-lg border border-slate-200 bg-white p-6 space-y-3">
                  {[1, 2, 3, 4].map((idx) => (
                    <div key={idx} className="h-10 animate-pulse rounded bg-slate-100" />
                  ))}
                </div>
              ) : filteredAndSortedRows.length === 0 ? (
                <div className="rounded-lg border border-slate-200 bg-white px-8 py-14 text-center">
                  <Layers className="mx-auto h-9 w-9 text-slate-400" />
                  <h2 className="mt-4 font-display text-base font-semibold text-slate-900">
                    {rows.length === 0
                      ? 'No travel or logistics emails found yet'
                      : 'No bookings match your current filters'}
                  </h2>
                  <p className="mx-auto mt-2 max-w-md text-sm text-slate-600">
                    {rows.length === 0
                      ? 'New travel emails sent to your Gmail appear here automatically. Try the interactive demo or send a test email.'
                      : 'Clear your search or reset filters to see all bookings.'}
                  </p>
                  <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
                    {rows.length === 0 ? (
                      <>
                        <button
                          type="button"
                          onClick={startDemoMode}
                          className="inline-flex items-center gap-1.5 rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#142947] whitespace-nowrap shrink-0"
                        >
                          <Play className="h-3.5 w-3.5" />
                          Run Interactive Demo
                        </button>
                        <button
                          type="button"
                          onClick={() => setSampleModalOpen(true)}
                          className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
                        >
                          Send Test Email
                        </button>
                        <button
                          type="button"
                          onClick={() => setActiveView('settings')}
                          className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
                        >
                          Connect Sheet
                        </button>
                      </>
                    ) : (
                      <button
                        type="button"
                        onClick={() => {
                          setSearchQuery('');
                          setStatusFilter('All');
                          setCategoryFilter('All');
                        }}
                        className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
                      >
                        Reset Filters
                      </button>
                    )}
                  </div>
                </div>
              ) : ledgerViewMode === 'grouped' ? (
                <div className="space-y-4">
                  {(categoryFilter === 'All'
                    ? CATEGORY_OPTIONS.filter((cat) =>
                        filteredAndSortedRows.some((r) => r.category === cat)
                      )
                    : [categoryFilter]
                  ).map((cat) => {
                    const catRows = filteredAndSortedRows.filter((r) => r.category === cat);
                    const catSpend = catRows.reduce((sum, r) => sum + r.cost, 0);
                    return (
                      <div
                        key={cat}
                        className="overflow-hidden rounded-lg border border-slate-200 bg-white"
                      >
                        <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50 px-4 py-2.5">
                          <div className="flex items-center gap-2 text-xs font-semibold text-slate-900">
                            <CategoryIcon category={cat} />
                            <span>{cat}</span>
                            <span className="font-mono text-[11px] font-normal text-slate-500 tabular-nums">
                              · {catRows.length}
                            </span>
                          </div>
                          <span className="font-mono text-xs font-semibold text-[#1B365D] tabular-nums">
                            {formatUsd(catSpend)}
                          </span>
                        </div>
                        {catRows.length === 0 ? (
                          <div className="px-4 py-4 text-xs text-slate-500">
                            No {cat.toLowerCase()} bookings yet.
                          </div>
                        ) : (
                          <div className="overflow-x-auto">
                            <table className="w-full border-collapse text-left text-xs">
                              <thead>
                                <tr className="border-b border-slate-200 bg-white text-slate-500">
                                  <th className="px-3.5 py-2.5 font-medium whitespace-nowrap">Trip ID</th>
                                  <th className="px-3.5 py-2.5 font-medium whitespace-nowrap">Date</th>
                                  <th className="px-3.5 py-2.5 font-medium whitespace-nowrap">Time</th>
                                  <th className="px-3.5 py-2.5 font-medium">Route / Location</th>
                                  <th className="px-3.5 py-2.5 font-medium">Provider</th>
                                  <th className="px-3.5 py-2.5 font-medium whitespace-nowrap">Ref #</th>
                                  <th className="px-3.5 py-2.5 font-medium text-right whitespace-nowrap">Cost</th>
                                  <th className="px-3.5 py-2.5 font-medium whitespace-nowrap">Status</th>
                                  <th className="px-3.5 py-2.5 font-medium">Notes</th>
                                  <th className="px-3.5 py-2.5 font-medium text-right whitespace-nowrap">Email</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-200">
                                {catRows.map((row) => (
                                  <tr
                                    key={`${row.source || 'sheet'}-${row.rowNumber}-${row.tripId}-${row.confirmationNumber}`}
                                    onClick={() => setSelectedRow(row)}
                                    className="cursor-pointer transition-colors hover:bg-slate-50"
                                  >
                                    <td className="px-3.5 py-3 align-top font-mono font-semibold text-[#1B365D] whitespace-nowrap">
                                      <div>{row.tripId}</div>
                                      {row.source === 'gmail' && (
                                        <div className="mt-0.5 font-sans text-[10px] font-medium text-slate-500">
                                          Unsynced
                                        </div>
                                      )}
                                    </td>
                                    <td className="px-3.5 py-3 align-top font-mono text-[11px] text-slate-700 tabular-nums whitespace-nowrap">
                                      {row.date}
                                    </td>
                                    <td className="px-3.5 py-3 align-top font-mono text-[11px] text-slate-600 tabular-nums whitespace-nowrap">
                                      {row.timeTz}
                                    </td>
                                    <td className="min-w-[160px] max-w-[210px] px-3.5 py-3 align-top font-medium text-slate-900">
                                      {row.routeLocation}
                                    </td>
                                    <td className="min-w-[150px] max-w-[190px] px-3.5 py-3 align-top text-slate-700">
                                      {row.providerCarrier}
                                    </td>
                                    <td className="px-3.5 py-3 align-top font-mono text-[11px] font-medium text-slate-800 whitespace-nowrap">
                                      {row.confirmationNumber}
                                    </td>
                                    <td className="px-3.5 py-3 align-top text-right font-mono text-[11px] font-semibold text-slate-900 tabular-nums whitespace-nowrap">
                                      {row.costFormatted}
                                    </td>
                                    <td
                                      className="px-3.5 py-3 align-top whitespace-nowrap"
                                      onClick={(e) => e.stopPropagation()}
                                    >
                                      {row.source === 'gmail' ? (
                                        <span className="inline-flex items-center gap-1 text-[11px] font-medium text-slate-700">
                                          {row.status === 'Urgent Change' ? (
                                            <AlertTriangle className="h-3.5 w-3.5 text-red-700 shrink-0" />
                                          ) : row.status === 'Pending' ? (
                                            <Clock className="h-3.5 w-3.5 text-amber-700 shrink-0" />
                                          ) : (
                                            <CheckCircle2 className="h-3.5 w-3.5 text-emerald-700 shrink-0" />
                                          )}
                                          {row.status}
                                        </span>
                                      ) : (
                                        <div className="inline-flex items-center gap-1">
                                          {row.status === 'Urgent Change' ? (
                                            <AlertTriangle className="h-3.5 w-3.5 text-red-700 shrink-0" />
                                          ) : row.status === 'Pending' ? (
                                            <Clock className="h-3.5 w-3.5 text-amber-700 shrink-0" />
                                          ) : (
                                            <CheckCircle2 className="h-3.5 w-3.5 text-emerald-700 shrink-0" />
                                          )}
                                          <select
                                            aria-label={`Status for ${row.providerCarrier}`}
                                            value={row.status}
                                            disabled={busyAction}
                                            onChange={(e) =>
                                              requestStatusChange(row, e.target.value as BookingStatus)
                                            }
                                            className={`rounded border px-2 py-1 text-[11px] font-medium focus:border-[#1B365D] focus:outline-none ${
                                              row.status === 'Urgent Change'
                                                ? 'border-red-200 bg-red-50 text-red-900'
                                                : row.status === 'Pending'
                                                  ? 'border-amber-200 bg-amber-50 text-amber-900'
                                                  : 'border-emerald-200 bg-emerald-50 text-emerald-900'
                                            }`}
                                          >
                                            {STATUS_OPTIONS.map((opt) => (
                                              <option key={opt} value={opt}>
                                                {opt}
                                              </option>
                                            ))}
                                          </select>
                                        </div>
                                      )}
                                    </td>
                                    <td className="min-w-[200px] max-w-[270px] px-3.5 py-3 align-top text-slate-600 leading-relaxed">
                                      <div className="line-clamp-2">{row.actionNotes}</div>
                                      {row.draftId && (
                                        <div className="mt-1 text-[11px] font-medium text-blue-800">
                                          Draft ready
                                        </div>
                                      )}
                                    </td>
                                    <td
                                      className="px-3.5 py-3 align-top text-right whitespace-nowrap"
                                      onClick={(e) => e.stopPropagation()}
                                    >
                                      {row.threadUrl.startsWith('https://') ? (
                                        <a
                                          href={row.threadUrl}
                                          target="_blank"
                                          rel="noopener noreferrer"
                                          className="inline-flex items-center gap-1 font-medium text-[#1B365D] hover:underline"
                                        >
                                          Open
                                          <ArrowUpRight className="h-3 w-3" />
                                        </a>
                                      ) : (
                                        <span className="text-slate-400">—</span>
                                      )}
                                    </td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              ) : (
                <div className="overflow-hidden rounded-lg border border-slate-200 bg-white">
                  <div className="overflow-x-auto">
                    <table className="w-full border-collapse text-left text-xs">
                      <thead>
                        <tr className="border-b border-slate-200 bg-[#1B365D] text-white">
                          <th className="px-3.5 py-3 font-semibold whitespace-nowrap">Trip ID</th>
                          <th className="px-3.5 py-3 font-semibold whitespace-nowrap">Category</th>
                          <th className="px-3.5 py-3 font-semibold whitespace-nowrap">Date</th>
                          <th className="px-3.5 py-3 font-semibold whitespace-nowrap">Time</th>
                          <th className="px-3.5 py-3 font-semibold">Route / Location</th>
                          <th className="px-3.5 py-3 font-semibold">Provider</th>
                          <th className="px-3.5 py-3 font-semibold whitespace-nowrap">Ref #</th>
                          <th className="px-3.5 py-3 font-semibold text-right whitespace-nowrap">Cost</th>
                          <th className="px-3.5 py-3 font-semibold whitespace-nowrap">Status</th>
                          <th className="px-3.5 py-3 font-semibold">Notes</th>
                          <th className="px-3.5 py-3 font-semibold text-right whitespace-nowrap">Email</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {filteredAndSortedRows.map((row) => (
                          <tr
                            key={`${row.source || 'sheet'}-${row.rowNumber}-${row.tripId}-${row.confirmationNumber}`}
                            onClick={() => setSelectedRow(row)}
                            className="cursor-pointer transition-colors hover:bg-slate-50"
                          >
                            <td className="px-3.5 py-3 align-top font-mono font-semibold text-[#1B365D] whitespace-nowrap">
                              <div>{row.tripId}</div>
                              {row.source === 'gmail' && (
                                <div className="mt-0.5 font-sans text-[10px] font-medium text-slate-500">
                                  Unsynced
                                </div>
                              )}
                            </td>
                            <td className="px-3.5 py-3 align-top whitespace-nowrap">
                              <span className="inline-flex items-center gap-1.5 font-medium text-slate-800">
                                <CategoryIcon category={row.category} />
                                {row.category}
                              </span>
                            </td>
                            <td className="px-3.5 py-3 align-top font-mono text-[11px] text-slate-700 tabular-nums whitespace-nowrap">
                              {row.date}
                            </td>
                            <td className="px-3.5 py-3 align-top font-mono text-[11px] text-slate-600 tabular-nums whitespace-nowrap">
                              {row.timeTz}
                            </td>
                            <td className="min-w-[160px] max-w-[210px] px-3.5 py-3 align-top font-medium text-slate-900">
                              {row.routeLocation}
                            </td>
                            <td className="min-w-[150px] max-w-[190px] px-3.5 py-3 align-top text-slate-700">
                              {row.providerCarrier}
                            </td>
                            <td className="px-3.5 py-3 align-top font-mono text-[11px] font-medium text-slate-800 whitespace-nowrap">
                              {row.confirmationNumber}
                            </td>
                            <td className="px-3.5 py-3 align-top text-right font-mono text-[11px] font-semibold text-slate-900 tabular-nums whitespace-nowrap">
                              {row.costFormatted}
                            </td>
                            <td
                              className="px-3.5 py-3 align-top whitespace-nowrap"
                              onClick={(e) => e.stopPropagation()}
                            >
                              {row.source === 'gmail' ? (
                                <span className="inline-flex items-center gap-1 text-[11px] font-medium text-slate-700">
                                  {row.status === 'Urgent Change' ? (
                                    <AlertTriangle className="h-3.5 w-3.5 text-red-700 shrink-0" />
                                  ) : row.status === 'Pending' ? (
                                    <Clock className="h-3.5 w-3.5 text-amber-700 shrink-0" />
                                  ) : (
                                    <CheckCircle2 className="h-3.5 w-3.5 text-emerald-700 shrink-0" />
                                  )}
                                  {row.status}
                                </span>
                              ) : (
                                <div className="inline-flex items-center gap-1">
                                  {row.status === 'Urgent Change' ? (
                                    <AlertTriangle className="h-3.5 w-3.5 text-red-700 shrink-0" />
                                  ) : row.status === 'Pending' ? (
                                    <Clock className="h-3.5 w-3.5 text-amber-700 shrink-0" />
                                  ) : (
                                    <CheckCircle2 className="h-3.5 w-3.5 text-emerald-700 shrink-0" />
                                  )}
                                  <select
                                    aria-label={`Status for ${row.providerCarrier}`}
                                    value={row.status}
                                    disabled={busyAction}
                                    onChange={(e) =>
                                      requestStatusChange(row, e.target.value as BookingStatus)
                                    }
                                    className={`rounded border px-2 py-1 text-[11px] font-medium focus:border-[#1B365D] focus:outline-none ${
                                      row.status === 'Urgent Change'
                                        ? 'border-red-200 bg-red-50 text-red-900'
                                        : row.status === 'Pending'
                                          ? 'border-amber-200 bg-amber-50 text-amber-900'
                                          : 'border-emerald-200 bg-emerald-50 text-emerald-900'
                                    }`}
                                  >
                                    {STATUS_OPTIONS.map((opt) => (
                                      <option key={opt} value={opt}>
                                        {opt}
                                      </option>
                                    ))}
                                  </select>
                                </div>
                              )}
                            </td>
                            <td className="min-w-[200px] max-w-[270px] px-3.5 py-3 align-top text-slate-600 leading-relaxed">
                              <div className="line-clamp-2">{row.actionNotes}</div>
                              {row.draftId && (
                                <div className="mt-1 text-[11px] font-medium text-blue-800">
                                  Draft ready
                                </div>
                              )}
                            </td>
                            <td
                              className="px-3.5 py-3 align-top text-right whitespace-nowrap"
                              onClick={(e) => e.stopPropagation()}
                            >
                              {row.threadUrl.startsWith('https://') ? (
                                <a
                                  href={row.threadUrl}
                                  target="_blank"
                                  rel="noopener noreferrer"
                                  className="inline-flex items-center gap-1 font-medium text-[#1B365D] hover:underline"
                                >
                                  Open
                                  <ArrowUpRight className="h-3 w-3" />
                                </a>
                              ) : (
                                <span className="text-slate-400">—</span>
                              )}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </section>
          )}

          {/* VIEW 2: INTAKE QUEUE */}
          {activeView === 'queue' && (
            <section className="mt-6 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-4 rounded-lg border border-slate-200 bg-white px-5 py-4">
                <div>
                  <h2 className="font-display text-sm font-semibold text-slate-900">
                    Gmail Intake Queue (<span className="font-mono">{settings.inputLabel}</span>)
                  </h2>
                  <p className="mt-0.5 text-xs text-slate-500">
                    Unprocessed threads with PDFs, image screenshots, and .ics calendar invites
                    waiting for Gemini extraction
                  </p>
                </div>
                <div className="flex items-center gap-2.5">
                  <button
                    type="button"
                    onClick={() => setSampleModalOpen(true)}
                    disabled={busyAction}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
                  >
                    <Send className="h-3.5 w-3.5" />
                    Send Sample Email + PDF
                  </button>
                  <button
                    type="button"
                    onClick={requestRunTriage}
                    disabled={busyAction || queue.length === 0}
                    className="inline-flex items-center gap-1.5 rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white hover:bg-[#142947] disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    <Play className="h-3.5 w-3.5" />
                    Triage {queue.length} Queued
                  </button>
                </div>
              </div>

              {queue.length === 0 ? (
                <div className="rounded-lg border border-slate-200 bg-white px-8 py-14 text-center">
                  <Mail className="mx-auto h-9 w-9 text-slate-400" />
                  <h3 className="mt-4 font-display text-base font-semibold text-slate-900">
                    No unprocessed threads in {settings.inputLabel}
                  </h3>
                  <p className="mx-auto mt-2 max-w-md text-sm text-slate-600">
                    Label any email thread with{' '}
                    <span className="font-mono text-xs">{settings.inputLabel}</span> in Gmail, or
                    send yourself the realistic British Airways test receipt to verify the full
                    pipeline.
                  </p>
                  <button
                    type="button"
                    onClick={() => setSampleModalOpen(true)}
                    className="mt-6 rounded-md bg-[#1B365D] px-4 py-2 text-xs font-semibold text-white hover:bg-[#142947]"
                  >
                    Send Sample Test Email + Flight PDF
                  </button>
                </div>
              ) : (
                <div className="divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white">
                  {queue.map((item) => (
                    <div key={item.threadId} className="px-6 py-4">
                      <div className="flex flex-wrap items-start justify-between gap-2">
                        <div>
                          <div className="text-sm font-semibold text-slate-900">{item.subject}</div>
                          <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-slate-500">
                            <span>{item.from}</span>
                            {item.date && (
                              <>
                                <span aria-hidden="true">·</span>
                                <span className="font-mono text-[11px]">{item.date}</span>
                              </>
                            )}
                          </div>
                        </div>
                        <a
                          href={`https://mail.google.com/mail/u/0/#inbox/${item.threadId}`}
                          target="_blank"
                          rel="noopener noreferrer"
                          className="inline-flex items-center gap-1 text-xs font-medium text-[#1B365D] hover:underline whitespace-nowrap shrink-0"
                        >
                          Open Thread
                          <ArrowUpRight className="h-3.5 w-3.5" />
                        </a>
                      </div>
                      <p className="mt-2 text-xs leading-relaxed text-slate-600">{item.snippet}</p>
                      {item.attachments.length > 0 && (
                        <div className="mt-2.5 flex flex-wrap items-center gap-3 text-xs text-slate-700">
                          {item.attachments.map((att, idx) => (
                            <span key={idx} className="inline-flex items-center gap-1.5 font-mono">
                              <AttachmentIcon kind={att.kind} />
                              <span>{att.filename}</span>
                              <span className="text-slate-400">({att.kind})</span>
                            </span>
                          ))}
                        </div>
                      )}
                    </div>
                  ))}
                </div>
              )}
            </section>
          )}

          {/* VIEW 3: INSTRUCTIONS */}
          {activeView === 'instructions' && (
            <InstructionsTab
              spreadsheetId={spreadsheetId}
              sheetTitle={sheetMeta?.spreadsheetTitle || 'Executive Travel & Logistics Hub'}
              rowsCount={rows.length}
              queuedCount={queue.length}
              autoTriageEnabled={autoTriageEnabled}
              settings={settings}
              onNavigate={setActiveView}
              onOpenSampleModal={() => setSampleModalOpen(true)}
              onRunTriage={requestRunTriage}
            />
          )}

          {/* VIEW 4: SETTINGS */}
          {activeView === 'settings' && (
            <SettingsTab
              spreadsheetId={spreadsheetId}
              sheetMeta={sheetMeta}
              sheetInput={sheetInput}
              onChangeSheetInput={setSheetInput}
              seedTemplateRows={seedTemplateRows}
              onChangeSeedTemplateRows={setSeedTemplateRows}
              settings={settings}
              onSaveSettings={handleSaveSettings}
              onRequestSetupEnvironment={requestSetupEnvironment}
              onRequestClearConnection={requestClearConnection}
              autoTriageEnabled={autoTriageEnabled}
              countdownSec={countdownSec}
              onToggleAutoTriage={handleToggleAutoTriage}
              busyAction={busyAction}
              appsScriptPreview={appsScriptPreview}
              copiedScript={copiedScript}
              showScriptCode={showScriptCode}
              onToggleShowScript={() => setShowScriptCode((prev) => !prev)}
              onCopyAppsScript={() => void handleCopyAppsScript()}
            />
          )}
        </main>
      </div>

      <SampleEmailModal
        open={sampleModalOpen}
        userEmail={user?.email || 'your Gmail address'}
        inputLabel={settings.inputLabel}
        busy={busyAction}
        onClose={() => setSampleModalOpen(false)}
        onSend={handleSendSampleEmail}
      />

      <RowDetailDrawer
        row={selectedRow}
        siblingRows={selectedSiblingRows}
        inputLabel={settings.inputLabel}
        busy={busyAction}
        onClose={() => setSelectedRow(null)}
        onRequestStatusChange={requestStatusChange}
        onRequestSaveDraft={requestSaveDraft}
        onRequestSendDraft={requestSendDraft}
        onRequestSyncThread={(threadId) => requestSyncGmailToWorkspace([threadId])}
      />

      <ConfirmActionModal
        config={confirmConfig}
        busy={busyAction}
        onClose={() => setConfirmConfig(null)}
      />
    </div>
  );
}

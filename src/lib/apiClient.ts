import { clearAccessToken, getAccessToken } from './firebaseAuth';
import type {
  AutoCategorizeResult,
  BookingStatus,
  HubRow,
  IntakeScope,
  QueuedEmail,
  TriageRunResult,
  WorkspaceSetupResult,
} from '../types/logistics';

export class AuthExpiredError extends Error {
  constructor(message = 'Your Google Workspace session expired. Please sign in again.') {
    super(message);
    this.name = 'AuthExpiredError';
  }
}

async function apiFetch<T>(path: string, init?: RequestInit): Promise<T> {
  const token = getAccessToken();
  if (!token) {
    throw new AuthExpiredError('Sign in with Google Workspace to continue.');
  }

  const res = await fetch(path, {
    ...init,
    credentials: 'include',
    headers: {
      'X-Workspace-Access-Token': token,
      ...(init?.body ? { 'Content-Type': 'application/json' } : {}),
      ...(init?.headers ?? {}),
    },
  });

  if (res.status === 401) {
    clearAccessToken();
    throw new AuthExpiredError();
  }

  const rawText = await res.text().catch(() => '');
  let data: { error?: string } & Partial<T> = {};
  let parsedJson = false;
  if (rawText) {
    try {
      data = JSON.parse(rawText) as { error?: string } & Partial<T>;
      parsedJson = true;
    } catch {
      // Non-JSON upstream proxy/HTML error response
    }
  }

  if (!res.ok) {
    if (res.status === 403 && !data.error) {
      throw new Error(
        `Session or proxy blocked ${path} (403 Forbidden). Refresh the page (or open the app in a new tab using the same signed-in Google account) and sign in again.`
      );
    }
    const fallbackSnippet =
      !data.error && rawText
        ? rawText.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 180)
        : '';
    throw new Error(
      data.error ||
        (fallbackSnippet
          ? `Request failed (${res.status}): ${fallbackSnippet}`
          : `Request failed (${res.status})`)
    );
  }

  if (rawText && !parsedJson) {
    throw new Error(
      'Your preview session needs to be refreshed. Please reload the page and sign in again.'
    );
  }
  return data as T;
}

export function extractSpreadsheetId(input: string): string | null {
  const trimmed = input.trim();
  if (!trimmed) return null;
  const urlMatch = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (urlMatch) return urlMatch[1];
  if (/^[a-zA-Z0-9_-]{12,120}$/.test(trimmed)) return trimmed;
  return null;
}

export function extractSpreadsheetGid(input: string): number | undefined {
  const trimmed = input.trim();
  if (!trimmed) return undefined;
  const gidMatch = trimmed.match(/[?#&]gid=(\d+)/);
  if (!gidMatch) return undefined;
  const parsed = Number.parseInt(gidMatch[1], 10);
  return Number.isSafeInteger(parsed) && parsed >= 0 ? parsed : undefined;
}

export const workspaceApi = {
  getProfile: () => apiFetch<{ emailAddress: string }>('/api/workspace/profile'),

  setupEnvironment: (options?: {
    spreadsheetId?: string;
    sheetGid?: number;
    seedTemplate?: boolean;
    inputLabel?: string;
    processedLabel?: string;
    sheetName?: string;
  }) =>
    apiFetch<WorkspaceSetupResult>('/api/workspace/setup', {
      method: 'POST',
      body: JSON.stringify({
        spreadsheetId: options?.spreadsheetId || undefined,
        sheetGid: typeof options?.sheetGid === 'number' ? options.sheetGid : undefined,
        seedTemplate: options?.seedTemplate === true,
        inputLabel: options?.inputLabel || undefined,
        processedLabel: options?.processedLabel || undefined,
        sheetName: options?.sheetName || undefined,
      }),
    }),

  sendSampleEmail: (payload: {
    subject?: string;
    body?: string;
    autoLabel?: boolean;
    inputLabel?: string;
  }) =>
    apiFetch<{ messageId: string; threadId: string; recipient: string; labeled: boolean }>(
      '/api/gmail/send-sample',
      {
        method: 'POST',
        body: JSON.stringify(payload),
      }
    ),

  getQueue: (options?: {
    inputLabel?: string;
    processedLabel?: string;
    intakeScope?: IntakeScope;
    executiveEmails?: string;
  }) => {
    const params = new URLSearchParams();
    if (options?.inputLabel) params.set('inputLabel', options.inputLabel);
    if (options?.processedLabel) params.set('processedLabel', options.processedLabel);
    if (options?.intakeScope) params.set('intakeScope', options.intakeScope);
    if (options?.executiveEmails) params.set('executiveEmails', options.executiveEmails);
    const qs = params.toString();
    return apiFetch<{ queue: QueuedEmail[] }>(`/api/gmail/queue${qs ? `?${qs}` : ''}`);
  },

  autoCategorizeGmail: (options?: {
    inputLabel?: string;
    processedLabel?: string;
    intakeScope?: IntakeScope;
    executiveEmails?: string;
    skipThreadIds?: string[];
    existingTripsContext?: string;
    startTripNum?: number;
  }) =>
    apiFetch<AutoCategorizeResult>('/api/gmail/auto-categorize', {
      method: 'POST',
      body: JSON.stringify({
        inputLabel: options?.inputLabel || undefined,
        processedLabel: options?.processedLabel || undefined,
        intakeScope: options?.intakeScope || undefined,
        executiveEmails: options?.executiveEmails || undefined,
        skipThreadIds: options?.skipThreadIds ?? [],
        existingTripsContext: options?.existingTripsContext || undefined,
        startTripNum: options?.startTripNum ?? 101,
      }),
    }),

  runTriage: (
    spreadsheetId: string,
    options?: {
      inputLabel?: string;
      processedLabel?: string;
      sheetName?: string;
      intakeScope?: IntakeScope;
      executiveEmails?: string;
      autoMoveFromInbox?: boolean;
      threadIds?: string[];
    }
  ) =>
    apiFetch<TriageRunResult>('/api/triage/run', {
      method: 'POST',
      body: JSON.stringify({
        spreadsheetId,
        inputLabel: options?.inputLabel || undefined,
        processedLabel: options?.processedLabel || undefined,
        sheetName: options?.sheetName || undefined,
        intakeScope: options?.intakeScope || undefined,
        executiveEmails: options?.executiveEmails || undefined,
        autoMoveFromInbox: options?.autoMoveFromInbox === true,
        threadIds: options?.threadIds && options.threadIds.length > 0 ? options.threadIds : undefined,
      }),
    }),

  getRows: (spreadsheetId: string, options?: { sheetName?: string }) => {
    const params = new URLSearchParams();
    if (options?.sheetName) params.set('sheetName', options.sheetName);
    const qs = params.toString();
    return apiFetch<{ rows: HubRow[] }>(
      `/api/sheets/${encodeURIComponent(spreadsheetId)}/rows${qs ? `?${qs}` : ''}`
    );
  },

  updateStatus: (
    spreadsheetId: string,
    rowNumber: number,
    status: BookingStatus,
    options?: { sheetName?: string }
  ) =>
    apiFetch<{ ok: boolean; rowNumber: number; status: BookingStatus }>(
      `/api/sheets/${encodeURIComponent(spreadsheetId)}/rows/${rowNumber}/status`,
      {
        method: 'POST',
        body: JSON.stringify({
          status,
          sheetName: options?.sheetName || undefined,
        }),
      }
    ),

  saveDraft: (params: {
    draftId: string;
    threadId: string;
    to: string;
    subject: string;
    body: string;
  }) =>
    apiFetch<{ id: string }>(`/api/gmail/drafts/${encodeURIComponent(params.draftId)}/update`, {
      method: 'POST',
      body: JSON.stringify(params),
    }),

  sendDraftAndApprove: (params: {
    draftId: string;
    spreadsheetId: string;
    rowNumbers: number[];
    sheetName?: string;
    threadId?: string | null;
    to?: string | null;
    subject?: string | null;
    editedBody?: string | null;
  }) =>
    apiFetch<{ messageId: string; updatedRows: number[] }>(
      `/api/gmail/drafts/${encodeURIComponent(params.draftId)}/send`,
      {
        method: 'POST',
        body: JSON.stringify(params),
      }
    ),
};

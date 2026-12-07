export type BookingCategory = 'Flight' | 'Hotel' | 'Ground' | 'Meeting';

export type BookingStatus = 'Confirmed' | 'Pending' | 'Urgent Change';

export type AttachmentKind = 'pdf' | 'image' | 'calendar';

export const CATEGORY_OPTIONS: BookingCategory[] = ['Flight', 'Hotel', 'Ground', 'Meeting'];

export const STATUS_OPTIONS: BookingStatus[] = ['Confirmed', 'Pending', 'Urgent Change'];

export type SortOrder = 'chronological' | 'tripId' | 'sheetOrder';

export type PollingIntervalSeconds = 30 | 60 | 120 | 300;

export type IntakeScope = 'labelAndInbox' | 'labelOnly';

export interface WorkspaceSettings {
  inputLabel: string;
  processedLabel: string;
  sheetName: string;
  pollingSeconds: PollingIntervalSeconds;
  defaultSortOrder: SortOrder;
  intakeScope: IntakeScope;
  executiveEmails: string;
  autoMoveFromInbox: boolean;
}

export const DEFAULT_WORKSPACE_SETTINGS: WorkspaceSettings = {
  inputLabel: 'Exec-Brain-Dump',
  processedLabel: 'Exec-Processed',
  sheetName: 'Hub',
  pollingSeconds: 60,
  defaultSortOrder: 'chronological',
  intakeScope: 'labelAndInbox',
  executiveEmails: '',
  autoMoveFromInbox: true,
};

export interface HubRow {
  rowNumber: number;
  source?: 'sheet' | 'gmail';
  tripId: string;
  category: BookingCategory;
  date: string;
  timeTz: string;
  routeLocation: string;
  providerCarrier: string;
  confirmationNumber: string;
  cost: number;
  costFormatted: string;
  status: BookingStatus;
  actionNotes: string;
  threadUrl: string;
  threadId: string | null;
  draftId: string | null;
  draftBody: string | null;
  draftTo: string | null;
  draftSubject: string | null;
  suggestedReply?: string | null;
  emailSubject?: string | null;
  emailFrom?: string | null;
}

export interface AutoCategorizeResult {
  rows: HubRow[];
  scannedThreads: number;
  matchedThreads: number;
  skippedThreadIds: string[];
  errors: string[];
}

export interface QueuedAttachment {
  filename: string;
  size: number;
  kind: AttachmentKind;
}

export interface QueuedEmail {
  threadId: string;
  messageId: string;
  from: string;
  subject: string;
  snippet: string;
  date: string;
  attachments: QueuedAttachment[];
}

export interface WorkspaceSetupResult {
  spreadsheetId: string;
  spreadsheetUrl: string;
  spreadsheetTitle: string;
  sheetName: string;
  inputLabel: string;
  processedLabel: string;
}

export interface TriageRunResult {
  processedCount: number;
  bookingsAdded: number;
  items: {
    threadId: string;
    tripId: string;
    subject: string;
    bookingsCount: number;
    draftId: string | null;
  }[];
  errors: string[];
}

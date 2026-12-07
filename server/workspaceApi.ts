import { analyzeExecutiveEmailWithGemini } from './geminiTriage.ts';
import { generateSampleFlightReceiptPdf } from './pdfReceipt.ts';
import {
  CATEGORY_OPTIONS,
  STATUS_OPTIONS,
  type AttachmentKind,
  type AutoCategorizeResult,
  type BookingCategory,
  type BookingStatus,
  type HubRow,
  type IntakeScope,
  type QueuedEmail,
  type TriageRunResult,
  type WorkspaceSetupResult,
} from '../src/types/logistics.ts';

export const INPUT_LABEL = 'Exec-Brain-Dump';
export const PROCESSED_LABEL = 'Exec-Processed';
export const SHEET_NAME = 'Hub';

const GMAIL_LABEL_PATTERN = /^[a-zA-Z0-9 _./-]{1,64}$/;
const SHEET_TAB_PATTERN = /^[^[\]*?:/\\'\r\n]{1,50}$/;

function createValidationError(message: string): Error & { status: number } {
  const err = new Error(message) as Error & { status: number };
  err.status = 400;
  return err;
}

export function normalizeLabelName(raw: unknown, fallback: string): string {
  if (typeof raw !== 'string') return fallback;
  const trimmed = raw.trim();
  if (!trimmed) return fallback;
  if (!GMAIL_LABEL_PATTERN.test(trimmed)) {
    throw createValidationError(
      'Invalid Gmail label name. Use 1-64 letters, numbers, spaces, hyphens, underscores, slashes, or dots.'
    );
  }
  return trimmed;
}

export function normalizeSheetTabName(raw: unknown, fallback: string): string {
  if (typeof raw !== 'string') return fallback;
  const trimmed = raw.trim();
  if (!trimmed) return fallback;
  if (!SHEET_TAB_PATTERN.test(trimmed)) {
    throw createValidationError(
      'Invalid Google Sheet tab name. Avoid brackets, quotes, colons, slashes, asterisks, or question marks.'
    );
  }
  return trimmed;
}

function formatA1SheetRange(sheetTitle: string, cellRange: string): string {
  return `'${sheetTitle.replace(/'/g, "''")}'!${cellRange}`;
}

const GMAIL_BASE = 'https://gmail.googleapis.com/gmail/v1/users/me';
const SHEETS_BASE = 'https://sheets.googleapis.com/v4/spreadsheets';

// Exact main table headers in B9:K9 matching the user's Excel template
const TABLE_HEADERS = [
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
];

// Initial 10 rows from the user's template (B10:K19)
const TEMPLATE_SEED_ROWS: (string | number)[][] = [
  ['TRP-101', 'Flight', '2026-12-10', '08:30 EST - 11:45 PST', 'JFK to SFO', 'United Flight 310', 'UA8492K', 685.0, 'Confirmed', 'Seat 2A; TSA PreCheck active'],
  ['TRP-101', 'Ground', '2026-12-10', '12:15 PST', 'SFO Airport to St. Regis SF', 'Blacklane Executive', 'BL-90214', 115.0, 'Confirmed', 'Chauffeur meets at Baggage Claim'],
  ['TRP-101', 'Hotel', '2026-12-10', '15:00 PST (2 Nights)', 'St. Regis San Francisco', 'Marriott Bonvoy', 'MB-773104', 1180.0, 'Confirmed', 'High floor, away from elevator'],
  ['TRP-101', 'Meeting', '2026-12-10', '17:00 PST - 18:30 PST', 'Ferry Building / Michael, Acme Corp', 'External VIP Dinner', 'RES-4410', 240.0, 'Confirmed', 'Reservation under Exec Name; deck sent'],
  ['TRP-101', 'Meeting', '2026-12-11', '09:30 PST - 11:00 PST', 'Sand Hill Rd / Elena, Horizon VC', 'Investor Pitch', 'CAL-8821', 0.0, 'Urgent Change', 'Client requested 10:00 PST shift; awaiting reply'],
  ['TRP-101', 'Flight', '2026-12-12', '13:00 PST - 21:25 EST', 'SFO to JFK', 'Delta Flight 412', 'DL5519M', 710.0, 'Pending', 'Upgrading to Delta One with miles'],
  ['TRP-102', 'Flight', '2026-12-15', '19:00 EST - 07:10 GMT (+1)', 'JFK to LHR', 'British Airways BA174', 'BA9920X', 3450.0, 'Confirmed', 'Club World; vegetarian meal confirmed'],
  ['TRP-102', 'Ground', '2026-12-16', '07:45 GMT', "LHR Terminal 5 to Claridge's", 'Addison Lee Chauffeur', 'AL-33812', 145.0, 'Pending', 'Flight tracking enabled for arrival'],
  ['TRP-102', 'Hotel', '2026-12-16', '14:00 GMT (3 Nights)', "Claridge's Mayfair, London", 'Direct Corporate', 'CL-61092', 2640.0, 'Urgent Change', 'Extend checkout to 16:00 GMT on Dec 19'],
  ['TRP-102', 'Meeting', '2026-12-17', '14:00 GMT - 15:30 GMT', 'Canary Wharf / David, Apex Ltd', 'Q4 Strategy Review', 'CAL-9104', 0.0, 'Confirmed', 'Boardroom B; security pass pre-registered'],
];

const COLUMN_WIDTHS: { colIndex: number; width: number }[] = [
  { colIndex: 0, width: 28 },   // A spacer
  { colIndex: 1, width: 92 },   // B Trip ID
  { colIndex: 2, width: 96 },   // C Category
  { colIndex: 3, width: 108 },  // D Date
  { colIndex: 4, width: 190 },  // E Time & TZ
  { colIndex: 5, width: 230 },  // F Route / Location
  { colIndex: 6, width: 185 },  // G Provider / Carrier
  { colIndex: 7, width: 125 },  // H Confirmation #
  { colIndex: 8, width: 98 },   // I Cost
  { colIndex: 9, width: 125 },  // J Status
  { colIndex: 10, width: 280 }, // K Action / Notes
  { colIndex: 11, width: 28 },  // L spacer
  { colIndex: 12, width: 125 }, // M KPI / Category
  { colIndex: 13, width: 135 }, // N KPI / Total Spend
  { colIndex: 14, width: 120 }, // O KPI / Bookings
  { colIndex: 15, width: 135 }, // P KPI Total Spend
  { colIndex: 16, width: 115 }, // Q Gmail Thread
];

function sanitizeHeaderValue(value: string): string {
  return value.replace(/[\r\n]+/g, ' ').trim();
}

function toBase64Url(input: Buffer | string): string {
  const buf = typeof input === 'string' ? Buffer.from(input, 'utf8') : input;
  return buf.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

function base64UrlToStandardBase64(data: string): string {
  const b64 = data.replace(/-/g, '+').replace(/_/g, '/');
  const pad = b64.length % 4;
  return pad === 0 ? b64 : b64 + '='.repeat(4 - pad);
}

function decodeBase64UrlUtf8(data: string): string {
  return Buffer.from(base64UrlToStandardBase64(data), 'base64').toString('utf8');
}

function parseCost(raw: unknown): number {
  if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  const cleaned = String(raw ?? '').replace(/[^0-9.-]/g, '');
  const n = Number.parseFloat(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function formatUsd(amount: number): string {
  return new Intl.NumberFormat('en-US', {
    style: 'currency',
    currency: 'USD',
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(amount);
}

async function googleFetch<T>(url: string, accessToken: string, init?: RequestInit): Promise<T> {
  const res = await fetch(url, {
    ...init,
    headers: {
      Authorization: `Bearer ${accessToken}`,
      ...(init?.body ? { 'Content-Type': 'application/json' } : {}),
      ...(init?.headers ?? {}),
    },
  });

  if (!res.ok) {
    const errText = await res.text().catch(() => '');
    let message = `Google API error (${res.status})`;
    try {
      const parsed = JSON.parse(errText);
      if (parsed?.error?.message) {
        message = parsed.error.message;
      }
    } catch {
      if (errText) message = `${message}: ${errText.slice(0, 200)}`;
    }
    if (res.status === 403 && /insufficient/i.test(message)) {
      message = `${message} Please sign out, click "Sign in with Google", and check both Gmail and Google Sheets permissions.`;
    }
    const err = new Error(message) as Error & { status?: number };
    err.status = res.status;
    throw err;
  }

  if (res.status === 204) {
    return {} as T;
  }
  return (await res.json()) as T;
}

export async function getGmailProfile(accessToken: string): Promise<{ emailAddress: string }> {
  return googleFetch<{ emailAddress: string }>(`${GMAIL_BASE}/profile`, accessToken);
}

interface GmailLabel {
  id: string;
  name: string;
}

export async function ensureGmailLabels(
  accessToken: string,
  inputLabelName: string = INPUT_LABEL,
  processedLabelName: string = PROCESSED_LABEL
): Promise<{
  inputLabelId: string;
  processedLabelId: string;
  inputLabel: string;
  processedLabel: string;
}> {
  const inputLabel = normalizeLabelName(inputLabelName, INPUT_LABEL);
  const processedLabel = normalizeLabelName(processedLabelName, PROCESSED_LABEL);

  const list = await googleFetch<{ labels?: GmailLabel[] }>(`${GMAIL_BASE}/labels`, accessToken);
  const existing = list.labels ?? [];

  const findOrCreate = async (labelName: string): Promise<string> => {
    const found = existing.find((l) => l.name.toLowerCase() === labelName.toLowerCase());
    if (found) return found.id;

    const created = await googleFetch<GmailLabel>(`${GMAIL_BASE}/labels`, accessToken, {
      method: 'POST',
      body: JSON.stringify({
        name: labelName,
        labelListVisibility: 'labelShow',
        messageListVisibility: 'show',
      }),
    });
    return created.id;
  };

  const [inputLabelId, processedLabelId] = await Promise.all([
    findOrCreate(inputLabel),
    findOrCreate(processedLabel),
  ]);

  return { inputLabelId, processedLabelId, inputLabel, processedLabel };
}

interface SpreadsheetMeta {
  spreadsheetId: string;
  spreadsheetUrl: string;
  properties: { title: string };
  sheets: {
    properties: { sheetId: number; title: string };
    conditionalFormats?: unknown[];
  }[];
}

async function resolveTargetSheet(
  accessToken: string,
  spreadsheetId: string,
  preferredTabName?: string
): Promise<{
  meta: SpreadsheetMeta;
  sheet: SpreadsheetMeta['sheets'][number];
}> {
  const meta = await googleFetch<SpreadsheetMeta>(
    `${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}?fields=spreadsheetId,spreadsheetUrl,properties.title,sheets(properties(sheetId,title),conditionalFormats)`,
    accessToken
  );

  const preferred = preferredTabName ? normalizeSheetTabName(preferredTabName, SHEET_NAME) : null;
  const sheet =
    (preferred ? meta.sheets.find((s) => s.properties.title === preferred) : undefined) ||
    meta.sheets.find((s) => s.properties.title === SHEET_NAME) ||
    meta.sheets[0];

  if (!sheet) {
    const err = new Error('Target spreadsheet does not contain any worksheet tabs.') as Error & {
      status?: number;
    };
    err.status = 404;
    throw err;
  }

  return { meta, sheet };
}

export async function setupHubWorkspace(
  accessToken: string,
  options?: {
    existingSpreadsheetId?: string;
    sheetGid?: number;
    seedTemplate?: boolean;
    inputLabel?: string;
    processedLabel?: string;
    sheetName?: string;
  }
): Promise<WorkspaceSetupResult> {
  const inputLabel = normalizeLabelName(options?.inputLabel, INPUT_LABEL);
  const processedLabel = normalizeLabelName(options?.processedLabel, PROCESSED_LABEL);
  const targetSheetName = normalizeSheetTabName(options?.sheetName, SHEET_NAME);

  await ensureGmailLabels(accessToken, inputLabel, processedLabel);

  let spreadsheetId = options?.existingSpreadsheetId?.trim();
  let meta: SpreadsheetMeta;
  let isNewSpreadsheet = false;

  if (spreadsheetId) {
    meta = await googleFetch<SpreadsheetMeta>(
      `${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}?fields=spreadsheetId,spreadsheetUrl,properties.title,sheets(properties(sheetId,title),conditionalFormats)`,
      accessToken
    );
  } else {
    isNewSpreadsheet = true;
    meta = await googleFetch<SpreadsheetMeta>(SHEETS_BASE, accessToken, {
      method: 'POST',
      body: JSON.stringify({
        properties: { title: 'Executive Travel & Logistics Hub' },
        sheets: [{ properties: { title: targetSheetName } }],
      }),
    });
    spreadsheetId = meta.spreadsheetId;
  }

  let hubSheet =
    options?.sheetGid !== undefined
      ? meta.sheets.find((s) => s.properties.sheetId === options.sheetGid)
      : undefined;

  if (!hubSheet) {
    hubSheet = meta.sheets.find((s) => s.properties.title === targetSheetName);
  }

  if (!hubSheet) {
    if (meta.sheets.length === 1) {
      const firstSheet = meta.sheets[0];
      await googleFetch(
        `${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        accessToken,
        {
          method: 'POST',
          body: JSON.stringify({
            requests: [
              {
                updateSheetProperties: {
                  properties: { sheetId: firstSheet.properties.sheetId, title: targetSheetName },
                  fields: 'title',
                },
              },
            ],
          }),
        }
      );
      hubSheet = {
        properties: { sheetId: firstSheet.properties.sheetId, title: targetSheetName },
        conditionalFormats: firstSheet.conditionalFormats,
      };
    } else {
      const addRes = await googleFetch<{
        replies: [{ addSheet: { properties: { sheetId: number; title: string } } }];
      }>(`${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}:batchUpdate`, accessToken, {
        method: 'POST',
        body: JSON.stringify({
          requests: [{ addSheet: { properties: { title: targetSheetName } } }],
        }),
      });
      hubSheet = { properties: addRes.replies[0].addSheet.properties, conditionalFormats: [] };
    }
  }

  const sheetId = hubSheet.properties.sheetId;
  const activeTabTitle = hubSheet.properties.title;

  // Check if B10:B20 already has bookings before deciding whether to seed sample rows
  const existingDataRes = await googleFetch<{ values?: string[][] }>(
    `${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(
      formatA1SheetRange(activeTabTitle, 'B10:B20')
    )}`,
    accessToken
  ).catch(() => ({ values: undefined }));
  const hasExistingBookings = (existingDataRes.values ?? []).some((r) => Boolean(r[0]?.trim()));

  // Populate Title (B2), KPI Panel (M4:P5), Main Headers (B9:K9, Q9), Category Breakdown (M9:O14)
  const batchValuesData: { range: string; values: (string | number)[][] }[] = [
    {
      range: formatA1SheetRange(activeTabTitle, 'B2'),
      values: [['Executive Travel & Logistics Hub']],
    },
    {
      range: formatA1SheetRange(activeTabTitle, 'M4:P5'),
      values: [
        ['Total Bookings', 'Urgent / Pending', 'Confirmed Rate', 'Total Travel Spend'],
        [
          '=COUNTA(B10:B)',
          '=COUNTIF(J10:J,"Urgent Change")+COUNTIF(J10:J,"Pending")',
          '=IFERROR(COUNTIF(J10:J,"Confirmed")/M5,0)',
          '=SUM(I10:I)',
        ],
      ],
    },
    {
      range: formatA1SheetRange(activeTabTitle, 'B9:K9'),
      values: [TABLE_HEADERS],
    },
    {
      range: formatA1SheetRange(activeTabTitle, 'Q9'),
      values: [['Gmail Thread']],
    },
    {
      range: formatA1SheetRange(activeTabTitle, 'M9:O14'),
      values: [
        ['Category', 'Total Spend', 'Bookings'],
        ['Flight', '=SUMIF(C10:C,"Flight",I10:I)', '=COUNTIF(C10:C,"Flight")'],
        ['Hotel', '=SUMIF(C10:C,"Hotel",I10:I)', '=COUNTIF(C10:C,"Hotel")'],
        ['Ground', '=SUMIF(C10:C,"Ground",I10:I)', '=COUNTIF(C10:C,"Ground")'],
        ['Meeting', '=SUMIF(C10:C,"Meeting",I10:I)', '=COUNTIF(C10:C,"Meeting")'],
        ['Total', '=SUM(N10:N13)', '=SUM(O10:O13)'],
      ],
    },
  ];

  const shouldSeed = (isNewSpreadsheet || options?.seedTemplate) && !hasExistingBookings;
  if (shouldSeed) {
    batchValuesData.push({
      range: formatA1SheetRange(activeTabTitle, 'B10:K19'),
      values: TEMPLATE_SEED_ROWS,
    });
  }

  await googleFetch(
    `${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        valueInputOption: 'USER_ENTERED',
        data: batchValuesData,
      }),
    }
  );

  // Formatting, column widths, number formats, dropdown validations, conditional rules
  const existingRuleCount = hubSheet.conditionalFormats?.length ?? 0;
  const deleteRuleRequests = Array.from({ length: existingRuleCount }, (_, idx) => ({
    deleteConditionalFormatRule: {
      sheetId,
      index: existingRuleCount - 1 - idx,
    },
  }));

  const rgb = (r: number, g: number, b: number) => ({
    red: r / 255,
    green: g / 255,
    blue: b / 255,
  });

  const makeStatusRule = (
    text: BookingStatus,
    bg: { red: number; green: number; blue: number },
    fg: { red: number; green: number; blue: number },
    bold: boolean
  ) => ({
    addConditionalFormatRule: {
      rule: {
        ranges: [{ sheetId, startRowIndex: 9, endRowIndex: 200, startColumnIndex: 9, endColumnIndex: 10 }],
        booleanRule: {
          condition: {
            type: 'TEXT_EQ',
            values: [{ userEnteredValue: text }],
          },
          format: {
            backgroundColor: bg,
            textFormat: { foregroundColor: fg, bold },
          },
        },
      },
      index: 0,
    },
  });

  const widthRequests = COLUMN_WIDTHS.map((cw) => ({
    updateDimensionProperties: {
      range: { sheetId, dimension: 'COLUMNS', startIndex: cw.colIndex, endIndex: cw.colIndex + 1 },
      properties: { pixelSize: cw.width },
      fields: 'pixelSize',
    },
  }));

  await googleFetch(
    `${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        requests: [
          ...deleteRuleRequests,
          {
            updateSheetProperties: {
              properties: { sheetId, gridProperties: { frozenRowCount: 9 } },
              fields: 'gridProperties.frozenRowCount',
            },
          },
          // Title B2 styling
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 1, endRowIndex: 2, startColumnIndex: 1, endColumnIndex: 2 },
              cell: {
                userEnteredFormat: {
                  textFormat: { foregroundColor: rgb(27, 54, 93), bold: true, fontSize: 16 },
                },
              },
              fields: 'userEnteredFormat.textFormat',
            },
          },
          // KPI Header M4:P4
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 3, endRowIndex: 4, startColumnIndex: 12, endColumnIndex: 16 },
              cell: {
                userEnteredFormat: {
                  backgroundColor: rgb(241, 245, 249),
                  textFormat: { foregroundColor: rgb(71, 85, 105), bold: true, fontSize: 9 },
                },
              },
              fields: 'userEnteredFormat(backgroundColor,textFormat)',
            },
          },
          // KPI Values M5:P5
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 4, endRowIndex: 5, startColumnIndex: 12, endColumnIndex: 16 },
              cell: {
                userEnteredFormat: {
                  textFormat: { foregroundColor: rgb(15, 23, 42), bold: true, fontSize: 13 },
                },
              },
              fields: 'userEnteredFormat.textFormat',
            },
          },
          // Percent format O5
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 4, endRowIndex: 5, startColumnIndex: 14, endColumnIndex: 15 },
              cell: {
                userEnteredFormat: {
                  numberFormat: { type: 'PERCENT', pattern: '0.0%' },
                },
              },
              fields: 'userEnteredFormat.numberFormat',
            },
          },
          // Currency format P5
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 4, endRowIndex: 5, startColumnIndex: 15, endColumnIndex: 16 },
              cell: {
                userEnteredFormat: {
                  numberFormat: { type: 'CURRENCY', pattern: '$#,##0.00' },
                },
              },
              fields: 'userEnteredFormat.numberFormat',
            },
          },
          // Main Table Header Row 9 (B9:K9 & Q9) + Category Breakdown Header (M9:O9)
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 8, endRowIndex: 9, startColumnIndex: 1, endColumnIndex: 11 },
              cell: {
                userEnteredFormat: {
                  backgroundColor: rgb(27, 54, 93),
                  verticalAlignment: 'MIDDLE',
                  textFormat: { foregroundColor: rgb(255, 255, 255), bold: true, fontSize: 10 },
                },
              },
              fields: 'userEnteredFormat(backgroundColor,verticalAlignment,textFormat)',
            },
          },
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 8, endRowIndex: 9, startColumnIndex: 16, endColumnIndex: 17 },
              cell: {
                userEnteredFormat: {
                  backgroundColor: rgb(27, 54, 93),
                  verticalAlignment: 'MIDDLE',
                  textFormat: { foregroundColor: rgb(255, 255, 255), bold: true, fontSize: 10 },
                },
              },
              fields: 'userEnteredFormat(backgroundColor,verticalAlignment,textFormat)',
            },
          },
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 8, endRowIndex: 9, startColumnIndex: 12, endColumnIndex: 15 },
              cell: {
                userEnteredFormat: {
                  backgroundColor: rgb(27, 54, 93),
                  verticalAlignment: 'MIDDLE',
                  textFormat: { foregroundColor: rgb(255, 255, 255), bold: true, fontSize: 10 },
                },
              },
              fields: 'userEnteredFormat(backgroundColor,verticalAlignment,textFormat)',
            },
          },
          // Total row bold M14:O14
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 13, endRowIndex: 14, startColumnIndex: 12, endColumnIndex: 15 },
              cell: {
                userEnteredFormat: {
                  backgroundColor: rgb(241, 245, 249),
                  textFormat: { bold: true },
                },
              },
              fields: 'userEnteredFormat(backgroundColor,textFormat)',
            },
          },
          // Currency format on Cost column (I10:I200) and Category Spend (N10:N14)
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 9, endRowIndex: 200, startColumnIndex: 8, endColumnIndex: 9 },
              cell: {
                userEnteredFormat: {
                  numberFormat: { type: 'CURRENCY', pattern: '$#,##0.00' },
                },
              },
              fields: 'userEnteredFormat.numberFormat',
            },
          },
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 9, endRowIndex: 14, startColumnIndex: 13, endColumnIndex: 14 },
              cell: {
                userEnteredFormat: {
                  numberFormat: { type: 'CURRENCY', pattern: '$#,##0.00' },
                },
              },
              fields: 'userEnteredFormat.numberFormat',
            },
          },
          // Wrap text on B10:K200
          {
            repeatCell: {
              range: { sheetId, startRowIndex: 9, endRowIndex: 200, startColumnIndex: 1, endColumnIndex: 11 },
              cell: {
                userEnteredFormat: {
                  wrapStrategy: 'WRAP',
                  verticalAlignment: 'TOP',
                },
              },
              fields: 'userEnteredFormat(wrapStrategy,verticalAlignment)',
            },
          },
          // Dropdown validation on Category (C10:C200)
          {
            setDataValidation: {
              range: { sheetId, startRowIndex: 9, endRowIndex: 200, startColumnIndex: 2, endColumnIndex: 3 },
              rule: {
                condition: {
                  type: 'ONE_OF_LIST',
                  values: CATEGORY_OPTIONS.map((v) => ({ userEnteredValue: v })),
                },
                showCustomUi: true,
                strict: false,
              },
            },
          },
          // Dropdown validation on Status (J10:J200)
          {
            setDataValidation: {
              range: { sheetId, startRowIndex: 9, endRowIndex: 200, startColumnIndex: 9, endColumnIndex: 10 },
              rule: {
                condition: {
                  type: 'ONE_OF_LIST',
                  values: STATUS_OPTIONS.map((v) => ({ userEnteredValue: v })),
                },
                showCustomUi: true,
                strict: false,
              },
            },
          },
          ...widthRequests,
          makeStatusRule('Confirmed', rgb(220, 252, 231), rgb(22, 101, 52), false),
          makeStatusRule('Pending', rgb(254, 243, 199), rgb(146, 64, 14), false),
          makeStatusRule('Urgent Change', rgb(254, 226, 226), rgb(153, 27, 27), true),
        ],
      }),
    }
  );

  return {
    spreadsheetId,
    spreadsheetUrl:
      meta.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`,
    spreadsheetTitle: meta.properties?.title || 'Executive Travel & Logistics Hub',
    sheetName: activeTabTitle,
    inputLabel,
    processedLabel,
  };
}

export async function sendSampleExecutiveEmail(
  accessToken: string,
  options?: {
    subject?: string;
    body?: string;
    autoLabel?: boolean;
    inputLabel?: string;
  }
): Promise<{ messageId: string; threadId: string; recipient: string; labeled: boolean }> {
  const inputLabel = normalizeLabelName(options?.inputLabel, INPUT_LABEL);
  const profile = await getGmailProfile(accessToken);
  const recipient = sanitizeHeaderValue(profile.emailAddress);
  const subject = sanitizeHeaderValue(
    options?.subject?.trim() || 'Fwd: BA London flight receipt + urgent Thursday changes'
  );
  const bodyText =
    options?.body?.trim() ||
    [
      'Team — forwarding a quick brain dump before my next call:',
      '',
      '1) Attached is my British Airways receipt for Thursday (Dec 10) to London Heathrow. Please log the flight number, PNR, seat, and arrival time.',
      "2) Urgent: Move Thursday's London Board Sync from 10:00 AM GMT to 3:00 PM GMT so I have buffer after landing.",
      '3) Let The Savoy know I need early bag drop around 10:30 AM GMT.',
      '',
      'Please reply to confirm once logged.',
    ].join('\n');

  const pdfBuffer = await generateSampleFlightReceiptPdf();
  const pdfBase64 = pdfBuffer.toString('base64').replace(/(.{76})/g, '$1\r\n');
  const boundary = `hub_boundary_${Date.now().toString(36)}`;

  const mimeLines = [
    `To: ${recipient}`,
    `From: ${recipient}`,
    `Subject: ${subject}`,
    'MIME-Version: 1.0',
    `Content-Type: multipart/mixed; boundary="${boundary}"`,
    '',
    `--${boundary}`,
    'Content-Type: text/plain; charset="UTF-8"',
    'Content-Transfer-Encoding: 7bit',
    '',
    bodyText,
    '',
    `--${boundary}`,
    'Content-Type: application/pdf; name="BA204_Flight_Receipt_XK92LP.pdf"',
    'Content-Disposition: attachment; filename="BA204_Flight_Receipt_XK92LP.pdf"',
    'Content-Transfer-Encoding: base64',
    '',
    pdfBase64,
    `--${boundary}--`,
  ];

  const raw = toBase64Url(mimeLines.join('\r\n'));

  const sent = await googleFetch<{ id: string; threadId: string }>(
    `${GMAIL_BASE}/messages/send`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({ raw }),
    }
  );

  let labeled = false;
  if (options?.autoLabel !== false) {
    const { inputLabelId } = await ensureGmailLabels(accessToken, inputLabel, PROCESSED_LABEL);
    await googleFetch(`${GMAIL_BASE}/threads/${encodeURIComponent(sent.threadId)}/modify`, accessToken, {
      method: 'POST',
      body: JSON.stringify({ addLabelIds: [inputLabelId] }),
    });
    labeled = true;
  }

  return {
    messageId: sent.id,
    threadId: sent.threadId,
    recipient,
    labeled,
  };
}

interface GmailMessagePart {
  partId?: string;
  mimeType?: string;
  filename?: string;
  headers?: { name: string; value: string }[];
  body?: { attachmentId?: string; size?: number; data?: string };
  parts?: GmailMessagePart[];
}

interface GmailMessage {
  id: string;
  threadId: string;
  snippet?: string;
  payload?: GmailMessagePart;
}

interface GmailThread {
  id: string;
  messages?: GmailMessage[];
}

function getHeader(part: GmailMessagePart | undefined, headerName: string): string {
  const h = part?.headers?.find((item) => item.name.toLowerCase() === headerName.toLowerCase());
  return h?.value ?? '';
}

function extractBodyText(part: GmailMessagePart | undefined): string {
  if (!part) return '';

  let plainText = '';
  let htmlText = '';

  const walk = (node: GmailMessagePart) => {
    if (node.mimeType === 'text/plain' && node.body?.data && !plainText) {
      plainText = decodeBase64UrlUtf8(node.body.data);
    } else if (node.mimeType === 'text/html' && node.body?.data && !htmlText) {
      htmlText = decodeBase64UrlUtf8(node.body.data);
    }
    if (node.parts) {
      for (const child of node.parts) walk(child);
    }
  };

  walk(part);

  if (plainText.trim()) return plainText.trim();
  if (htmlText.trim()) {
    return htmlText
      .replace(/<style[^>]*>[\s\S]*?<\/style>/gi, ' ')
      .replace(/<script[^>]*>[\s\S]*?<\/script>/gi, ' ')
      .replace(/<[^>]+>/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }
  return '';
}

interface CollectedAttachment {
  filename: string;
  mimeType: string;
  kind: AttachmentKind;
  size: number;
  attachmentId?: string;
  inlineData?: string;
}

function resolveImageMimeType(mimeType: string, filename: string): string | null {
  const lowerMime = mimeType.toLowerCase();
  const lowerName = filename.toLowerCase();
  if (lowerMime === 'image/png' || lowerName.endsWith('.png')) return 'image/png';
  if (lowerMime === 'image/jpeg' || lowerMime === 'image/jpg' || lowerName.endsWith('.jpg') || lowerName.endsWith('.jpeg')) {
    return 'image/jpeg';
  }
  if (lowerMime === 'image/webp' || lowerName.endsWith('.webp')) return 'image/webp';
  if (lowerMime === 'image/gif' || lowerName.endsWith('.gif')) return 'image/gif';
  return null;
}

function collectSupportedAttachments(part: GmailMessagePart | undefined): CollectedAttachment[] {
  if (!part) return [];
  const results: CollectedAttachment[] = [];

  const walk = (node: GmailMessagePart) => {
    const filename = node.filename || '';
    const mimeType = (node.mimeType || '').toLowerCase();
    const size = node.body?.size ?? 0;

    if (node.body?.attachmentId || node.body?.data) {
      const lowerName = filename.toLowerCase();
      if (mimeType === 'application/pdf' || lowerName.endsWith('.pdf')) {
        results.push({
          filename: filename || 'attachment.pdf',
          mimeType: 'application/pdf',
          kind: 'pdf',
          size,
          attachmentId: node.body.attachmentId,
          inlineData: node.body.data,
        });
      } else if (
        mimeType === 'text/calendar' ||
        mimeType === 'application/ics' ||
        lowerName.endsWith('.ics')
      ) {
        results.push({
          filename: filename || 'invite.ics',
          mimeType: 'text/calendar',
          kind: 'calendar',
          size,
          attachmentId: node.body.attachmentId,
          inlineData: node.body.data,
        });
      } else {
        const imgMime = resolveImageMimeType(mimeType, filename);
        // Skip tiny unnamed inline tracking pixels (< 4 KB without filename)
        if (imgMime && (filename || size >= 4096)) {
          results.push({
            filename: filename || `receipt.${imgMime.split('/')[1] || 'png'}`,
            mimeType: imgMime,
            kind: 'image',
            size,
            attachmentId: node.body.attachmentId,
            inlineData: node.body.data,
          });
        }
      }
    }

    if (node.parts) {
      for (const child of node.parts) walk(child);
    }
  };

  walk(part);
  return results;
}

function parseIcsSummary(icsText: string): string {
  const unfolded = icsText.replace(/\r?\n[ \t]/g, '');
  const lines = unfolded.split(/\r?\n/);
  const wantedKeys = ['SUMMARY', 'DTSTART', 'DTEND', 'LOCATION', 'ORGANIZER', 'STATUS', 'DESCRIPTION'];
  const fields: string[] = [];

  for (const line of lines) {
    const colonIdx = line.indexOf(':');
    if (colonIdx === -1) continue;
    const rawKey = line.slice(0, colonIdx);
    const baseKey = rawKey.split(';')[0].toUpperCase();
    if (!wantedKeys.includes(baseKey)) continue;
    const val = line.slice(colonIdx + 1).replace(/\\n/g, ' ').replace(/\\,/g, ',').trim();
    if (val) {
      fields.push(`${rawKey}: ${val.slice(0, 400)}`);
    }
  }

  return fields.length > 0 ? fields.join('\n') : unfolded.slice(0, 1500);
}

interface CandidateThreadRef {
  id: string;
  fromLabel: boolean;
}

const INBOX_TRAVEL_QUERY =
  '(flight OR hotel OR itinerary OR boarding OR reservation OR chauffeur OR blacklane OR uber OR lyft OR airbnb OR marriott OR hilton OR hyatt OR savoy OR claridge OR airline OR airways OR delta OR united OR emirates OR lufthansa OR booking OR pnr OR confirmation OR receipt OR trip OR travel OR meeting OR schedule OR reschedule OR "urgent change" OR filename:ics OR filename:pdf)';

function parseExecutiveEmails(raw?: string): string[] {
  if (!raw || typeof raw !== 'string') return [];
  return raw
    .split(/[,\s;]+/)
    .map((s) => s.trim().toLowerCase())
    .filter((s) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s))
    .slice(0, 10);
}

async function findUnprocessedThreads(
  accessToken: string,
  options: {
    inputLabel: string;
    processedLabel: string;
    intakeScope?: IntakeScope;
    executiveEmails?: string;
  }
): Promise<CandidateThreadRef[]> {
  const intakeScope: IntakeScope = options.intakeScope === 'labelOnly' ? 'labelOnly' : 'labelAndInbox';
  const execList = parseExecutiveEmails(options.executiveEmails);
  const labelsRes = await googleFetch<{ labels?: GmailLabel[] }>(`${GMAIL_BASE}/labels`, accessToken);
  const existing = labelsRes.labels ?? [];

  const hasInputLabel = existing.some(
    (l) => l.name.toLowerCase() === options.inputLabel.toLowerCase()
  );
  const hasProcessedLabel = existing.some(
    (l) => l.name.toLowerCase() === options.processedLabel.toLowerCase()
  );

  const excludeProcessed = hasProcessedLabel ? ` -label:"${options.processedLabel}"` : '';
  const seen = new Map<string, CandidateThreadRef>();

  if (hasInputLabel) {
    const labelQuery = `label:"${options.inputLabel}"${excludeProcessed}`;
    const labeledRes = await googleFetch<{ threads?: { id: string }[] }>(
      `${GMAIL_BASE}/threads?q=${encodeURIComponent(labelQuery)}&maxResults=10`,
      accessToken
    );
    for (const t of labeledRes.threads ?? []) {
      seen.set(t.id, { id: t.id, fromLabel: true });
    }
  }

  if (execList.length > 0) {
    const fromClause = execList.map((e) => `from:${e}`).join(' OR ');
    const execQuery = `in:inbox${excludeProcessed} (${fromClause})`;
    const execRes = await googleFetch<{ threads?: { id: string }[] }>(
      `${GMAIL_BASE}/threads?q=${encodeURIComponent(execQuery)}&maxResults=8`,
      accessToken
    );
    for (const t of execRes.threads ?? []) {
      if (!seen.has(t.id)) {
        seen.set(t.id, { id: t.id, fromLabel: true });
      }
    }
  }

  if (intakeScope === 'labelAndInbox') {
    const inboxQuery = `in:inbox${excludeProcessed} ${INBOX_TRAVEL_QUERY}`;
    const inboxRes = await googleFetch<{ threads?: { id: string }[] }>(
      `${GMAIL_BASE}/threads?q=${encodeURIComponent(inboxQuery)}&maxResults=6`,
      accessToken
    );
    for (const t of inboxRes.threads ?? []) {
      if (!seen.has(t.id)) {
        seen.set(t.id, { id: t.id, fromLabel: false });
      }
    }
  }

  return Array.from(seen.values());
}

async function extractThreadInputs(
  accessToken: string,
  threadId: string
): Promise<{
  thread: GmailThread;
  latest: GmailMessage;
  from: string;
  subject: string;
  messageIdHeader: string;
  bodyText: string;
  mediaAttachments: { filename: string; mimeType: string; base64Data: string }[];
  calendarInvites: { filename: string; parsedSummary: string }[];
} | null> {
  const thread = await googleFetch<GmailThread>(
    `${GMAIL_BASE}/threads/${encodeURIComponent(threadId)}?format=full`,
    accessToken
  );

  const messages = thread.messages ?? [];
  const latest = messages[messages.length - 1];
  if (!latest) return null;

  const from = getHeader(latest.payload, 'From') || 'Unknown Sender';
  const subject = getHeader(latest.payload, 'Subject') || '(No Subject)';
  const messageIdHeader = getHeader(latest.payload, 'Message-ID');
  const bodyText = extractBodyText(latest.payload) || latest.snippet || '';

  const supportedParts = collectSupportedAttachments(latest.payload);
  const mediaAttachments: { filename: string; mimeType: string; base64Data: string }[] = [];
  const calendarInvites: { filename: string; parsedSummary: string }[] = [];

  for (const attPart of supportedParts) {
    if (attPart.size > 12 * 1024 * 1024) continue;
    let rawBase64Url = attPart.inlineData;
    if (!rawBase64Url && attPart.attachmentId) {
      const fetched = await googleFetch<{ data: string }>(
        `${GMAIL_BASE}/messages/${encodeURIComponent(latest.id)}/attachments/${encodeURIComponent(
          attPart.attachmentId
        )}`,
        accessToken
      );
      rawBase64Url = fetched.data;
    }
    if (!rawBase64Url) continue;

    if (attPart.kind === 'calendar') {
      const icsText = decodeBase64UrlUtf8(rawBase64Url);
      calendarInvites.push({
        filename: attPart.filename,
        parsedSummary: parseIcsSummary(icsText),
      });
    } else {
      mediaAttachments.push({
        filename: attPart.filename,
        mimeType: attPart.mimeType,
        base64Data: base64UrlToStandardBase64(rawBase64Url),
      });
    }
  }

  return {
    thread,
    latest,
    from,
    subject,
    messageIdHeader,
    bodyText,
    mediaAttachments,
    calendarInvites,
  };
}

export async function getBrainDumpQueue(
  accessToken: string,
  options?: {
    inputLabel?: string;
    processedLabel?: string;
    intakeScope?: IntakeScope;
    executiveEmails?: string;
  }
): Promise<QueuedEmail[]> {
  const inputLabel = normalizeLabelName(options?.inputLabel, INPUT_LABEL);
  const processedLabel = normalizeLabelName(options?.processedLabel, PROCESSED_LABEL);

  const threads = await findUnprocessedThreads(accessToken, {
    inputLabel,
    processedLabel,
    intakeScope: options?.intakeScope,
    executiveEmails: options?.executiveEmails,
  });
  if (threads.length === 0) return [];

  const details = await Promise.all(
    threads.slice(0, 12).map((t) =>
      googleFetch<GmailThread>(`${GMAIL_BASE}/threads/${encodeURIComponent(t.id)}?format=full`, accessToken)
    )
  );

  return details.map((thread) => {
    const messages = thread.messages ?? [];
    const latest = messages[messages.length - 1];
    const attachments = collectSupportedAttachments(latest?.payload).map((a) => ({
      filename: a.filename,
      size: a.size,
      kind: a.kind,
    }));

    return {
      threadId: thread.id,
      messageId: latest?.id ?? '',
      from: getHeader(latest?.payload, 'From') || 'Unknown Sender',
      subject: getHeader(latest?.payload, 'Subject') || '(No Subject)',
      snippet: latest?.snippet || '',
      date: getHeader(latest?.payload, 'Date') || '',
      attachments,
    };
  });
}

/**
 * Strictly read-only Gmail scan + Gemini categorization for automatic dashboard population.
 * Never mutates Gmail labels, drafts, or Google Sheets.
 */
export async function autoCategorizeGmailThreads(
  accessToken: string,
  options?: {
    inputLabel?: string;
    processedLabel?: string;
    intakeScope?: IntakeScope;
    executiveEmails?: string;
    skipThreadIds?: string[];
    existingTripsContext?: string;
    startTripNum?: number;
  }
): Promise<AutoCategorizeResult> {
  const inputLabel = normalizeLabelName(options?.inputLabel, INPUT_LABEL);
  const processedLabel = normalizeLabelName(options?.processedLabel, PROCESSED_LABEL);
  const skipSet = new Set(options?.skipThreadIds ?? []);

  const candidates = await findUnprocessedThreads(accessToken, {
    inputLabel,
    processedLabel,
    intakeScope: options?.intakeScope,
    executiveEmails: options?.executiveEmails,
  });

  const toScan = candidates.filter((c) => !skipSet.has(c.id)).slice(0, 8);
  if (toScan.length === 0) {
    return {
      rows: [],
      scannedThreads: 0,
      matchedThreads: 0,
      skippedThreadIds: [],
      errors: [],
    };
  }

  let nextTripCounter = Math.max(101, options?.startTripNum ?? 101);
  let syntheticRowNum = -1;
  const rows: HubRow[] = [];
  const skippedThreadIds: string[] = [];
  const errors: string[] = [];
  let matchedThreads = 0;

  for (const ref of toScan) {
    try {
      const extracted = await extractThreadInputs(accessToken, ref.id);
      if (!extracted) {
        skippedThreadIds.push(ref.id);
        continue;
      }

      const assignedDefaultTripId = `TRP-${nextTripCounter}`;
      const triage = await analyzeExecutiveEmailWithGemini({
        from: extracted.from,
        subject: extracted.subject,
        body: extracted.bodyText,
        nextTripId: assignedDefaultTripId,
        existingTripsContext: options?.existingTripsContext || '',
        mediaAttachments: extracted.mediaAttachments,
        calendarInvites: extracted.calendarInvites,
        allowEmptyForNonTravel: !ref.fromLabel,
      });

      if (triage.bookings.length === 0) {
        skippedThreadIds.push(ref.id);
        continue;
      }

      matchedThreads += 1;
      if (triage.trip_id === assignedDefaultTripId) {
        nextTripCounter += 1;
      }

      const threadUrl = `https://mail.google.com/mail/u/0/#inbox/${extracted.thread.id}`;
      const replyTo = getHeader(extracted.latest.payload, 'Reply-To') || extracted.from;

      for (const b of triage.bookings) {
        rows.push({
          rowNumber: syntheticRowNum--,
          source: 'gmail',
          tripId: triage.trip_id,
          category: b.category,
          date: b.date,
          timeTz: b.time_tz,
          routeLocation: b.route_location,
          providerCarrier: b.provider_carrier,
          confirmationNumber: b.confirmation_number,
          cost: b.cost,
          costFormatted: formatUsd(b.cost),
          status: b.status,
          actionNotes: b.action_notes,
          threadUrl,
          threadId: extracted.thread.id,
          draftId: null,
          draftBody: null,
          draftTo: replyTo,
          draftSubject: /^re:/i.test(extracted.subject)
            ? extracted.subject
            : `Re: ${extracted.subject}`,
          suggestedReply: triage.confirmation_reply || null,
          emailSubject: extracted.subject,
          emailFrom: extracted.from,
        });
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      errors.push(`Thread ${ref.id}: ${msg}`);
    }
  }

  return {
    rows,
    scannedThreads: toScan.length,
    matchedThreads,
    skippedThreadIds,
    errors,
  };
}

function buildReplyRaw(params: {
  to: string;
  subject: string;
  body: string;
  inReplyTo?: string;
}): string {
  const cleanTo = sanitizeHeaderValue(params.to);
  const rawSubj = sanitizeHeaderValue(params.subject);
  const replySubject = /^re:/i.test(rawSubj) ? rawSubj : `Re: ${rawSubj}`;

  const headers = [
    `To: ${cleanTo}`,
    `Subject: ${replySubject}`,
    'MIME-Version: 1.0',
    'Content-Type: text/plain; charset="UTF-8"',
  ];

  if (params.inReplyTo) {
    const cleanMsgId = sanitizeHeaderValue(params.inReplyTo);
    headers.push(`In-Reply-To: ${cleanMsgId}`);
    headers.push(`References: ${cleanMsgId}`);
  }

  return toBase64Url(`${headers.join('\r\n')}\r\n\r\n${params.body}`);
}

export async function runAiTriage(
  accessToken: string,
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
): Promise<TriageRunResult> {
  const inputLabel = normalizeLabelName(options?.inputLabel, INPUT_LABEL);
  const processedLabel = normalizeLabelName(options?.processedLabel, PROCESSED_LABEL);

  const [{ inputLabelId, processedLabelId }, targetSheet] = await Promise.all([
    ensureGmailLabels(accessToken, inputLabel, processedLabel),
    resolveTargetSheet(accessToken, spreadsheetId, options?.sheetName),
  ]);
  const activeTabTitle = targetSheet.sheet.properties.title;

  let threadRefs: CandidateThreadRef[];
  if (options?.threadIds && options.threadIds.length > 0) {
    threadRefs = Array.from(new Set(options.threadIds)).map((id) => ({
      id,
      fromLabel: true,
    }));
  } else {
    threadRefs = await findUnprocessedThreads(accessToken, {
      inputLabel,
      processedLabel,
      intakeScope: options?.intakeScope,
      executiveEmails: options?.executiveEmails,
    });
  }

  if (threadRefs.length === 0) {
    return { processedCount: 0, bookingsAdded: 0, items: [], errors: [] };
  }

  // Read existing rows B10:K200 to find exact next empty row & existing Trip IDs
  const existingSheet = await googleFetch<{ values?: string[][] }>(
    `${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(
      formatA1SheetRange(activeTabTitle, 'B10:K200')
    )}`,
    accessToken
  );
  const existingRows = existingSheet.values ?? [];
  let lastPopulatedOffset = -1;
  let maxTripNum = 100;
  const tripSummaries: string[] = [];

  for (let i = 0; i < existingRows.length; i++) {
    const r = existingRows[i];
    if (r && r.slice(0, 10).some((cell) => String(cell ?? '').trim() !== '')) {
      lastPopulatedOffset = i;
      const tripId = String(r[0] ?? '').trim();
      const match = tripId.match(/TRP-(\d+)/i);
      if (match) {
        const num = Number.parseInt(match[1], 10);
        if (num > maxTripNum) maxTripNum = num;
      }
      if (tripId && tripSummaries.length < 15) {
        tripSummaries.push(`${tripId}: ${r[1] ?? ''} | ${r[2] ?? ''} | ${r[4] ?? ''}`);
      }
    }
  }

  let nextRowNumber = 10 + lastPopulatedOffset + 1;
  let nextTripCounter = maxTripNum + 1;

  const items: TriageRunResult['items'] = [];
  const errors: string[] = [];
  let bookingsAdded = 0;

  for (const ref of threadRefs) {
    try {
      const thread = await googleFetch<GmailThread>(
        `${GMAIL_BASE}/threads/${encodeURIComponent(ref.id)}?format=full`,
        accessToken
      );

      const messages = thread.messages ?? [];
      const latest = messages[messages.length - 1];
      if (!latest) continue;

      const from = getHeader(latest.payload, 'From') || 'Unknown Sender';
      const subject = getHeader(latest.payload, 'Subject') || '(No Subject)';
      const messageIdHeader = getHeader(latest.payload, 'Message-ID');
      const bodyText = extractBodyText(latest.payload) || latest.snippet || '';

      const supportedParts = collectSupportedAttachments(latest.payload);
      const mediaAttachments: { filename: string; mimeType: string; base64Data: string }[] = [];
      const calendarInvites: { filename: string; parsedSummary: string }[] = [];

      for (const attPart of supportedParts) {
        if (attPart.size > 12 * 1024 * 1024) continue;
        let rawBase64Url = attPart.inlineData;
        if (!rawBase64Url && attPart.attachmentId) {
          const fetched = await googleFetch<{ data: string }>(
            `${GMAIL_BASE}/messages/${encodeURIComponent(latest.id)}/attachments/${encodeURIComponent(
              attPart.attachmentId
            )}`,
            accessToken
          );
          rawBase64Url = fetched.data;
        }
        if (!rawBase64Url) continue;

        if (attPart.kind === 'calendar') {
          const icsText = decodeBase64UrlUtf8(rawBase64Url);
          calendarInvites.push({
            filename: attPart.filename,
            parsedSummary: parseIcsSummary(icsText),
          });
        } else {
          mediaAttachments.push({
            filename: attPart.filename,
            mimeType: attPart.mimeType,
            base64Data: base64UrlToStandardBase64(rawBase64Url),
          });
        }
      }

      const assignedDefaultTripId = `TRP-${nextTripCounter}`;
      const triage = await analyzeExecutiveEmailWithGemini({
        from,
        subject,
        body: bodyText,
        nextTripId: assignedDefaultTripId,
        existingTripsContext: tripSummaries.join('\n'),
        mediaAttachments,
        calendarInvites,
        allowEmptyForNonTravel: !ref.fromLabel,
      });

      if (triage.bookings.length === 0) {
        continue;
      }

      if (triage.trip_id === assignedDefaultTripId) {
        nextTripCounter += 1;
      }

      const threadUrl = `https://mail.google.com/mail/u/0/#inbox/${thread.id}`;
      const hyperlinkFormula = `=HYPERLINK("${threadUrl}", "Open Thread ↗")`;

      const rowValues = triage.bookings.map((b) => [
        triage.trip_id,
        b.category,
        b.date,
        b.time_tz,
        b.route_location,
        b.provider_carrier,
        b.confirmation_number,
        b.cost,
        b.status,
        b.action_notes,
      ]);
      const threadColumnValues = triage.bookings.map(() => [hyperlinkFormula]);

      const startRow = nextRowNumber;
      const endRow = startRow + rowValues.length - 1;

      await googleFetch(
        `${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
        accessToken,
        {
          method: 'POST',
          body: JSON.stringify({
            valueInputOption: 'USER_ENTERED',
            data: [
              {
                range: formatA1SheetRange(activeTabTitle, `B${startRow}:K${endRow}`),
                majorDimension: 'ROWS',
                values: rowValues,
              },
              {
                range: formatA1SheetRange(activeTabTitle, `Q${startRow}:Q${endRow}`),
                majorDimension: 'ROWS',
                values: threadColumnValues,
              },
            ],
          }),
        }
      );

      nextRowNumber = endRow + 1;
      bookingsAdded += rowValues.length;

      // Stage Gmail Draft Reply
      let draftId: string | null = null;
      if (triage.confirmation_reply) {
        const replyTo = getHeader(latest.payload, 'Reply-To') || from;
        const rawDraft = buildReplyRaw({
          to: replyTo,
          subject,
          body: triage.confirmation_reply,
          inReplyTo: messageIdHeader,
        });

        const draftRes = await googleFetch<{ id: string }>(`${GMAIL_BASE}/drafts`, accessToken, {
          method: 'POST',
          body: JSON.stringify({
            message: {
              threadId: thread.id,
              raw: rawDraft,
            },
          }),
        });
        draftId = draftRes.id;
      }

      // Apply both intake & processed labels (and optionally move out of Inbox) automatically
      const addLabelIds = Array.from(new Set([inputLabelId, processedLabelId]));
      const modifyBody: { addLabelIds: string[]; removeLabelIds?: string[] } = { addLabelIds };
      if (options?.autoMoveFromInbox) {
        modifyBody.removeLabelIds = ['INBOX'];
      }
      await googleFetch(
        `${GMAIL_BASE}/threads/${encodeURIComponent(thread.id)}/modify`,
        accessToken,
        {
          method: 'POST',
          body: JSON.stringify(modifyBody),
        }
      );

      items.push({
        threadId: thread.id,
        tripId: triage.trip_id,
        subject,
        bookingsCount: triage.bookings.length,
        draftId,
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      errors.push(`Thread ${ref.id}: ${msg}`);
    }
  }

  return {
    processedCount: items.length,
    bookingsAdded,
    items,
    errors,
  };
}

interface DraftSummary {
  id: string;
  threadId: string;
  body: string;
  to: string;
  subject: string;
}

async function getDraftsByThread(accessToken: string): Promise<Map<string, DraftSummary>> {
  const list = await googleFetch<{
    drafts?: { id: string; message?: { id: string; threadId?: string } }[];
  }>(`${GMAIL_BASE}/drafts?maxResults=30`, accessToken);

  const drafts = list.drafts ?? [];
  const map = new Map<string, DraftSummary>();
  if (drafts.length === 0) return map;

  const details = await Promise.all(
    drafts.slice(0, 20).map((d) =>
      googleFetch<{ id: string; message: GmailMessage }>(
        `${GMAIL_BASE}/drafts/${encodeURIComponent(d.id)}?format=full`,
        accessToken
      ).catch(() => null)
    )
  );

  for (const detail of details) {
    if (!detail?.message?.threadId) continue;
    const threadId = detail.message.threadId;
    if (!map.has(threadId)) {
      map.set(threadId, {
        id: detail.id,
        threadId,
        body: extractBodyText(detail.message.payload) || detail.message.snippet || '',
        to: getHeader(detail.message.payload, 'To'),
        subject: getHeader(detail.message.payload, 'Subject'),
      });
    }
  }

  return map;
}

function parseThreadFromCell(cellValue: string): { threadUrl: string; threadId: string | null } {
  const hyperlinkMatch = cellValue.match(/^=HYPERLINK\(\s*"([^"]+)"/i);
  const url = hyperlinkMatch ? hyperlinkMatch[1] : cellValue.startsWith('http') ? cellValue : '';
  const idMatch = url.match(/#inbox\/([a-zA-Z0-9_-]+)/);
  return {
    threadUrl: url,
    threadId: idMatch ? idMatch[1] : null,
  };
}

export async function getHubRows(
  accessToken: string,
  spreadsheetId: string,
  options?: { sheetName?: string }
): Promise<HubRow[]> {
  const [targetSheet, draftsMap] = await Promise.all([
    resolveTargetSheet(accessToken, spreadsheetId, options?.sheetName),
    getDraftsByThread(accessToken).catch(() => new Map<string, DraftSummary>()),
  ]);

  const tabName = targetSheet.sheet.properties.title;

  const sheetData = await googleFetch<{ values?: string[][] }>(
    `${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(
      formatA1SheetRange(tabName, 'B10:Q200')
    )}?valueRenderOption=FORMULA`,
    accessToken
  );

  const rows = sheetData.values ?? [];
  const parsedRows: HubRow[] = [];

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    // Only inspect B..K (indices 0..9) so M10:O14 summary table doesn't trigger false rows
    if (!r || r.slice(0, 10).every((cell) => !String(cell ?? '').trim())) continue;

    const rawThreadCell = String(r[15] ?? '');
    const { threadUrl, threadId } = parseThreadFromCell(rawThreadCell);
    const draft = threadId ? draftsMap.get(threadId) : undefined;

    const rawCategory = String(r[1] ?? 'Flight').trim();
    const category: BookingCategory = CATEGORY_OPTIONS.includes(rawCategory as BookingCategory)
      ? (rawCategory as BookingCategory)
      : 'Flight';

    const rawStatus = String(r[8] ?? 'Pending').trim();
    const status: BookingStatus = STATUS_OPTIONS.includes(rawStatus as BookingStatus)
      ? (rawStatus as BookingStatus)
      : 'Pending';

    const cost = parseCost(r[7]);

    parsedRows.push({
      rowNumber: i + 10,
      source: 'sheet',
      tripId: String(r[0] ?? ''),
      category,
      date: String(r[2] ?? ''),
      timeTz: String(r[3] ?? ''),
      routeLocation: String(r[4] ?? ''),
      providerCarrier: String(r[5] ?? ''),
      confirmationNumber: String(r[6] ?? ''),
      cost,
      costFormatted: formatUsd(cost),
      status,
      actionNotes: String(r[9] ?? ''),
      threadUrl,
      threadId,
      draftId: draft?.id ?? null,
      draftBody: draft?.body ?? null,
      draftTo: draft?.to ?? null,
      draftSubject: draft?.subject ?? null,
    });
  }

  return parsedRows;
}

export async function updateSheetRowStatus(
  accessToken: string,
  spreadsheetId: string,
  rowNumber: number,
  status: BookingStatus,
  options?: { sheetName?: string }
): Promise<void> {
  const { sheet } = await resolveTargetSheet(accessToken, spreadsheetId, options?.sheetName);
  const range = formatA1SheetRange(sheet.properties.title, `J${rowNumber}`);

  await googleFetch(
    `${SHEETS_BASE}/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(
      range
    )}?valueInputOption=USER_ENTERED`,
    accessToken,
    {
      method: 'PUT',
      body: JSON.stringify({
        range,
        majorDimension: 'ROWS',
        values: [[status]],
      }),
    }
  );
}

export async function updateGmailDraft(
  accessToken: string,
  params: {
    draftId: string;
    threadId: string;
    to: string;
    subject: string;
    body: string;
  }
): Promise<{ id: string }> {
  const raw = buildReplyRaw({
    to: params.to,
    subject: params.subject,
    body: params.body,
  });

  return googleFetch<{ id: string }>(
    `${GMAIL_BASE}/drafts/${encodeURIComponent(params.draftId)}`,
    accessToken,
    {
      method: 'PUT',
      body: JSON.stringify({
        message: {
          threadId: params.threadId,
          raw,
        },
      }),
    }
  );
}

export async function sendGmailDraftAndMarkApproved(
  accessToken: string,
  params: {
    draftId: string;
    spreadsheetId: string;
    rowNumbers: number[];
    sheetName?: string;
    threadId?: string | null;
    to?: string | null;
    subject?: string | null;
    editedBody?: string | null;
  }
): Promise<{ messageId: string; updatedRows: number[] }> {
  if (params.editedBody && params.threadId && params.to && params.subject) {
    await updateGmailDraft(accessToken, {
      draftId: params.draftId,
      threadId: params.threadId,
      to: params.to,
      subject: params.subject,
      body: params.editedBody,
    });
  }

  const sent = await googleFetch<{ id: string }>(`${GMAIL_BASE}/drafts/send`, accessToken, {
    method: 'POST',
    body: JSON.stringify({ id: params.draftId }),
  });

  const uniqueRows = Array.from(new Set(params.rowNumbers)).filter(
    (n) => Number.isInteger(n) && n >= 10 && n <= 1000
  );

  if (uniqueRows.length > 0) {
    const { sheet } = await resolveTargetSheet(
      accessToken,
      params.spreadsheetId,
      params.sheetName
    );
    const activeTabTitle = sheet.properties.title;

    await googleFetch(
      `${SHEETS_BASE}/${encodeURIComponent(params.spreadsheetId)}/values:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        body: JSON.stringify({
          valueInputOption: 'USER_ENTERED',
          data: uniqueRows.map((rowNum) => ({
            range: formatA1SheetRange(activeTabTitle, `J${rowNum}`),
            majorDimension: 'ROWS',
            values: [['Confirmed']],
          })),
        }),
      }
    );
  }

  return { messageId: sent.id, updatedRows: uniqueRows };
}

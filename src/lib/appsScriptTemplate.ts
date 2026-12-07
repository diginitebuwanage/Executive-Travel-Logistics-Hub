import type { IntakeScope } from '../types/logistics';

export interface AppsScriptOptions {
  spreadsheetId?: string;
  inputLabel?: string;
  processedLabel?: string;
  sheetName?: string;
  intakeScope?: IntakeScope;
  executiveEmails?: string;
  autoMoveFromInbox?: boolean;
}

function escapeSingleQuotedJs(value: string): string {
  return value.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
}

export function buildAppsScriptCode(options?: AppsScriptOptions): string {
  const spreadsheetId = options?.spreadsheetId;
  const inputLabel = escapeSingleQuotedJs(options?.inputLabel?.trim() || 'Exec-Brain-Dump');
  const processedLabel = escapeSingleQuotedJs(options?.processedLabel?.trim() || 'Exec-Processed');
  const sheetName = escapeSingleQuotedJs(options?.sheetName?.trim() || 'Hub');
  const intakeScope = options?.intakeScope === 'labelOnly' ? 'labelOnly' : 'labelAndInbox';
  const executiveEmails = escapeSingleQuotedJs(options?.executiveEmails?.trim() || '');
  const autoMoveFromInbox = options?.autoMoveFromInbox !== false;

  const idComment = spreadsheetId
    ? `// Connected Hub Spreadsheet ID: ${spreadsheetId}`
    : '// Bind directly inside your Executive Travel & Logistics Hub Google Sheet (Extensions -> Apps Script)';

  return `/**
 * EXECUTIVE TRAVEL & LOGISTICS HUB — 24/7 CLOUD AUTOMATION (GOOGLE APPS SCRIPT)
 * Matches Sheet Layout: B9:K Bookings, M4:P5 KPIs, M9:O14 Category Breakdown, Q9 Thread Links
 * Supports: PDF receipts, Image screenshots (PNG/JPG/WebP), .ICS calendar invites & Gmail Drafts
 ${idComment}
 */

const INPUT_LABEL = '${inputLabel}';
const PROCESSED_LABEL = '${processedLabel}';
const SHEET_NAME = '${sheetName}';
const INTAKE_SCOPE = '${intakeScope}';
const EXECUTIVE_EMAILS = '${executiveEmails}';
const AUTO_MOVE_FROM_INBOX = ${autoMoveFromInbox};

const GEMINI_MODELS = [
  'gemini-2.5-flash',
  'gemini-2.5-flash-lite',
  'gemini-2.0-flash'
];

const INBOX_TRAVEL_QUERY =
  '(flight OR hotel OR itinerary OR boarding OR reservation OR chauffeur OR blacklane OR uber OR lyft OR airbnb OR marriott OR hilton OR hyatt OR savoy OR claridge OR airline OR airways OR delta OR united OR emirates OR lufthansa OR booking OR pnr OR confirmation OR receipt OR trip OR travel OR meeting OR schedule OR reschedule OR "urgent change" OR filename:ics OR filename:pdf)';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚡ Logistics Hub')
    .addItem('1️⃣ Format Hub Sheet & Gmail Labels', 'setupHubEnvironment')
    .addItem('2️⃣ Set Gemini API Key', 'promptForApiKey')
    .addSeparator()
    .addItem('3️⃣ Run AI Triage Once', 'processExecutiveBrainDump')
    .addItem('4️⃣ Enable 1-Minute 24/7 Auto Trigger', 'enableAutoTrigger')
    .addItem('🛑 Stop Auto Triggers', 'disableAutoTriggers')
    .addToUi();
}

function getTargetSheet_(ss) {
  return ss.getSheetByName(SHEET_NAME) || ss.getActiveSheet() || ss.getSheets()[0];
}

function setupHubEnvironment() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getTargetSheet_(ss);

  sheet.getRange('B2').setValue('Executive Travel & Logistics Hub').setFontColor('#1B365D').setFontWeight('bold').setFontSize(16);

  sheet.getRange('M4:P5').setValues([
    ['Total Bookings', 'Urgent / Pending', 'Confirmed Rate', 'Total Travel Spend'],
    ['=COUNTA(B10:B)', '=COUNTIF(J10:J,"Urgent Change")+COUNTIF(J10:J,"Pending")', '=IFERROR(COUNTIF(J10:J,"Confirmed")/M5,0)', '=SUM(I10:I)']
  ]);
  sheet.getRange('O5').setNumberFormat('0.0%');
  sheet.getRange('P5').setNumberFormat('$#,##0.00');

  const headers = ['Trip ID', 'Category', 'Date', 'Time & TZ', 'Route / Location', 'Provider / Carrier', 'Confirmation #', 'Cost', 'Status', 'Action / Notes'];
  sheet.getRange('B9:K9').setValues([headers]).setBackground('#1B365D').setFontColor('#FFFFFF').setFontWeight('bold');
  sheet.getRange('Q9').setValue('Gmail Thread').setBackground('#1B365D').setFontColor('#FFFFFF').setFontWeight('bold');

  sheet.getRange('M9:O14').setValues([
    ['Category', 'Total Spend', 'Bookings'],
    ['Flight', '=SUMIF(C10:C,"Flight",I10:I)', '=COUNTIF(C10:C,"Flight")'],
    ['Hotel', '=SUMIF(C10:C,"Hotel",I10:I)', '=COUNTIF(C10:C,"Hotel")'],
    ['Ground', '=SUMIF(C10:C,"Ground",I10:I)', '=COUNTIF(C10:C,"Ground")'],
    ['Meeting', '=SUMIF(C10:C,"Meeting",I10:I)', '=COUNTIF(C10:C,"Meeting")'],
    ['Total', '=SUM(N10:N13)', '=SUM(O10:O13)']
  ]);
  sheet.getRange('M9:O9').setBackground('#1B365D').setFontColor('#FFFFFF').setFontWeight('bold');
  sheet.getRange('I10:I200').setNumberFormat('$#,##0.00');
  sheet.getRange('N10:N14').setNumberFormat('$#,##0.00');

  sheet.setFrozenRows(9);
  sheet.getRange('B10:K200').setWrap(true).setVerticalAlignment('top');

  const catRule = SpreadsheetApp.newDataValidation().requireValueInList(['Flight', 'Hotel', 'Ground', 'Meeting'], true).build();
  const statRule = SpreadsheetApp.newDataValidation().requireValueInList(['Confirmed', 'Pending', 'Urgent Change'], true).build();
  sheet.getRange('C10:C200').setDataValidation(catRule);
  sheet.getRange('J10:J200').setDataValidation(statRule);

  if (!GmailApp.getUserLabelByName(INPUT_LABEL)) GmailApp.createLabel(INPUT_LABEL);
  if (!GmailApp.getUserLabelByName(PROCESSED_LABEL)) GmailApp.createLabel(PROCESSED_LABEL);

  ss.toast('Hub layout, KPI formulas, and Gmail labels are ready!', '✅ Setup Complete', 5);
}

function promptForApiKey() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt(
    '🔑 Gemini API Key',
    'Create a key at https://aistudio.google.com/apikey and paste the API key here (starts with AIza...):',
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;

  const val = res.getResponseText().trim();
  if (!val) return;
  if (/^https?:\\/\\//i.test(val)) {
    ui.alert('⚠️ That looks like a web link, not a Gemini API key. Open https://aistudio.google.com/apikey, click "Create API key", and paste the key itself.');
    return;
  }

  PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', val);
  ui.alert('✅ API Key saved securely in Script Properties.');
}

function findCandidateThreads_() {
  const seen = {};
  const candidates = [];
  const excludeProcessed = ' -label:"' + PROCESSED_LABEL + '"';

  const labeled = GmailApp.search('label:"' + INPUT_LABEL + '"' + excludeProcessed, 0, 10);
  labeled.forEach(t => {
    seen[t.getId()] = true;
    candidates.push({ thread: t, fromLabel: true });
  });

  const execList = EXECUTIVE_EMAILS
    .split(/[,\\s;]+/)
    .map(s => s.trim().toLowerCase())
    .filter(s => /^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/.test(s));

  if (execList.length > 0) {
    const fromClause = execList.map(e => 'from:' + e).join(' OR ');
    const execThreads = GmailApp.search('in:inbox' + excludeProcessed + ' (' + fromClause + ')', 0, 8);
    execThreads.forEach(t => {
      if (!seen[t.getId()]) {
        seen[t.getId()] = true;
        candidates.push({ thread: t, fromLabel: true });
      }
    });
  }

  if (INTAKE_SCOPE === 'labelAndInbox') {
    const inboxThreads = GmailApp.search('in:inbox' + excludeProcessed + ' ' + INBOX_TRAVEL_QUERY, 0, 6);
    inboxThreads.forEach(t => {
      if (!seen[t.getId()]) {
        seen[t.getId()] = true;
        candidates.push({ thread: t, fromLabel: false });
      }
    });
  }

  return candidates;
}

function processExecutiveBrainDump() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;

  try {
    const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
    if (!apiKey) {
      throw new Error('Missing GEMINI_API_KEY. Run "⚡ Logistics Hub -> 2️⃣ Set Gemini API Key" with a key from https://aistudio.google.com/apikey.');
    }

    const candidates = findCandidateThreads_();
    if (candidates.length === 0) {
      SpreadsheetApp.getActiveSpreadsheet().toast('No unprocessed travel or executive emails found.', 'ℹ️ Queue Empty', 4);
      return;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getTargetSheet_(ss);
    const inputLabel = GmailApp.getUserLabelByName(INPUT_LABEL) || GmailApp.createLabel(INPUT_LABEL);
    const processedLabel = GmailApp.getUserLabelByName(PROCESSED_LABEL) || GmailApp.createLabel(PROCESSED_LABEL);

    const existing = sheet.getRange('B10:K200').getValues();
    let lastIdx = -1;
    let maxTrip = 100;
    const tripContext = [];
    existing.forEach((r, i) => {
      if (r.some(c => String(c || '').trim() !== '')) {
        lastIdx = i;
        const m = String(r[0] || '').match(/TRP-(\\d+)/i);
        if (m) maxTrip = Math.max(maxTrip, parseInt(m[1], 10));
        if (r[0] && tripContext.length < 15) {
          tripContext.push(r[0] + ': ' + r[1] + ' | ' + r[2] + ' | ' + r[4]);
        }
      }
    });

    let nextRow = 10 + lastIdx + 1;
    let nextTripNum = maxTrip + 1;
    let totalAdded = 0;

    candidates.forEach(item => {
      const thread = item.thread;
      const msg = thread.getMessages().pop();
      const plainBody = (msg.getPlainBody() || msg.getBody().replace(/<[^>]+>/g, ' ')).substring(0, 6000);
      const parts = [];
      let calendarNotes = '';

      msg.getAttachments().forEach(att => {
        const type = (att.getContentType() || '').toLowerCase();
        const name = (att.getName() || '').toLowerCase();
        if (att.getSize() > 12 * 1024 * 1024) return;

        if (type === 'application/pdf' || name.endsWith('.pdf') || ['image/png', 'image/jpeg', 'image/webp'].includes(type)) {
          parts.push({ inlineData: { mimeType: type || 'application/pdf', data: Utilities.base64Encode(att.getBytes()) } });
        } else if (type === 'text/calendar' || type === 'application/ics' || name.endsWith('.ics')) {
          calendarNotes += '\\n--- ' + att.getName() + ' ---\\n' + att.getDataAsString().substring(0, 2000);
        }
      });

      const defaultTripId = 'TRP-' + nextTripNum;
      const relevanceRule = !item.fromLabel
        ? '\\nIf this email is NOT a flight, hotel, ground transport, travel receipt, itinerary, or meeting request, return {"trip_id":"' + defaultTripId + '","bookings":[],"confirmation_reply":""}.'
        : '';
      const prompt = 'Extract every Flight, Hotel, Ground, and Meeting booking from this email/attachments as JSON: ' +
        '{"trip_id":"' + defaultTripId + '","bookings":[{"category":"Flight|Hotel|Ground|Meeting","date":"YYYY-MM-DD","time_tz":"...","route_location":"...","provider_carrier":"...","confirmation_number":"...","cost":0,"status":"Confirmed|Pending|Urgent Change","action_notes":"..."}],"confirmation_reply":"..."}' +
        relevanceRule +
        '\\nExisting Trips:\\n' + (tripContext.join('\\n') || 'None') +
        '\\nFrom: ' + msg.getFrom() + '\\nSubject: ' + msg.getSubject() + '\\nBody:\\n' + plainBody + calendarNotes;

      parts.unshift({ text: prompt });
      const data = callGeminiWithFallback_(apiKey, parts);
      const bookings = data.bookings || [];
      if (bookings.length === 0) return;

      const tripId = data.trip_id || defaultTripId;
      if (tripId === defaultTripId) nextTripNum++;

      const threadUrl = 'https://mail.google.com/mail/u/0/#inbox/' + thread.getId();
      const rows = bookings.map(b => [
        tripId,
        b.category || 'Flight',
        b.date || 'TBD',
        b.time_tz || 'TBD',
        b.route_location || '',
        b.provider_carrier || '',
        b.confirmation_number || 'TBD',
        parseFloat(String(b.cost || 0).replace(/[^0-9.-]/g, '')) || 0,
        b.status || 'Pending',
        b.action_notes || ''
      ]);

      if (rows.length > 0) {
        sheet.getRange(nextRow, 2, rows.length, 10).setValues(rows);
        for (let r = 0; r < rows.length; r++) {
          const link = SpreadsheetApp.newRichTextValue().setText('Open Thread ↗').setLinkUrl(threadUrl).build();
          sheet.getRange(nextRow + r, 17).setRichTextValue(link);
        }
        nextRow += rows.length;
        totalAdded += rows.length;
      }

      if (data.confirmation_reply) thread.createDraftReply(data.confirmation_reply);
      thread.addLabel(inputLabel);
      thread.addLabel(processedLabel);
      if (AUTO_MOVE_FROM_INBOX) thread.moveToArchive();
    });

    ss.toast('Added ' + totalAdded + ' booking row(s), staged Gmail draft replies, and labeled processed threads.', '✅ Triage Complete', 5);
  } finally {
    lock.releaseLock();
  }
}

function callGeminiWithFallback_(apiKey, parts) {
  let lastError = 'Unknown error';
  for (let i = 0; i < GEMINI_MODELS.length; i++) {
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODELS[i] + ':generateContent?key=' + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: JSON.stringify({ contents: [{ role: 'user', parts: parts }], generationConfig: { responseMimeType: 'application/json' } })
    });
    if (res.getResponseCode() !== 200) {
      lastError = GEMINI_MODELS[i] + ' (' + res.getResponseCode() + '): ' + res.getContentText().slice(0, 220);
      continue;
    }
    const raw = JSON.parse(res.getContentText());
    const candidateParts = (raw.candidates && raw.candidates[0] && raw.candidates[0].content && raw.candidates[0].content.parts) || [];
    const textPart = candidateParts.filter(p => !p.thought && typeof p.text === 'string').pop();
    if (!textPart) {
      lastError = GEMINI_MODELS[i] + ': Empty Gemini response';
      continue;
    }
    return JSON.parse(textPart.text.replace(/^\`\`\`(?:json)?\\s*/i, '').replace(/\\s*\`\`\`$/i, '').trim());
  }
  throw new Error('Gemini API call failed (' + lastError + '). Verify your key from https://aistudio.google.com/apikey.');
}

function enableAutoTrigger() {
  disableAutoTriggers(true);
  ScriptApp.newTrigger('processExecutiveBrainDump').timeBased().everyMinutes(1).create();
  SpreadsheetApp.getActiveSpreadsheet().toast('24/7 Cloud Trigger active (runs every 1 minute).', '🚀 Auto-Triage ON', 5);
}

function disableAutoTriggers(silent) {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'processExecutiveBrainDump') ScriptApp.deleteTrigger(t);
  });
  if (!silent) SpreadsheetApp.getActiveSpreadsheet().toast('Auto triggers stopped.', '🛑 Stopped', 4);
}
`;
}

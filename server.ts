import 'dotenv/config';
import express, { type NextFunction, type Request, type Response } from 'express';
import fs from 'fs';
import path from 'path';
import { createServer as createViteServer } from 'vite';
import {
  autoCategorizeGmailThreads,
  getBrainDumpQueue,
  getGmailProfile,
  getHubRows,
  runAiTriage,
  sendGmailDraftAndMarkApproved,
  sendSampleExecutiveEmail,
  setupHubWorkspace,
  updateGmailDraft,
  updateSheetRowStatus,
} from './server/workspaceApi.ts';
import { STATUS_OPTIONS, type BookingStatus, type IntakeScope } from './src/types/logistics.ts';

const ID_PATTERN = /^[a-zA-Z0-9_-]{8,140}$/;

interface AuthedRequest extends Request {
  accessToken?: string;
}

function requireBearerToken(req: AuthedRequest, res: Response, next: NextFunction) {
  const headerToken = req.headers['x-workspace-access-token'];
  const auth = req.headers.authorization;
  let token = '';

  if (typeof headerToken === 'string' && headerToken.trim()) {
    token = headerToken.trim();
  } else if (auth && auth.startsWith('Bearer ')) {
    token = auth.slice(7).trim();
  }

  if (!token) {
    res.status(401).json({ error: 'Missing Google Workspace access token.' });
    return;
  }
  if (token.length < 20) {
    res.status(401).json({ error: 'Invalid Google Workspace access token.' });
    return;
  }
  req.accessToken = token;
  next();
}

function handleApiError(err: unknown, res: Response) {
  const status =
    typeof err === 'object' && err !== null && 'status' in err && typeof err.status === 'number'
      ? err.status
      : 500;
  const message = err instanceof Error ? err.message : 'Unexpected server error';
  res.status(status >= 400 && status < 600 ? status : 500).json({ error: message });
}

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '2mb' }));

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  // Verify Google session & profile
  app.get('/api/workspace/profile', requireBearerToken, async (req: AuthedRequest, res) => {
    try {
      const profile = await getGmailProfile(req.accessToken!);
      res.json(profile);
    } catch (err) {
      handleApiError(err, res);
    }
  });

  // Step 1: Setup Google Sheet & Gmail Labels
  app.post('/api/workspace/setup', requireBearerToken, async (req: AuthedRequest, res) => {
    try {
      const existingId =
        typeof req.body?.spreadsheetId === 'string' ? req.body.spreadsheetId.trim() : undefined;
      if (existingId && !ID_PATTERN.test(existingId)) {
        res.status(400).json({ error: 'Invalid Google Spreadsheet ID format.' });
        return;
      }
      const seedTemplate = req.body?.seedTemplate === true;
      const sheetGid =
        typeof req.body?.sheetGid === 'number' &&
        Number.isSafeInteger(req.body.sheetGid) &&
        req.body.sheetGid >= 0
          ? req.body.sheetGid
          : undefined;
      const inputLabel =
        typeof req.body?.inputLabel === 'string' ? req.body.inputLabel : undefined;
      const processedLabel =
        typeof req.body?.processedLabel === 'string' ? req.body.processedLabel : undefined;
      const sheetName = typeof req.body?.sheetName === 'string' ? req.body.sheetName : undefined;
      const result = await setupHubWorkspace(req.accessToken!, {
        existingSpreadsheetId: existingId || undefined,
        sheetGid,
        seedTemplate,
        inputLabel,
        processedLabel,
        sheetName,
      });
      res.json(result);
    } catch (err) {
      handleApiError(err, res);
    }
  });

  // Step 3 (from Apps Script): Send realistic Flight Receipt PDF + executive brain-dump email
  app.post('/api/gmail/send-sample', requireBearerToken, async (req: AuthedRequest, res) => {
    try {
      const subject = typeof req.body?.subject === 'string' ? req.body.subject : undefined;
      const body = typeof req.body?.body === 'string' ? req.body.body : undefined;
      const autoLabel = req.body?.autoLabel !== false;
      const inputLabel =
        typeof req.body?.inputLabel === 'string' ? req.body.inputLabel : undefined;
      const result = await sendSampleExecutiveEmail(req.accessToken!, {
        subject,
        body,
        autoLabel,
        inputLabel,
      });
      res.json(result);
    } catch (err) {
      handleApiError(err, res);
    }
  });

  // Queue inspection: unprocessed Gmail threads matching inputLabel (and optional inbox travel scan)
  app.get('/api/gmail/queue', requireBearerToken, async (req: AuthedRequest, res) => {
    try {
      const inputLabel =
        typeof req.query?.inputLabel === 'string' ? req.query.inputLabel : undefined;
      const processedLabel =
        typeof req.query?.processedLabel === 'string' ? req.query.processedLabel : undefined;
      const intakeScope: IntakeScope =
        req.query?.intakeScope === 'labelOnly' ? 'labelOnly' : 'labelAndInbox';
      const executiveEmails =
        typeof req.query?.executiveEmails === 'string'
          ? req.query.executiveEmails.slice(0, 500)
          : undefined;
      const queue = await getBrainDumpQueue(req.accessToken!, {
        inputLabel,
        processedLabel,
        intakeScope,
        executiveEmails,
      });
      res.json({ queue });
    } catch (err) {
      handleApiError(err, res);
    }
  });

  // Read-only automatic Gmail scan + Gemini categorization for dashboard categories
  app.post('/api/gmail/auto-categorize', requireBearerToken, async (req: AuthedRequest, res) => {
    try {
      const inputLabel =
        typeof req.body?.inputLabel === 'string' ? req.body.inputLabel : undefined;
      const processedLabel =
        typeof req.body?.processedLabel === 'string' ? req.body.processedLabel : undefined;
      const intakeScope: IntakeScope =
        req.body?.intakeScope === 'labelOnly' ? 'labelOnly' : 'labelAndInbox';
      const executiveEmails =
        typeof req.body?.executiveEmails === 'string'
          ? req.body.executiveEmails.slice(0, 500)
          : undefined;
      const skipThreadIds = Array.isArray(req.body?.skipThreadIds)
        ? req.body.skipThreadIds.filter(
            (id: unknown): id is string => typeof id === 'string' && ID_PATTERN.test(id)
          )
        : [];
      const existingTripsContext =
        typeof req.body?.existingTripsContext === 'string'
          ? req.body.existingTripsContext.slice(0, 2000)
          : undefined;
      const startTripNum =
        typeof req.body?.startTripNum === 'number' && Number.isFinite(req.body.startTripNum)
          ? Math.max(101, Math.floor(req.body.startTripNum))
          : 101;

      const result = await autoCategorizeGmailThreads(req.accessToken!, {
        inputLabel,
        processedLabel,
        intakeScope,
        executiveEmails,
        skipThreadIds,
        existingTripsContext,
        startTripNum,
      });
      res.json(result);
    } catch (err) {
      handleApiError(err, res);
    }
  });

  // Step 4: Run Gemini Multimodal AI Triage -> Append to Sheet -> Stage Gmail Draft -> Label Processed
  app.post('/api/triage/run', requireBearerToken, async (req: AuthedRequest, res) => {
    try {
      const spreadsheetId =
        typeof req.body?.spreadsheetId === 'string' ? req.body.spreadsheetId.trim() : '';
      if (!ID_PATTERN.test(spreadsheetId)) {
        res.status(400).json({ error: 'A valid connected Spreadsheet ID is required.' });
        return;
      }
      const inputLabel =
        typeof req.body?.inputLabel === 'string' ? req.body.inputLabel : undefined;
      const processedLabel =
        typeof req.body?.processedLabel === 'string' ? req.body.processedLabel : undefined;
      const sheetName = typeof req.body?.sheetName === 'string' ? req.body.sheetName : undefined;
      const intakeScope: IntakeScope =
        req.body?.intakeScope === 'labelOnly' ? 'labelOnly' : 'labelAndInbox';
      const executiveEmails =
        typeof req.body?.executiveEmails === 'string'
          ? req.body.executiveEmails.slice(0, 500)
          : undefined;
      const autoMoveFromInbox = req.body?.autoMoveFromInbox === true;
      const threadIds = Array.isArray(req.body?.threadIds)
        ? req.body.threadIds.filter(
            (id: unknown): id is string => typeof id === 'string' && ID_PATTERN.test(id)
          )
        : undefined;
      const result = await runAiTriage(req.accessToken!, spreadsheetId, {
        inputLabel,
        processedLabel,
        sheetName,
        intakeScope,
        executiveEmails,
        autoMoveFromInbox,
        threadIds: threadIds && threadIds.length > 0 ? threadIds : undefined,
      });
      res.json(result);
    } catch (err) {
      handleApiError(err, res);
    }
  });

  // Read live rows from connected Google Sheet + matched Gmail Drafts
  app.get('/api/sheets/:spreadsheetId/rows', requireBearerToken, async (req: AuthedRequest, res) => {
    try {
      const spreadsheetId = String(req.params.spreadsheetId ?? '').trim();
      if (!ID_PATTERN.test(spreadsheetId)) {
        res.status(400).json({ error: 'Invalid Google Spreadsheet ID.' });
        return;
      }
      const sheetName = typeof req.query?.sheetName === 'string' ? req.query.sheetName : undefined;
      const rows = await getHubRows(req.accessToken!, spreadsheetId, { sheetName });
      res.json({ rows });
    } catch (err) {
      handleApiError(err, res);
    }
  });

  // Update Status column in Google Sheet (PATCH + POST alias for proxy compatibility)
  const handleUpdateRowStatus = async (req: AuthedRequest, res: Response) => {
    try {
      const spreadsheetId = String(req.params.spreadsheetId ?? '').trim();
      const rowNumber = Number(req.params.rowNumber);
      const status = req.body?.status as BookingStatus;
      const sheetName = typeof req.body?.sheetName === 'string' ? req.body.sheetName : undefined;

      if (!ID_PATTERN.test(spreadsheetId)) {
        res.status(400).json({ error: 'Invalid Google Spreadsheet ID.' });
        return;
      }
      if (!Number.isInteger(rowNumber) || rowNumber < 10 || rowNumber > 1000) {
        res.status(400).json({ error: 'Invalid sheet row number (must be >= 10).' });
        return;
      }
      if (!STATUS_OPTIONS.includes(status)) {
        res.status(400).json({ error: 'Invalid status value.' });
        return;
      }

      await updateSheetRowStatus(req.accessToken!, spreadsheetId, rowNumber, status, {
        sheetName,
      });
      res.json({ ok: true, rowNumber, status });
    } catch (err) {
      handleApiError(err, res);
    }
  };
  app.patch('/api/sheets/:spreadsheetId/rows/:rowNumber/status', requireBearerToken, handleUpdateRowStatus);
  app.post('/api/sheets/:spreadsheetId/rows/:rowNumber/status', requireBearerToken, handleUpdateRowStatus);

  // Save edited Gmail Draft (PUT + POST alias for proxy compatibility)
  const handleSaveDraft = async (req: AuthedRequest, res: Response) => {
    try {
      const draftId = String(req.params.draftId ?? '').trim();
      const threadId = typeof req.body?.threadId === 'string' ? req.body.threadId.trim() : '';
      const to = typeof req.body?.to === 'string' ? req.body.to.trim() : '';
      const subject = typeof req.body?.subject === 'string' ? req.body.subject.trim() : '';
      const body = typeof req.body?.body === 'string' ? req.body.body : '';

      if (!ID_PATTERN.test(draftId) || !ID_PATTERN.test(threadId) || !to || !body.trim()) {
        res.status(400).json({ error: 'Valid draftId, threadId, recipient, and body are required.' });
        return;
      }

      const updated = await updateGmailDraft(req.accessToken!, {
        draftId,
        threadId,
        to,
        subject: subject || 'Re: Executive Logistics Confirmation',
        body,
      });
      res.json(updated);
    } catch (err) {
      handleApiError(err, res);
    }
  };
  app.put('/api/gmail/drafts/:draftId', requireBearerToken, handleSaveDraft);
  app.post('/api/gmail/drafts/:draftId/update', requireBearerToken, handleSaveDraft);

  // Approve & Send Gmail Draft + batch-confirm linked Pending rows in Google Sheet
  app.post('/api/gmail/drafts/:draftId/send', requireBearerToken, async (req: AuthedRequest, res) => {
    try {
      const draftId = String(req.params.draftId ?? '').trim();
      const spreadsheetId =
        typeof req.body?.spreadsheetId === 'string' ? req.body.spreadsheetId.trim() : '';
      const sheetName = typeof req.body?.sheetName === 'string' ? req.body.sheetName : undefined;

      const rawList = Array.isArray(req.body?.rowNumbers)
        ? req.body.rowNumbers
        : req.body?.rowNumber !== undefined
          ? [req.body.rowNumber]
          : [];
      const rowNumbers = rawList
        .map((n: unknown) => Number(n))
        .filter((n: number) => Number.isInteger(n) && n >= 10 && n <= 1000);

      if (!ID_PATTERN.test(draftId) || !ID_PATTERN.test(spreadsheetId)) {
        res.status(400).json({ error: 'Valid draftId and spreadsheetId are required.' });
        return;
      }

      const result = await sendGmailDraftAndMarkApproved(req.accessToken!, {
        draftId,
        spreadsheetId,
        rowNumbers,
        sheetName,
        threadId: typeof req.body?.threadId === 'string' ? req.body.threadId.trim() : null,
        to: typeof req.body?.to === 'string' ? req.body.to.trim() : null,
        subject: typeof req.body?.subject === 'string' ? req.body.subject.trim() : null,
        editedBody: typeof req.body?.editedBody === 'string' ? req.body.editedBody : null,
      });

      res.json(result);
    } catch (err) {
      handleApiError(err, res);
    }
  });

  const isProd = process.env.NODE_ENV === 'production';
  if (!isProd) {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('/{*splat}', (_req, res) => {
      const indexFile = path.join(distDir, 'index.html');
      if (fs.existsSync(indexFile)) {
        res.sendFile(indexFile);
      } else {
        res.status(404).send('Build output not found.');
      }
    });
  }

  const port = Number(process.env.PORT) || 3000;
  app.listen(port, '0.0.0.0', () => {
    console.log(`Executive Travel & Logistics Hub listening on http://0.0.0.0:${port}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});

import 'dotenv/config';
import crypto from 'node:crypto';
import path from 'node:path';
import cookieParser from 'cookie-parser';
import express from 'express';
import multer from 'multer';
import { createServer as createViteServer } from 'vite';
import {
  type AuthenticatedRequest,
  getOrCreateDemoUser,
  hashPassword,
  requireAuth,
  sanitizePublicUser,
  signAuthToken,
  verifyPassword,
} from './server/auth.ts';
import {
  clearUserLabRuns,
  deleteUserTask,
  findUserByEmail,
  getDatabaseStatus,
  getUserIntegration,
  initDatabase,
  insertUser,
  insertUserDocument,
  insertUserMeeting,
  insertUserTask,
  listUserConversations,
  listUserDocuments,
  listUserLabRuns,
  listUserMeetings,
  listUserTasks,
  saveUserConversation,
  saveUserLabRun,
  updateUserTask,
} from './server/db.ts';
import {
  generatePlainCompletion,
  isGroqConfigured,
  runStatelessVsMemoryComparison,
  runWorkspaceAgent,
} from './server/groqAgent.ts';
import {
  getHindsightBaseUrl,
  getUserBankId,
  getUserMemoryStats,
  invalidateMemory,
  isHindsightConfigured,
  listAllUserMemories,
  recallUserMemories,
  reflectOnUserMemories,
  retainUserMemory,
} from './server/hindsight.ts';
import {
  MS_STATE_COOKIE_NAME,
  createMicrosoftAuthUrl,
  disconnectMicrosoft,
  fetchOutlookMessages,
  getRedirectUri,
  handleMicrosoftCallback,
  isMicrosoftOAuthConfigured,
  renderOAuthCallbackHtml,
  sendOutlookEmail,
} from './server/microsoftOAuth.ts';
import {
  analyzeSpreadsheetBuffer,
  extractTextFromUploadedFile,
  generateExcelReportBuffer,
  generatePowerPointBuffer,
  generateWordDocxBuffer,
  type SlideSpec,
} from './server/officeFiles.ts';
import type { ChatMessage, ConversationRecord } from './server/types.ts';

const ALLOWED_EXTENSIONS = new Set(['.docx', '.txt', '.md', '.csv', '.xlsx', '.xls', '.vtt', '.json']);

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 10 * 1024 * 1024 },
  fileFilter: (_req, file, cb) => {
    const ext = path.extname(file.originalname || '').toLowerCase();
    if (!ALLOWED_EXTENSIONS.has(ext)) {
      cb(new Error(`Unsupported file type (${ext}). Allowed: DOCX, XLSX, CSV, TXT, MD, VTT.`));
      return;
    }
    cb(null, true);
  },
});

const app = express();
app.set('trust proxy', 1);
app.use(express.json({ limit: '4mb' }));
app.use(cookieParser());

// Health & System Capabilities
app.get('/api/health', async (_req, res) => {
  const dbStatus = await initDatabase();
  res.json({
    ok: true,
    database: dbStatus.mode,
    hindsightConfigured: isHindsightConfigured(),
    groqConfigured: isGroqConfigured(),
    microsoftConfigured: isMicrosoftOAuthConfigured(),
  });
});

app.get('/api/system/capabilities', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const dbStatus = getDatabaseStatus();
  const msIntegration = await getUserIntegration(user.userId, 'microsoft');

  res.json({
    hindsight: {
      connected: isHindsightConfigured(),
      baseUrl: getHindsightBaseUrl(),
      bankId: getUserBankId(user.userId),
      mode: isHindsightConfigured() ? 'hindsight-live' : 'sandbox-demo',
    },
    groq: {
      connected: isGroqConfigured(),
      model: process.env['GROQ_MODEL']?.trim() || 'openai/gpt-oss-120b',
    },
    database: dbStatus,
    microsoft: {
      oauthConfigured: isMicrosoftOAuthConfigured(),
      connected: msIntegration?.connectionStatus === 'connected',
      accountEmail: msIntegration?.accountEmail || null,
      accountName: msIntegration?.accountName || null,
      redirectUri: getRedirectUri(),
    },
  });
});

// Authentication
app.post('/api/auth/register', async (req, res) => {
  const name = typeof req.body?.name === 'string' ? req.body.name.trim() : '';
  const email = typeof req.body?.email === 'string' ? req.body.email.trim().toLowerCase() : '';
  const password = typeof req.body?.password === 'string' ? req.body.password : '';

  if (!name || name.length < 2) {
    res.status(400).json({ error: 'Please provide your full name (at least 2 characters).' });
    return;
  }
  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    res.status(400).json({ error: 'Please provide a valid work email address.' });
    return;
  }
  if (!password || password.length < 8) {
    res.status(400).json({ error: 'Password must be at least 8 characters long.' });
    return;
  }

  const existing = await findUserByEmail(email);
  if (existing) {
    res.status(409).json({ error: 'An account with this email already exists.' });
    return;
  }

  const user = {
    userId: `usr_${crypto.randomUUID().replace(/-/g, '').slice(0, 12)}`,
    name,
    email,
    passwordHash: hashPassword(password),
    role: 'user' as const,
    createdAt: new Date().toISOString(),
  };

  await insertUser(user);
  const token = signAuthToken(user);
  res.status(201).json({ token, user: sanitizePublicUser(user) });
});

app.post('/api/auth/login', async (req, res) => {
  const email = typeof req.body?.email === 'string' ? req.body.email.trim().toLowerCase() : '';
  const password = typeof req.body?.password === 'string' ? req.body.password : '';

  if (!email || !password) {
    res.status(400).json({ error: 'Email and password are required.' });
    return;
  }

  const user = await findUserByEmail(email);
  if (!user || !verifyPassword(password, user.passwordHash)) {
    res.status(401).json({ error: 'Invalid email or password.' });
    return;
  }

  const token = signAuthToken(user);
  res.json({ token, user: sanitizePublicUser(user) });
});

app.post('/api/auth/demo', async (_req, res) => {
  const user = await getOrCreateDemoUser();
  const token = signAuthToken(user);
  res.json({ token, user: sanitizePublicUser(user) });
});

app.get('/api/auth/me', requireAuth, (req: AuthenticatedRequest, res) => {
  res.json({ user: sanitizePublicUser(req.authUser!) });
});

// Memory (Hindsight SDK)
app.post('/api/memory/retain', requireAuth, async (req: AuthenticatedRequest, res) => {
  const content = typeof req.body?.content === 'string' ? req.body.content.trim() : '';
  const context = typeof req.body?.context === 'string' ? req.body.context.trim() : undefined;
  const category = typeof req.body?.category === 'string' ? req.body.category : 'work';

  if (!content || content.length < 3) {
    res.status(400).json({ error: 'Memory content must be at least 3 characters.' });
    return;
  }

  const result = await retainUserMemory(req.authUser!.userId, content, {
    context,
    category: category as 'preference' | 'work' | 'meeting_decision' | 'document_feedback' | 'email_context' | 'task',
  });
  res.json(result);
});

app.post('/api/memory/recall', requireAuth, async (req: AuthenticatedRequest, res) => {
  const query = typeof req.body?.query === 'string' ? req.body.query.trim() : '';
  const limit = typeof req.body?.limit === 'number' ? Math.min(25, Math.max(1, req.body.limit)) : 8;
  if (!query) {
    res.status(400).json({ error: 'Recall query is required.' });
    return;
  }

  const result = await recallUserMemories(req.authUser!.userId, query, { limit });
  res.json(result);
});

app.post('/api/memory/reflect', requireAuth, async (req: AuthenticatedRequest, res) => {
  const query = typeof req.body?.query === 'string' ? req.body.query.trim() : '';
  if (!query) {
    res.status(400).json({ error: 'Reflection query is required.' });
    return;
  }
  const result = await reflectOnUserMemories(req.authUser!.userId, query);
  res.json(result);
});

app.get('/api/memory/list', requireAuth, async (req: AuthenticatedRequest, res) => {
  const type = typeof req.query['type'] === 'string' ? req.query['type'] : undefined;
  const q = typeof req.query['q'] === 'string' ? req.query['q'] : undefined;
  const result = await listAllUserMemories(req.authUser!.userId, { type, q });
  res.json(result);
});

app.get('/api/memory/stats', requireAuth, async (req: AuthenticatedRequest, res) => {
  const stats = await getUserMemoryStats(req.authUser!.userId);
  res.json(stats);
});

app.delete('/api/memory/:id', requireAuth, async (req: AuthenticatedRequest, res) => {
  const memoryId = String(req.params['id'] || '');
  if (!memoryId) {
    res.status(400).json({ error: 'Memory ID required.' });
    return;
  }
  const result = await invalidateMemory(req.authUser!.userId, memoryId);
  if (!result.ok) {
    res.status(400).json({ error: result.error || 'Could not remove memory.' });
    return;
  }
  res.json(result);
});

// AI Workspace Chat & Generation
app.get('/api/ai/conversations', requireAuth, async (req: AuthenticatedRequest, res) => {
  const conversations = await listUserConversations(req.authUser!.userId);
  res.json({ conversations });
});

app.post('/api/ai/chat', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const message = typeof req.body?.message === 'string' ? req.body.message.trim() : '';
  const conversationId =
    typeof req.body?.conversationId === 'string' && req.body.conversationId.trim()
      ? req.body.conversationId.trim()
      : `conv_${crypto.randomUUID().slice(0, 8)}`;
  const additionalContext =
    typeof req.body?.additionalContext === 'string' ? req.body.additionalContext.slice(0, 12000) : undefined;

  if (!message) {
    res.status(400).json({ error: 'Message cannot be empty.' });
    return;
  }

  const allConvs = await listUserConversations(user.userId);
  const existingConv = allConvs.find((c) => c.conversationId === conversationId);
  const history = (existingConv?.messages || []).map((m) => ({
    role: m.role,
    content: m.content,
  }));

  try {
    const agentOut = await runWorkspaceAgent({
      userId: user.userId,
      userName: user.name,
      prompt: message,
      history,
      additionalContext,
    });

    const now = new Date().toISOString();
    const userMsg: ChatMessage = {
      id: `msg_${crypto.randomUUID().slice(0, 8)}`,
      role: 'user',
      content: message,
      timestamp: now,
    };
    const assistantMsg: ChatMessage = {
      id: `msg_${crypto.randomUUID().slice(0, 8)}`,
      role: 'assistant',
      content: agentOut.reply,
      timestamp: new Date().toISOString(),
      category: agentOut.category,
      memoryTrace: agentOut.memoryTrace,
      suggestedFollowUps: agentOut.suggestedFollowUps,
      pendingConfirmation: agentOut.pendingConfirmation,
    };

    const conv: ConversationRecord = {
      conversationId,
      userId: user.userId,
      title: existingConv?.title || message.slice(0, 52),
      messages: [...(existingConv?.messages || []), userMsg, assistantMsg],
      createdAt: existingConv?.createdAt || now,
      updatedAt: new Date().toISOString(),
    };
    await saveUserConversation(conv);

    res.json({
      conversationId,
      assistantMessage: assistantMsg,
      modelUsed: agentOut.modelUsed,
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'AI agent failed';
    res.status(500).json({ error: msg });
  }
});

app.post('/api/ai/summarize', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const content = typeof req.body?.content === 'string' ? req.body.content.trim() : '';
  const style = typeof req.body?.style === 'string' ? req.body.style.trim() : 'executive';
  if (!content) {
    res.status(400).json({ error: 'Content to summarize is required.' });
    return;
  }

  const recalled = await recallUserMemories(user.userId, `document summary formatting preferences ${style}`, {
    limit: 5,
  });
  const memoryHint = recalled.results.map((r) => r.text).join('\n');

  const fallback = `### Executive Summary (${recalled.results.length} Memory Rules Applied)\n\n- **Core Takeaway:** ${content.slice(0, 180)}...\n- **Formatting Applied:** ${memoryHint || 'Standard concise bullet format'}\n- **Key Next Step:** Review extracted highlights and convert action items into tracked tasks.`;

  const { content: summary, modelUsed } = await generatePlainCompletion(
    `You summarize workplace documents for ${user.name}. Always apply recalled user formatting preferences:\n${memoryHint || 'Concise executive bullet points.'}`,
    `Summarize the following content (${style} mode):\n\n${content.slice(0, 14000)}`,
    fallback,
  );

  res.json({
    summary,
    recalledMemories: recalled.results,
    engine: recalled.engine,
    modelUsed,
  });
});

app.post('/api/ai/generate-report', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const topic = typeof req.body?.topic === 'string' ? req.body.topic.trim() : '';
  const sourceText = typeof req.body?.sourceText === 'string' ? req.body.sourceText.trim() : '';
  if (!topic) {
    res.status(400).json({ error: 'Report topic is required.' });
    return;
  }

  const out = await runWorkspaceAgent({
    userId: user.userId,
    userName: user.name,
    prompt: `Prepare a ${topic}`,
    additionalContext: sourceText || undefined,
  });

  res.json({
    report: out.reply,
    memoryTrace: out.memoryTrace,
    modelUsed: out.modelUsed,
  });
});

// Memory Evolution Lab (Hackathon Showcase)
app.get('/api/lab/runs', requireAuth, async (req: AuthenticatedRequest, res) => {
  const runs = await listUserLabRuns(req.authUser!.userId);
  res.json({ runs });
});

app.post('/api/lab/run-step', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const prompt = typeof req.body?.prompt === 'string' ? req.body.prompt.trim() : '';
  const stepNumber = typeof req.body?.stepNumber === 'number' ? req.body.stepNumber : 1;
  if (!prompt) {
    res.status(400).json({ error: 'Prompt is required.' });
    return;
  }

  const comparison = await runStatelessVsMemoryComparison({
    userId: user.userId,
    userName: user.name,
    prompt,
  });

  const run = {
    runId: `lab_${crypto.randomUUID().slice(0, 8)}`,
    userId: user.userId,
    stepNumber,
    prompt,
    statelessResponse: comparison.statelessResponse,
    memoryEnabledResponse: comparison.memoryEnabledResponse,
    memoryTrace: comparison.memoryTrace,
    timestamp: new Date().toISOString(),
  };

  await saveUserLabRun(run);
  res.json({ run, modelUsed: comparison.modelUsed });
});

app.post('/api/lab/reset', requireAuth, async (req: AuthenticatedRequest, res) => {
  await clearUserLabRuns(req.authUser!.userId);
  res.json({ ok: true });
});

// Documents & Word Intelligence
app.get('/api/documents', requireAuth, async (req: AuthenticatedRequest, res) => {
  const documents = await listUserDocuments(req.authUser!.userId);
  res.json({ documents });
});

app.post(
  '/api/documents/upload',
  requireAuth,
  upload.single('file'),
  async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    if (!req.file) {
      res.status(400).json({ error: 'No file uploaded.' });
      return;
    }

    try {
      const { text, fileKind } = await extractTextFromUploadedFile(
        req.file.buffer,
        req.file.originalname,
      );
      const docType =
        fileKind === 'word' ? 'word' : fileKind === 'excel' ? 'excel' : 'text';

      const docId = `doc_${crypto.randomUUID().slice(0, 8)}`;
      const fallbackSummary = `Uploaded ${req.file.originalname} (${text.length} characters extracted). Ready for AI querying and reporting.`;
      const { content: summary } = await generatePlainCompletion(
        'Summarize this uploaded document into 3 crisp bullet points covering key entities, metrics, and deadlines.',
        text.slice(0, 10000),
        fallbackSummary,
      );

      const record = {
        documentId: docId,
        userId: user.userId,
        filename: req.file.originalname,
        documentType: docType as 'word' | 'excel' | 'text',
        uploadDate: new Date().toISOString(),
        processingStatus: 'ready' as const,
        extractedSummary: summary,
        rawPreview: text.slice(0, 4000),
      };
      await insertUserDocument(record);

      // Retain document highlights in Hindsight
      await retainUserMemory(
        user.userId,
        `Uploaded document "${req.file.originalname}": ${summary.slice(0, 500)}`,
        {
          context: `Document Upload (${docType})`,
          category: 'work',
          tags: [`doc:${docId}`],
        },
      );

      res.json({ document: record, extractedText: text.slice(0, 15000) });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'File processing failed' });
    }
  },
);

app.post('/api/documents/analyze', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const content = typeof req.body?.content === 'string' ? req.body.content.trim() : '';
  const instruction = typeof req.body?.instruction === 'string' ? req.body.instruction.trim() : 'Summarize and rewrite professionally';
  if (!content) {
    res.status(400).json({ error: 'Document content is required.' });
    return;
  }

  const out = await runWorkspaceAgent({
    userId: user.userId,
    userName: user.name,
    prompt: `${instruction}`,
    additionalContext: content,
  });

  res.json({
    result: out.reply,
    memoryTrace: out.memoryTrace,
    modelUsed: out.modelUsed,
  });
});

app.post('/api/word/generate-docx', requireAuth, async (req: AuthenticatedRequest, res) => {
  const title = typeof req.body?.title === 'string' && req.body.title.trim() ? req.body.title.trim() : 'OfficeMemory Report';
  const subtitle = typeof req.body?.subtitle === 'string' ? req.body.subtitle.trim() : `Prepared by OfficeMemory AI · ${new Date().toISOString().slice(0, 10)}`;
  const contentMarkdown = typeof req.body?.content === 'string' ? req.body.content : '';

  if (!contentMarkdown.trim()) {
    res.status(400).json({ error: 'Document content is required to generate DOCX.' });
    return;
  }

  const buffer = await generateWordDocxBuffer({ title, subtitle, contentMarkdown });
  const safeName = title.toLowerCase().replace(/[^a-z0-9]+/g, '-').slice(0, 48) || 'report';
  res.setHeader(
    'Content-Type',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  );
  res.setHeader('Content-Disposition', `attachment; filename="${safeName}.docx"`);
  res.send(buffer);
});

// Excel Intelligence
app.post(
  '/api/excel/analyze',
  requireAuth,
  upload.single('file'),
  async (req: AuthenticatedRequest, res) => {
    const user = req.authUser!;
    let buffer: Buffer | null = null;
    let filename = 'sample_quarterly_metrics.csv';

    if (req.file) {
      buffer = req.file.buffer;
      filename = req.file.originalname;
    } else if (typeof req.body?.csvText === 'string' && req.body.csvText.trim()) {
      buffer = Buffer.from(req.body.csvText, 'utf8');
      filename = typeof req.body?.filename === 'string' ? req.body.filename : 'spreadsheet_data.csv';
    }

    if (!buffer) {
      res.status(400).json({ error: 'Upload an XLSX/CSV file or provide spreadsheet data.' });
      return;
    }

    try {
      const analysis = analyzeSpreadsheetBuffer(buffer);
      const recalled = await recallUserMemories(
        user.userId,
        'excel spreadsheet formatting chart metrics preference',
        { limit: 5 },
      );

      const fallbackNarrative = `Analyzed **${filename}** (${analysis.rowCount} rows across ${analysis.columnCount} columns).\n\n- **Numeric Metrics:** ${analysis.numericColumns.join(', ') || 'None'}\n- **Data Quality:** ${analysis.anomalies.length > 0 ? analysis.anomalies.join(' ') : 'No missing or inconsistent values detected.'}\n- **Recalled Preferences:** ${recalled.results.map((r) => r.text).join('; ') || 'Default executive variance layout.'}`;

      const { content: aiSummary, modelUsed } = await generatePlainCompletion(
        `You are an Excel Intelligence analyst for ${user.name}. Apply recalled formatting/chart preferences:\n${recalled.results.map((r) => r.text).join('\n')}`,
        `Analyze this spreadsheet summary:\nColumns: ${JSON.stringify(analysis.columns)}\nAnomalies: ${JSON.stringify(analysis.anomalies)}\nFirst 5 rows: ${JSON.stringify(analysis.previewRows.slice(0, 5))}`,
        fallbackNarrative,
      );

      await insertUserDocument({
        documentId: `xls_${crypto.randomUUID().slice(0, 8)}`,
        userId: user.userId,
        filename,
        documentType: 'excel',
        uploadDate: new Date().toISOString(),
        processingStatus: 'ready',
        extractedSummary: aiSummary.slice(0, 400),
        rawPreview: JSON.stringify(analysis.previewRows.slice(0, 5)),
      });

      await retainUserMemory(
        user.userId,
        `Analyzed Excel file "${filename}" with metrics [${analysis.numericColumns.join(', ')}] and ${analysis.rowCount} rows.`,
        { context: 'Excel Analysis', category: 'work' },
      );

      res.json({
        filename,
        analysis,
        aiSummary,
        recalledMemories: recalled.results,
        engine: recalled.engine,
        modelUsed,
      });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Excel parsing failed.' });
    }
  },
);

app.post('/api/excel/generate-report', requireAuth, async (req: AuthenticatedRequest, res) => {
  const title = typeof req.body?.title === 'string' && req.body.title.trim() ? req.body.title.trim() : 'Excel Intelligence Report';
  const summaryNotes = typeof req.body?.summaryNotes === 'string' ? req.body.summaryNotes : 'Generated by OfficeMemory AI';
  const rows = Array.isArray(req.body?.rows) ? (req.body.rows as Array<Record<string, unknown>>) : [];

  const buffer = generateExcelReportBuffer({ title, summaryNotes, rows });
  const safeName = title.toLowerCase().replace(/[^a-z0-9]+/g, '-').slice(0, 48) || 'excel-report';
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${safeName}.xlsx"`);
  res.send(buffer);
});

// PowerPoint Assistant
app.post('/api/powerpoint/generate-outline', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const topic = typeof req.body?.topic === 'string' ? req.body.topic.trim() : '';
  const sourceNotes = typeof req.body?.sourceNotes === 'string' ? req.body.sourceNotes.trim() : '';
  const slideCount = typeof req.body?.slideCount === 'number' ? Math.min(12, Math.max(3, req.body.slideCount)) : 5;

  if (!topic) {
    res.status(400).json({ error: 'Presentation topic is required.' });
    return;
  }

  const recalled = await recallUserMemories(
    user.userId,
    `presentation slide deck structure length design preferences ${topic}`,
    { limit: 6 },
  );

  const fallbackSlides: SlideSpec[] = [
    {
      title: 'Executive Overview & Objective',
      bullets: [
        `Strategic focus: ${topic}`,
        'Aligned with prior leadership review criteria',
        'Structured for rapid executive decision-making',
      ],
      speakerNotes: 'Open with the primary business objective and key decision required today.',
    },
    {
      title: 'Current Performance & Key Metrics',
      bullets: [
        'Primary KPIs tracking ahead of quarterly target',
        'Cross-functional milestones delivered on schedule',
        'Variance highlights captured from recent reports',
      ],
    },
    {
      title: 'Key Decisions & Strategic Options',
      bullets: [
        'Option A: Accelerated rollout with existing team capacity',
        'Option B: Phased regional validation prior to full launch',
        'Recommended path minimizes operational risk',
      ],
    },
    {
      title: 'Risks & Mitigation Plan',
      bullets: [
        'Dependency on external vendor security review',
        'Resource allocation balanced across Q1 priorities',
        'Weekly milestone checkpoints established',
      ],
    },
    {
      title: 'Next Steps & Owners',
      bullets: [
        'Finalize stakeholder sign-off by Friday',
        'Publish action plan in Microsoft Teams channel',
        'Schedule 2-week follow-up checkpoint',
      ],
    },
  ].slice(0, slideCount);

  let slides: SlideSpec[] = fallbackSlides;
  let modelUsed = 'demo-sandbox';

  if (isGroqConfigured()) {
    const prompt = `Generate a ${slideCount}-slide PowerPoint outline as valid JSON array: [{"title":"...","bullets":["...","..."],"speakerNotes":"..."}].
Topic: ${topic}
Source Notes: ${sourceNotes || 'None'}
Recalled User Preferences: ${recalled.results.map((r) => r.text).join('; ') || 'Concise executive bullets.'}
Return ONLY the JSON array.`;

    const gen = await generatePlainCompletion(
      'You output strictly valid JSON arrays of presentation slides without markdown fences.',
      prompt,
      '',
    );
    modelUsed = gen.modelUsed;
    try {
      const cleaned = gen.content.replace(/```json|```/g, '').trim();
      const parsed = JSON.parse(cleaned) as SlideSpec[];
      if (Array.isArray(parsed) && parsed.length > 0 && parsed[0]?.title) {
        slides = parsed;
      }
    } catch {
      // Keep fallback structure if model JSON parse fails
    }
  }

  await retainUserMemory(
    user.userId,
    `Generated ${slides.length}-slide PowerPoint presentation on "${topic}".`,
    { context: 'PowerPoint Assistant', category: 'work' },
  );

  res.json({
    deckTitle: topic,
    slides,
    recalledMemories: recalled.results,
    engine: recalled.engine,
    modelUsed,
  });
});

app.post('/api/powerpoint/generate', requireAuth, async (req: AuthenticatedRequest, res) => {
  const deckTitle = typeof req.body?.deckTitle === 'string' && req.body.deckTitle.trim() ? req.body.deckTitle.trim() : 'OfficeMemory Deck';
  const subtitle = typeof req.body?.subtitle === 'string' ? req.body.subtitle : `Prepared for ${req.authUser!.name}`;
  const slides = Array.isArray(req.body?.slides) ? (req.body.slides as SlideSpec[]) : [];

  if (slides.length === 0) {
    res.status(400).json({ error: 'At least one slide is required.' });
    return;
  }

  const buffer = await generatePowerPointBuffer({ deckTitle, subtitle, slides });
  const safeName = deckTitle.toLowerCase().replace(/[^a-z0-9]+/g, '-').slice(0, 48) || 'presentation';
  res.setHeader(
    'Content-Type',
    'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  );
  res.setHeader('Content-Disposition', `attachment; filename="${safeName}.pptx"`);
  res.send(buffer);
});

// Outlook Assistant
app.get('/api/outlook/messages', requireAuth, async (req: AuthenticatedRequest, res) => {
  const data = await fetchOutlookMessages(req.authUser!.userId);
  res.json(data);
});

app.post('/api/outlook/draft-reply', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const subject = typeof req.body?.subject === 'string' ? req.body.subject : '';
  const sender = typeof req.body?.sender === 'string' ? req.body.sender : '';
  const body = typeof req.body?.body === 'string' ? req.body.body : '';
  const instruction = typeof req.body?.instruction === 'string' ? req.body.instruction : 'Draft a professional reply';

  const recalled = await recallUserMemories(
    user.userId,
    `email reply preferences client context ${sender} ${subject}`,
    { limit: 6 },
  );

  const memText = recalled.results.map((r) => `- ${r.text}`).join('\n');
  const fallbackDraft = `Hi ${sender.split(' ')[0] || 'there'},\n\nThank you for your note regarding "${subject}".\n\nFollowing up on your request:\n- We have reviewed the requirements and confirmed alignment with our timeline.\n- ${recalled.results[0] ? `Note from context: ${recalled.results[0].text}` : 'We have attached the concise summary points for your review.'}\n\nPlease let me know if you would like to confirm next steps.\n\nBest regards,\n${user.name}`;

  const { content: draft, modelUsed } = await generatePlainCompletion(
    `You draft Microsoft Outlook replies for ${user.name}. Apply recalled context & formatting preferences:\n${memText || 'Clear, polite, concise business tone.'}`,
    `Original Email From: ${sender}\nSubject: ${subject}\nBody:\n${body}\n\nUser instruction: ${instruction}`,
    fallbackDraft,
  );

  res.json({
    draft,
    recalledMemories: recalled.results,
    engine: recalled.engine,
    modelUsed,
  });
});

app.post('/api/outlook/send', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const confirmed = req.body?.confirmed === true;
  const to = typeof req.body?.to === 'string' ? req.body.to.trim() : '';
  const subject = typeof req.body?.subject === 'string' ? req.body.subject.trim() : '';
  const body = typeof req.body?.body === 'string' ? req.body.body.trim() : '';

  if (!confirmed) {
    res.status(400).json({ error: 'Explicit user confirmation is required before sending any email.' });
    return;
  }
  if (!to || !subject || !body) {
    res.status(400).json({ error: 'Recipient, subject, and body are required.' });
    return;
  }

  try {
    const result = await sendOutlookEmail(user.userId, { to, subject, body });
    await retainUserMemory(
      user.userId,
      `Sent email to ${to} regarding "${subject}": ${body.slice(0, 220)}`,
      { context: 'Outlook Communication', category: 'email_context' },
    );
    res.json(result);
  } catch (err) {
    res.status(500).json({ error: err instanceof Error ? err.message : 'Failed to send email' });
  }
});

// Teams & Meetings Intelligence
app.get('/api/meetings/history', requireAuth, async (req: AuthenticatedRequest, res) => {
  const meetings = await listUserMeetings(req.authUser!.userId);
  res.json({ meetings });
});

app.post('/api/meetings/upload-transcript', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const title = typeof req.body?.title === 'string' && req.body.title.trim() ? req.body.title.trim() : 'Team Sync Meeting';
  const transcript = typeof req.body?.transcript === 'string' ? req.body.transcript.trim() : '';
  const meetingDate = typeof req.body?.meetingDate === 'string' && req.body.meetingDate ? req.body.meetingDate : new Date().toISOString();

  if (!transcript || transcript.length < 20) {
    res.status(400).json({ error: 'Please paste or upload a meeting transcript (at least 20 characters).' });
    return;
  }

  // Extract decisions and action items using Groq if available, otherwise deterministic parser
  let summary = '';
  let decisions: string[] = [];
  let actionItems: Array<{ title: string; owner: string; deadline: string }> = [];

  if (isGroqConfigured()) {
    const gen = await generatePlainCompletion(
      'Extract meeting intelligence as strict JSON: {"summary":"...","decisions":["..."],"actionItems":[{"title":"...","owner":"...","deadline":"YYYY-MM-DD"}]}. Return JSON only.',
      `Meeting Title: ${title}\nTranscript:\n${transcript.slice(0, 12000)}`,
      '',
    );
    try {
      const cleaned = gen.content.replace(/```json|```/g, '').trim();
      const parsed = JSON.parse(cleaned) as {
        summary?: string;
        decisions?: string[];
        actionItems?: Array<{ title: string; owner: string; deadline: string }>;
      };
      summary = parsed.summary || '';
      decisions = Array.isArray(parsed.decisions) ? parsed.decisions : [];
      actionItems = Array.isArray(parsed.actionItems) ? parsed.actionItems : [];
    } catch {
      // fallback below
    }
  }

  if (!summary) {
    const lines: string[] = String(transcript)
      .split(/\r?\n/)
      .map((l: string) => l.trim())
      .filter(Boolean);
    decisions = lines
      .filter((l: string) => /\b(decided|agreed|approved|confirmed|move|freeze)\b/i.test(l))
      .slice(0, 4);
    if (decisions.length === 0 && lines.length > 0) {
      decisions = [lines[0].slice(0, 160)];
    }

    const actionLines = lines.filter((l: string) => /\b(will|action|todo|follow up|prepare|send|by friday|by thursday|due)\b/i.test(l));
    actionItems = actionLines.slice(0, 5).map((l: string) => ({
      title: l.replace(/^[-*]\s*/, '').slice(0, 110),
      owner: user.name,
      deadline: new Date(Date.now() + 3 * 86400000).toISOString().slice(0, 10),
    }));
    summary = `Meeting "${title}" covered ${lines.length} transcript segments with ${decisions.length} key decision(s) and ${actionItems.length} action item(s).`;
  }

  const meeting = {
    meetingId: `mtg_${crypto.randomUUID().slice(0, 8)}`,
    userId: user.userId,
    title,
    summary,
    decisions,
    actionItems,
    meetingDate,
    source: 'transcript-upload' as const,
  };
  await insertUserMeeting(meeting);

  // Create tracked tasks for extracted action items
  for (const item of actionItems) {
    await insertUserTask({
      taskId: `task_${crypto.randomUUID().slice(0, 8)}`,
      userId: user.userId,
      title: item.title,
      description: `Extracted from meeting "${title}" (Owner: ${item.owner})`,
      deadline: item.deadline || new Date(Date.now() + 3 * 86400000).toISOString().slice(0, 10),
      priority: 'high',
      status: 'pending',
      source: `Teams · ${title}`,
      linkedMemoryContext: decisions[0] || summary,
      createdAt: new Date().toISOString(),
    });
  }

  // Retain meeting decisions & action items in Hindsight
  const memoryPayload = `Meeting "${title}" (${meetingDate.slice(0, 10)}): ${summary}. Decisions: ${decisions.join('; ')}. Pending tasks: ${actionItems.map((a) => `${a.title} (${a.owner}, due ${a.deadline})`).join('; ')}`;
  const retainRes = await retainUserMemory(user.userId, memoryPayload, {
    context: `Teams Meeting: ${title}`,
    category: 'meeting_decision',
    tags: [`meeting:${meeting.meetingId}`],
  });

  res.json({ meeting, retainResult: retainRes });
});

app.post('/api/meetings/summarize', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const query = typeof req.body?.query === 'string' ? req.body.query.trim() : '';
  if (!query) {
    res.status(400).json({ error: 'Query is required.' });
    return;
  }
  const out = await runWorkspaceAgent({
    userId: user.userId,
    userName: user.name,
    prompt: query,
  });
  res.json({
    answer: out.reply,
    memoryTrace: out.memoryTrace,
    modelUsed: out.modelUsed,
  });
});

// Tasks & Follow-ups
app.get('/api/tasks', requireAuth, async (req: AuthenticatedRequest, res) => {
  const tasks = await listUserTasks(req.authUser!.userId);
  res.json({ tasks });
});

app.post('/api/tasks', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const title = typeof req.body?.title === 'string' ? req.body.title.trim() : '';
  if (!title) {
    res.status(400).json({ error: 'Task title is required.' });
    return;
  }
  const task = {
    taskId: `task_${crypto.randomUUID().slice(0, 8)}`,
    userId: user.userId,
    title,
    description: typeof req.body?.description === 'string' ? req.body.description.trim() : '',
    deadline:
      typeof req.body?.deadline === 'string' && req.body.deadline
        ? req.body.deadline
        : new Date(Date.now() + 3 * 86400000).toISOString().slice(0, 10),
    priority: (['high', 'medium', 'low'].includes(req.body?.priority) ? req.body.priority : 'medium') as
      | 'high'
      | 'medium'
      | 'low',
    status: 'pending' as const,
    source: typeof req.body?.source === 'string' ? req.body.source : 'Manual Task',
    createdAt: new Date().toISOString(),
  };

  await insertUserTask(task);
  await retainUserMemory(
    user.userId,
    `Pending task created: "${task.title}" (Priority: ${task.priority}, Due: ${task.deadline})`,
    { context: 'Task Manager', category: 'task' },
  );

  res.status(201).json({ task });
});

app.patch('/api/tasks/:id', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const taskId = String(req.params['id'] || '');
  const updates: Record<string, unknown> = {};
  if (['pending', 'in_progress', 'completed'].includes(req.body?.status)) {
    updates['status'] = req.body.status;
  }
  if (['high', 'medium', 'low'].includes(req.body?.priority)) {
    updates['priority'] = req.body.priority;
  }
  if (typeof req.body?.deadline === 'string') updates['deadline'] = req.body.deadline;
  if (typeof req.body?.title === 'string' && req.body.title.trim()) updates['title'] = req.body.title.trim();

  const updated = await updateUserTask(user.userId, taskId, updates);
  if (!updated) {
    res.status(404).json({ error: 'Task not found.' });
    return;
  }
  res.json({ task: updated });
});

app.delete('/api/tasks/:id', requireAuth, async (req: AuthenticatedRequest, res) => {
  const deleted = await deleteUserTask(req.authUser!.userId, String(req.params['id'] || ''));
  if (!deleted) {
    res.status(404).json({ error: 'Task not found.' });
    return;
  }
  res.json({ ok: true });
});

// Microsoft Integrations & OAuth 2.0
app.get('/api/integrations', requireAuth, async (req: AuthenticatedRequest, res) => {
  const user = req.authUser!;
  const ms = await getUserIntegration(user.userId, 'microsoft');
  res.json({
    integrations: [
      {
        provider: 'microsoft',
        name: 'Microsoft 365 (Outlook, OneDrive, Teams)',
        oauthConfigured: isMicrosoftOAuthConfigured(),
        connectionStatus: ms?.connectionStatus || 'disconnected',
        accountEmail: ms?.accountEmail || null,
        accountName: ms?.accountName || null,
        redirectUri: getRedirectUri(),
      },
    ],
  });
});

app.get('/api/integrations/microsoft/connect', requireAuth, (req: AuthenticatedRequest, res) => {
  if (!isMicrosoftOAuthConfigured()) {
    res.status(400).json({
      error:
        'Microsoft Entra ID credentials (MICROSOFT_CLIENT_ID & MICROSOFT_CLIENT_SECRET) are not configured in Settings > Secrets.',
    });
    return;
  }
  const { url, nonce } = createMicrosoftAuthUrl(req.authUser!.userId);
  res.cookie(MS_STATE_COOKIE_NAME, nonce, {
    httpOnly: true,
    secure: true,
    sameSite: 'none',
    path: '/auth/callback',
    maxAge: 10 * 60 * 1000,
  });
  res.json({ url });
});

app.post('/api/integrations/microsoft/disconnect', requireAuth, async (req: AuthenticatedRequest, res) => {
  await disconnectMicrosoft(req.authUser!.userId);
  res.json({ ok: true });
});

app.get(['/auth/callback', '/auth/callback/'], async (req, res) => {
  const error = typeof req.query['error'] === 'string' ? req.query['error'] : undefined;
  const code = typeof req.query['code'] === 'string' ? req.query['code'] : undefined;
  const state = typeof req.query['state'] === 'string' ? req.query['state'] : undefined;
  const cookieNonce = req.cookies?.[MS_STATE_COOKIE_NAME] as string | undefined;

  res.clearCookie(MS_STATE_COOKIE_NAME, {
    httpOnly: true,
    secure: true,
    sameSite: 'none',
    path: '/auth/callback',
  });

  if (error) {
    res.status(400).type('html').send(renderOAuthCallbackHtml(false, error));
    return;
  }

  try {
    const result = await handleMicrosoftCallback(state, code, cookieNonce);
    if (!result.ok) {
      res.status(400).type('html').send(renderOAuthCallbackHtml(false, result.error));
      return;
    }
    res.type('html').send(renderOAuthCallbackHtml(true));
  } catch (err) {
    console.error('Microsoft OAuth callback error:', err);
    res.status(500).type('html').send(renderOAuthCallbackHtml(false, 'Token exchange failed.'));
  }
});

// Error handler for Multer / JSON errors
app.use((err: unknown, _req: express.Request, res: express.Response, next: express.NextFunction) => {
  if (err) {
    const message = err instanceof Error ? err.message : 'Unexpected server error';
    res.status(400).json({ error: message });
    return;
  }
  next();
});

async function startServer() {
  await initDatabase();
  const port = Number(process.env['PORT'] || 3000);
  if (process.env['NODE_ENV'] !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve('dist');
    app.use(express.static(distPath));
    app.get(/.*/, (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(port, '0.0.0.0', () => {
    console.log(`OfficeMemory AI server listening on http://0.0.0.0:${port}`);
  });
}

startServer();

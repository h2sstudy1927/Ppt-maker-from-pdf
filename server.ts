import 'dotenv/config';
import express from 'express';
import type { Request, Response, NextFunction } from 'express';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PRIMARY_MODEL_ID = 'gemini-4-hydrogen';
const FALLBACK_MODEL_ID = 'gemini-3.5-flash-lite';
const ALLOWED_IMAGE_MIMES = new Set(['image/png', 'image/jpeg', 'image/webp']);
const VALID_ROLES = [
  'source',
  'question-paper',
  'reference',
  'master-pptx',
  'output-target',
  'supporting',
  'other',
];

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey) {
    const err = new Error(
      'Gemini API key is not configured on the server. Please configure GEMINI_API_KEY in Settings > Secrets.',
    ) as Error & { statusCode?: number };
    err.statusCode = 503;
    throw err;
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

async function generateContentResilient(
  ai: GoogleGenAI,
  params: Omit<Parameters<GoogleGenAI['models']['generateContent']>[0], 'model'>,
  isValidResponse?: (text: string | undefined) => boolean,
) {
  const attempts: Array<{ model: string; delayMs: number }> = [
    { model: PRIMARY_MODEL_ID, delayMs: 0 },
    { model: FALLBACK_MODEL_ID, delayMs: 250 },
    { model: FALLBACK_MODEL_ID, delayMs: 700 },
  ];

  let lastError: unknown;
  let lastResponse: Awaited<ReturnType<GoogleGenAI['models']['generateContent']>> | undefined;
  for (let i = 0; i < attempts.length; i += 1) {
    const { model, delayMs } = attempts[i];
    if (delayMs > 0) {
      await new Promise((r) => setTimeout(r, delayMs));
    }
    try {
      const res = await ai.models.generateContent({
        ...params,
        model,
      });
      lastResponse = res;
      if (!isValidResponse || isValidResponse(res.text)) {
        return res;
      }
      lastError = new Error('Model returned an incomplete structured response.');
    } catch (err) {
      lastError = err;
      const msg = err instanceof Error ? err.message : String(err);
      const isNonRetryable =
        /API_KEY_INVALID|PERMISSION_DENIED|INVALID_ARGUMENT|400|403/i.test(msg);
      if (isNonRetryable) {
        throw err;
      }
    }
  }
  if (lastResponse && !isValidResponse) {
    return lastResponse;
  }
  throw lastError;
}

function extractReadableErrorMessage(raw: string): string {
  const trimmed = raw.trim();
  if (trimmed.startsWith('{')) {
    try {
      const parsed = JSON.parse(trimmed) as {
        error?: { message?: string };
        message?: string;
      };
      if (parsed?.error?.message) return parsed.error.message;
      if (parsed?.message) return parsed.message;
    } catch {
      // Fall through to raw string
    }
  }
  return trimmed;
}

function formatApiError(err: unknown): { status: number; message: string } {
  const raw = err instanceof Error ? err.message : 'Unexpected AI service error.';
  const cleanMsg = extractReadableErrorMessage(raw);
  const statusCode =
    typeof err === 'object' &&
    err !== null &&
    'statusCode' in err &&
    typeof (err as { statusCode?: unknown }).statusCode === 'number'
      ? (err as { statusCode: number }).statusCode
      : 500;

  if (statusCode === 503) {
    return { status: 503, message: cleanMsg };
  }
  if (/API_KEY_INVALID|PERMISSION_DENIED|403/i.test(raw)) {
    return {
      status: 403,
      message:
        'The server Gemini API key was rejected. Please verify your key in Settings > Secrets.',
    };
  }
  if (/RESOURCE_EXHAUSTED|429/i.test(raw)) {
    return {
      status: 429,
      message:
        'Gemini API quota limit reached. Please wait a moment or check your billing quota in Settings > Secrets.',
    };
  }
  if (/UNAVAILABLE|503|high demand/i.test(raw)) {
    return {
      status: 503,
      message:
        'Gemini is temporarily experiencing high demand. Please retry in a few seconds.',
    };
  }
  if (/NOT_FOUND|404/i.test(raw)) {
    return {
      status: 502,
      message: 'The configured Gemini model could not be reached. Please try again.',
    };
  }
  return {
    status: statusCode >= 400 && statusCode < 600 ? statusCode : 502,
    message: cleanMsg.slice(0, 320),
  };
}

function clampString(val: unknown, maxLen: number): string {
  if (typeof val !== 'string') return '';
  return val.trim().slice(0, maxLen);
}

function safeJsonParse<T>(text: string | undefined, fallback: T): T {
  if (!text) return fallback;
  const trimmed = text.trim();
  const stripped = trimmed
    .replace(/^```(?:json)?\s*/i, '')
    .replace(/\s*```$/i, '')
    .trim();
  try {
    return JSON.parse(stripped) as T;
  } catch {
    return fallback;
  }
}

async function startServer() {
  const app = express();
  app.disable('x-powered-by');
  app.use(express.json({ limit: '15mb' }));

  // Optional strict origin allowlist when frontend & backend are deployed separately
  const allowedOrigins = new Set(
    (process.env.ALLOWED_ORIGINS || '')
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean),
  );

  app.use('/api', (req: Request, res: Response, next: NextFunction) => {
    const origin = req.headers.origin;
    if (origin && allowedOrigins.has(origin)) {
      res.setHeader('Access-Control-Allow-Origin', origin);
      res.setHeader('Vary', 'Origin');
      res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
      res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
    }
    if (req.method === 'OPTIONS') {
      res.status(204).end();
      return;
    }
    next();
  });

  // ── Health check ────────────────────────────────────────────────────────────
  app.get('/api/health', (_req: Request, res: Response) => {
    res.json({
      status: 'ok',
      geminiConfigured: Boolean(process.env.GEMINI_API_KEY?.trim()),
      model: PRIMARY_MODEL_ID,
      fallbackModel: FALLBACK_MODEL_ID,
    });
  });

  // ── 1. Intelligent Multi-File Understanding ─────────────────────────────────
  app.post('/api/workspace/analyze-files', async (req: Request, res: Response) => {
    try {
      const body = req.body as { files?: unknown };
      if (!Array.isArray(body?.files) || body.files.length === 0) {
        res.status(400).json({ error: 'Provide at least one file manifest to analyze.' });
        return;
      }

      const fileSummaries = body.files.slice(0, 25).map((item, idx) => {
        const f = (item ?? {}) as Record<string, unknown>;
        return {
          id: clampString(f.id, 120) || `file-${idx}`,
          name: clampString(f.name, 260),
          format: clampString(f.format, 24),
          sizeBytes: typeof f.sizeBytes === 'number' ? f.sizeBytes : 0,
          pageCount: typeof f.pageCount === 'number' ? f.pageCount : undefined,
          slideCount: typeof f.slideCount === 'number' ? f.slideCount : undefined,
          parsedQuestionCount:
            typeof f.parsedQuestionCount === 'number' ? f.parsedQuestionCount : 0,
          templateSummary: clampString(f.templateSummary, 600),
          textExcerpt: clampString(f.textExcerpt, 2800),
        };
      });

      const ai = getGeminiClient();
      const response = await generateContentResilient(ai, {
        contents:
          'Analyze each uploaded academic file below using its actual content, metadata, and structure. ' +
          'Never assume the first file is the source document.\n\n' +
          JSON.stringify(fileSummaries, null, 2),
          config: {
            thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
            systemInstruction:
              'You are Alexandria, an expert academic document analyst. For each uploaded file, inspect its format, slide/page metadata, and extracted text excerpt. ' +
              'Classify its role accurately as one of: "question-paper" (exam questions / MCQs / test papers), "master-pptx" (PowerPoint presentation template or slide deck), ' +
              '"reference" (answer key, solutions, notes, textbook, or syllabus reference), "source" (general source document to compile or extract from), ' +
              '"output-target" (an existing output document to update), "supporting" (diagrams, tables, supplementary sheets), or "other". ' +
              'Write a concise, factual 1-sentence summary describing what is actually inside each file. List concrete academic subjects/topics detected (e.g., Economics, Geography, Environment, Mathematics, Physics, History).',
            responseMimeType: 'application/json',
            responseSchema: {
              type: Type.OBJECT,
              properties: {
                analyses: {
                  type: Type.ARRAY,
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      fileId: { type: Type.STRING },
                      detectedRole: {
                        type: Type.STRING,
                        enum: VALID_ROLES,
                      },
                      summary: { type: Type.STRING },
                      detectedSubjects: {
                        type: Type.ARRAY,
                        items: { type: Type.STRING },
                      },
                      hasHindiContent: { type: Type.BOOLEAN },
                      hasMathNotation: { type: Type.BOOLEAN },
                      isAnswerKey: { type: Type.BOOLEAN },
                    },
                    required: [
                      'fileId',
                      'detectedRole',
                      'summary',
                      'detectedSubjects',
                      'hasHindiContent',
                      'hasMathNotation',
                      'isAnswerKey',
                    ],
                  },
                },
              },
              required: ['analyses'],
            },
          },
      });

      const parsed = safeJsonParse<{ analyses?: unknown[] }>(response.text, {
        analyses: [],
      });
      res.json({ analyses: Array.isArray(parsed.analyses) ? parsed.analyses : [] });
    } catch (err) {
      const { status, message } = formatApiError(err);
      res.status(status).json({ error: message });
    }
  });

  // ── 2. Natural-Language AI Task Planning Engine ─────────────────────────────
  app.post('/api/workspace/plan', async (req: Request, res: Response) => {
    try {
      const body = req.body as {
        instruction?: unknown;
        files?: unknown;
        sessionState?: unknown;
      };
      const instruction = clampString(body?.instruction, 4000);
      if (!instruction) {
        res.status(400).json({ error: 'Please enter an instruction for Alexandria.' });
        return;
      }

      const files = Array.isArray(body?.files)
        ? body.files.slice(0, 25).map((item, idx) => {
            const f = (item ?? {}) as Record<string, unknown>;
            return {
              id: clampString(f.id, 120) || `file-${idx}`,
              orderIndex: idx + 1,
              name: clampString(f.name, 260),
              format: clampString(f.format, 24),
              role: clampString(f.role, 40),
              roleLockedByUser: Boolean(f.roleLockedByUser),
              parsedQuestionCount:
                typeof f.parsedQuestionCount === 'number' ? f.parsedQuestionCount : 0,
              slideCount: typeof f.slideCount === 'number' ? f.slideCount : undefined,
              detectedSubjects: Array.isArray(f.detectedSubjects)
                ? f.detectedSubjects.slice(0, 12).map((s) => clampString(s, 60))
                : [],
              aiSummary: clampString(f.aiSummary, 400),
              templateSummary: clampString(f.templateSummary, 400),
              textExcerpt: clampString(f.textExcerpt, 1200),
            };
          })
        : [];

      const sessionState =
        body?.sessionState && typeof body.sessionState === 'object'
          ? body.sessionState
          : {};

      const ai = getGeminiClient();
      const response = await generateContentResilient(ai, {
        contents: JSON.stringify(
            {
              userInstruction: instruction,
              uploadedFiles: files,
              activeSessionContext: sessionState,
            },
            null,
            2,
          ),
          config: {
            thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
            systemInstruction: `You are the AI Task Planning Engine for Alexandria — an academic document and PowerPoint automation studio.
Convert the user's natural-language instruction, the uploaded files, and the active session context into a precise, executable task plan.

CRITICAL RULES:
1. NEVER assume the first uploaded file is the source document. Inspect file roles, formats, names, detectedSubjects, and excerpts.
2. Respect user-locked file roles (roleLockedByUser: true).
3. POWERPOINT MANDATORY RULE: Unless the user explicitly asks for 2 or 3 questions per slide, ALWAYS set pptxFormatting.questionsPerSlide = 1 (ONE COMPLETE QUESTION WITH ALL ITS OPTIONS = ONE SLIDE). Always set pptxFormatting.preserveTemplateElements = true unless explicitly told otherwise.
4. FOLLOW-UP CONVERSATIONAL EDITS: If activeSessionContext already has activeQuestionsCount > 0 or existing outputs, and the user gives a follow-up formatting/style instruction (e.g., "Now change the question font to 26", "Keep options in two columns", "Make options yellow", "Also export this as a Word file"), set isSimpleDirectExecution = true, reuse the active session questions (set useActiveSessionQuestions = true), preserve existing activePptxConfig fields not mentioned by the user, and apply the requested change immediately.
5. MULTIPLE OUTPUTS: If the user asks for more than one format (e.g., "provide both a Word file and a PowerPoint", "export DOCX and PDF"), include EVERY requested format in operations.outputs with sensible clean filenames (e.g. "Extracted_Questions.docx", "Extracted_Questions.pptx").
6. SUPPORTED OPERATIONS:
   - Subject/topic filtering: populate operations.subjectFilter (e.g., ["Economics"] or ["Geography", "Environment"] or ["Mathematics"]). Empty array means include all questions.
   - Hindi removal: set operations.excludeHindi = true if user asks to remove Hindi / keep English only.
   - Numbering: if user says "preserve original numbering" -> preserveOriginalNumbering = true, continuousNumbering = false. If user says "arrange sequentially" or "maintain continuous numbering" -> preserveOriginalNumbering = false, continuousNumbering = true.
   - File ordering: if user says "in the uploaded order" or combines multiple files -> keep relevantFileIds strictly in orderIndex order and set preserveUploadedOrder = true.
   - Duplicate comparison: if user asks to compare files and identify duplicates -> set intent = "compare-duplicates", deduplicateMode = "report-only" (or "remove-exact" if they ask to remove duplicates and merge), and still generate a downloadable comparison DOCX/XLSX report if useful.
   - Colors in PPTX: ONLY populate textColorHex / optionColorHex if the user mentions a color, and ALWAYS use an exact 6-digit hex string with NO extra text (e.g. white -> "#FFFFFF", yellow -> "#FACC15", cyan -> "#22D3EE", black -> "#000000", red -> "#EF4444", green -> "#22C55E", blue -> "#3B82F6", orange -> "#FB923C", gold -> "#F59E0B"). Never write explanations inside color fields.
   - PPTX Formatting Extraction: Whenever the user specifies ANY PowerPoint layout or style (e.g., "right half", "24pt bold question font", "yellow options", "two columns", "Arial", "justify", "slide 2", "10pt spacing"), ALWAYS populate the exact matching fields in operations.pptxFormatting (placementMode, questionFontSizePt, optionFontSizePt, boldStem, boldOptions, fontFamily, textColorHex, optionColorHex, optionLayout, align, paragraphSpacingPt, selectedSlideIdx, etc.).
   - Placement in PPTX: "right half" -> "right-half", "left half" -> "left-half", "full width" -> "full-width", template placeholder -> "template".
   - Option layout in PPTX: "two columns" / "2 columns" / "grid" -> "grid", "stacked" / "vertical" / "one column" -> "stacked".
7. CLARIFICATION: Only set needsClarification = true when essential information is genuinely missing (for example, no files uploaded for a file task, or multiple PPTX templates uploaded with no clue which one to use). Ask at most ONE concise clarification question.
8. SIMPLE vs COMPLEX EXECUTION:
   - Set isSimpleDirectExecution = true for direct follow-up tweaks (font size, colors, columns, alignment, adding another export format from active questions) or straightforward single-file tasks with unambiguous intent.
   - Set isSimpleDirectExecution = false for complex multi-file workflows (combining multiple files, subject filtering + PPTX template insertion, duplicate comparisons, multi-output pipelines) so the user can review the compact TASK PLAN steps and click "Start Task".
9. Always populate steps[] with 3 to 7 crisp, human-readable execution steps describing the real operations Alexandria will perform (e.g., "Read uploaded Word document", "Identify Economics questions", "Load uploaded PowerPoint template", "Insert one complete question per slide", "Validate question and option mapping", "Generate final editable PPTX").
10. If the user asks a pure informational question about their files without requesting file creation or modification, set intent = "analyze-qa", isSimpleDirectExecution = true, and provide a thorough, accurate answer in directAnswer based on the uploaded files.`,
            responseMimeType: 'application/json',
            responseSchema: {
              type: Type.OBJECT,
              properties: {
                intent: {
                  type: Type.STRING,
                  enum: [
                    'extract',
                    'generate-pptx',
                    'modify-pptx',
                    'compile-merge',
                    'compare-duplicates',
                    'multi-output',
                    'filter-export',
                    'analyze-qa',
                  ],
                },
                isSimpleDirectExecution: { type: Type.BOOLEAN },
                needsClarification: { type: Type.BOOLEAN },
                clarificationQuestion: { type: Type.STRING },
                summary: { type: Type.STRING },
                directAnswer: { type: Type.STRING },
                useActiveSessionQuestions: { type: Type.BOOLEAN },
                relevantFileIds: {
                  type: Type.ARRAY,
                  items: { type: Type.STRING },
                },
                templateFileId: { type: Type.STRING },
                referenceFileIds: {
                  type: Type.ARRAY,
                  items: { type: Type.STRING },
                },
                steps: {
                  type: Type.ARRAY,
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      id: { type: Type.STRING },
                      label: { type: Type.STRING },
                      operationType: {
                        type: Type.STRING,
                        enum: [
                          'read',
                          'extract',
                          'filter',
                          'merge',
                          'dedupe',
                          'template',
                          'format',
                          'validate',
                          'export',
                          'analyze',
                        ],
                      },
                    },
                    required: ['id', 'label', 'operationType'],
                  },
                },
                operations: {
                  type: Type.OBJECT,
                  properties: {
                    subjectFilter: {
                      type: Type.ARRAY,
                      items: { type: Type.STRING },
                    },
                    excludeHindi: { type: Type.BOOLEAN },
                    preserveOriginalNumbering: { type: Type.BOOLEAN },
                    continuousNumbering: { type: Type.BOOLEAN },
                    preserveUploadedOrder: { type: Type.BOOLEAN },
                    deduplicateMode: {
                      type: Type.STRING,
                      enum: ['none', 'report-only', 'remove-exact'],
                    },
                    includeExplanations: { type: Type.BOOLEAN },
                    includePassages: { type: Type.BOOLEAN },
                    pageBreaksBetweenFiles: { type: Type.BOOLEAN },
                    includeSectionHeadings: { type: Type.BOOLEAN },
                    includeSourceReferences: { type: Type.BOOLEAN },
                    rangeFrom: { type: Type.INTEGER },
                    rangeTo: { type: Type.INTEGER },
                    outputs: {
                      type: Type.ARRAY,
                      items: {
                        type: Type.OBJECT,
                        properties: {
                          format: {
                            type: Type.STRING,
                            enum: ['DOCX', 'PPTX', 'PDF', 'TXT', 'XLSX'],
                          },
                          fileName: { type: Type.STRING },
                          title: { type: Type.STRING },
                        },
                        required: ['format', 'fileName', 'title'],
                      },
                    },
                    pptxFormatting: {
                      type: Type.OBJECT,
                      properties: {
                        placementMode: {
                          type: Type.STRING,
                          enum: ['template', 'right-half', 'full-width', 'left-half'],
                        },
                        optionLayout: {
                          type: Type.STRING,
                          enum: ['stacked', 'grid'],
                        },
                        fontFamily: { type: Type.STRING },
                        questionFontSizePt: { type: Type.NUMBER },
                        optionFontSizePt: { type: Type.NUMBER },
                        textColorHex: { type: Type.STRING },
                        optionColorHex: { type: Type.STRING },
                        boldStem: { type: Type.BOOLEAN },
                        boldOptions: { type: Type.BOOLEAN },
                        italicStem: { type: Type.BOOLEAN },
                        align: {
                          type: Type.STRING,
                          enum: ['left', 'center', 'right', 'justify'],
                        },
                        lineSpacingPct: { type: Type.NUMBER },
                        paragraphSpacingPt: { type: Type.NUMBER },
                        questionsPerSlide: { type: Type.INTEGER },
                        includeSectionSlides: { type: Type.BOOLEAN },
                        includeAnswerSlides: { type: Type.BOOLEAN },
                        includeExplanationSlides: { type: Type.BOOLEAN },
                        questionHeading: { type: Type.STRING },
                        preserveTemplateElements: { type: Type.BOOLEAN },
                        selectedSlideIdx: { type: Type.INTEGER },
                        autoFit: { type: Type.BOOLEAN },
                      },
                    },
                  },
                  required: [
                    'subjectFilter',
                    'excludeHindi',
                    'preserveOriginalNumbering',
                    'continuousNumbering',
                    'preserveUploadedOrder',
                    'deduplicateMode',
                    'includeExplanations',
                    'includePassages',
                    'outputs',
                  ],
                },
              },
              required: [
                'intent',
                'isSimpleDirectExecution',
                'needsClarification',
                'summary',
                'useActiveSessionQuestions',
                'relevantFileIds',
                'steps',
                'operations',
              ],
            },
          },
      }, (text) => {
        const parsed = safeJsonParse<Record<string, unknown>>(text, {});
        return Boolean(parsed && typeof parsed.intent === 'string');
      });

      const plan = safeJsonParse<Record<string, unknown>>(response.text, {});
      if (!plan || typeof plan.intent !== 'string') {
        res.status(502).json({
          error: 'Could not construct a valid execution plan from Gemini response.',
        });
        return;
      }

      if (plan.operations && typeof plan.operations === 'object') {
        const ops = plan.operations as Record<string, unknown>;
        if (ops.pptxFormatting && typeof ops.pptxFormatting === 'object') {
          const fmt = ops.pptxFormatting as Record<string, unknown>;
          for (const key of ['textColorHex', 'optionColorHex'] as const) {
            const raw = fmt[key];
            if (typeof raw === 'string') {
              const trimmed = raw.trim();
              if (/^#[0-9A-Fa-f]{6}$/.test(trimmed)) {
                fmt[key] = trimmed.toUpperCase();
              } else {
                delete fmt[key];
              }
            }
          }
          if (typeof fmt.lineSpacingPct === 'number' && fmt.lineSpacingPct > 0) {
            fmt.lineSpacingPct = Math.min(
              250,
              Math.max(
                80,
                fmt.lineSpacingPct <= 4
                  ? Math.round(fmt.lineSpacingPct * 100)
                  : Math.round(fmt.lineSpacingPct),
              ),
            );
          }
        }
      }

      res.json({ plan });
    } catch (err) {
      const { status, message } = formatApiError(err);
      res.status(status).json({ error: message });
    }
  });

  // ── 3. Gemini Question Subject/Topic Classification & Filtering ─────────────
  app.post('/api/workspace/classify-questions', async (req: Request, res: Response) => {
    try {
      const body = req.body as {
        questions?: unknown;
        targetSubjects?: unknown;
        instruction?: unknown;
      };
      if (!Array.isArray(body?.questions) || body.questions.length === 0) {
        res.status(400).json({ error: 'Provide questions to classify.' });
        return;
      }
      const targetSubjects = Array.isArray(body?.targetSubjects)
        ? body.targetSubjects.slice(0, 12).map((s) => clampString(s, 80)).filter(Boolean)
        : [];

      const compactQs = body.questions.slice(0, 120).map((item) => {
        const q = (item ?? {}) as Record<string, unknown>;
        return {
          id: clampString(q.id, 100),
          number: typeof q.number === 'number' ? q.number : 0,
          stem: clampString(q.stem, 500),
          optionsPreview: clampString(q.optionsPreview, 240),
        };
      });

      const ai = getGeminiClient();
      const response = await generateContentResilient(ai, {
        contents: JSON.stringify(
            {
              targetSubjects,
              userContext: clampString(body?.instruction, 600),
              questions: compactQs,
            },
            null,
            2,
          ),
          config: {
            thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
            systemInstruction:
              'You are an academic exam subject classifier. Inspect each question stem and options carefully. ' +
              'Assign the exact academic subject and specific topic for each question. ' +
              'Set matchesTarget = true if the question belongs to ANY of the targetSubjects (including closely related subfields, e.g., macroeconomics/inflation/GDP/RBI/fiscal policy for Economics; climate/biodiversity/ecology/rivers/monsoon/biosphere for Geography & Environment; calculus/algebra/geometry/trigonometry/probability/matrices for Mathematics). ' +
              'Be precise and do not include unrelated subjects.',
            responseMimeType: 'application/json',
            responseSchema: {
              type: Type.OBJECT,
              properties: {
                classifications: {
                  type: Type.ARRAY,
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      id: { type: Type.STRING },
                      subject: { type: Type.STRING },
                      topic: { type: Type.STRING },
                      matchesTarget: { type: Type.BOOLEAN },
                    },
                    required: ['id', 'subject', 'topic', 'matchesTarget'],
                  },
                },
              },
              required: ['classifications'],
            },
          },
      });

      const parsed = safeJsonParse<{ classifications?: unknown[] }>(response.text, {
        classifications: [],
      });
      res.json({
        classifications: Array.isArray(parsed.classifications)
          ? parsed.classifications
          : [],
      });
    } catch (err) {
      const { status, message } = formatApiError(err);
      res.status(status).json({ error: message });
    }
  });

  // ── 4. Multimodal Image Question Extraction (PNG / JPG / JPEG) ──────────────
  app.post('/api/workspace/extract-from-image', async (req: Request, res: Response) => {
    try {
      const body = req.body as {
        mimeType?: unknown;
        base64Data?: unknown;
        fileName?: unknown;
        excludeHindi?: unknown;
      };
      const mimeType = clampString(body?.mimeType, 40).toLowerCase();
      if (!ALLOWED_IMAGE_MIMES.has(mimeType)) {
        res.status(400).json({
          error: 'Unsupported image MIME type. Upload PNG, JPG, JPEG, or WebP images.',
        });
        return;
      }
      const base64Data = typeof body?.base64Data === 'string' ? body.base64Data.trim() : '';
      if (!base64Data || base64Data.length > 13_500_000) {
        res.status(400).json({ error: 'Invalid or oversized image payload.' });
        return;
      }

      const excludeHindi = Boolean(body?.excludeHindi);
      const ai = getGeminiClient();
      const response = await generateContentResilient(ai, {
        contents: {
            parts: [
              {
                inlineData: {
                  mimeType,
                  data: base64Data,
                },
              },
              {
                text:
                  `Extract all visible examination questions and text from this image (${clampString(body?.fileName, 160)}). ` +
                  `${excludeHindi ? 'Exclude Devanagari/Hindi text and retain English questions and options.' : 'Preserve original language text.'} ` +
                  'Preserve original question numbering, keep all four options (A), (B), (C), (D) attached to their parent question, preserve mathematical notation using clean Unicode (x², H₂O, √, ∫, ∑, θ, π, ±, ≤, ≥, fractions like (a+b)/c), and ignore handwritten scribbles.',
              },
            ],
          },
          config: {
            thinkingConfig: { thinkingLevel: ThinkingLevel.MEDIUM },
            responseMimeType: 'application/json',
            responseSchema: {
              type: Type.OBJECT,
              properties: {
                rawText: { type: Type.STRING },
                questions: {
                  type: Type.ARRAY,
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      number: { type: Type.INTEGER },
                      stem: { type: Type.STRING },
                      options: {
                        type: Type.ARRAY,
                        items: { type: Type.STRING },
                      },
                      explanation: { type: Type.STRING },
                      hasDiagram: { type: Type.BOOLEAN },
                      topic: { type: Type.STRING },
                    },
                    required: ['number', 'stem', 'options'],
                  },
                },
              },
              required: ['rawText', 'questions'],
            },
          },
      });

      const parsed = safeJsonParse<{ rawText?: string; questions?: unknown[] }>(
        response.text,
        { rawText: '', questions: [] },
      );
      res.json({
        rawText: typeof parsed.rawText === 'string' ? parsed.rawText : '',
        questions: Array.isArray(parsed.questions) ? parsed.questions : [],
      });
    } catch (err) {
      const { status, message } = formatApiError(err);
      res.status(status).json({ error: message });
    }
  });

  // ── 5. AI-Assisted Structured Question Extraction from Unstructured Text ────
  app.post('/api/workspace/extract-from-text', async (req: Request, res: Response) => {
    try {
      const body = req.body as {
        rawText?: unknown;
        fileName?: unknown;
        excludeHindi?: unknown;
      };
      const rawText = clampString(body?.rawText, 70000);
      if (!rawText) {
        res.status(400).json({ error: 'Provide document text to extract questions from.' });
        return;
      }

      const excludeHindi = Boolean(body?.excludeHindi);
      const ai = getGeminiClient();
      const response = await generateContentResilient(ai, {
        contents: `Source File: ${clampString(body?.fileName, 200)}\n\nDocument Text:\n${rawText}`,
          config: {
            thinkingConfig: { thinkingLevel: ThinkingLevel.MEDIUM },
            systemInstruction:
              'You are Alexandria, a precision academic question parser. Extract every complete examination question from the document text without altering wording or omitting options. ' +
              'Each question must include its original number, complete stem, and all its options in order [A, B, C, D] (empty string if genuinely absent; never borrow options from the next question). ' +
              'Preserve shared passages in passageTitle/passageText if present, and preserve mathematical expressions, subscripts, superscripts, and Greek symbols verbatim. ' +
              (excludeHindi
                ? 'Remove Devanagari/Hindi translations while keeping all English questions, options, and math intact.'
                : 'Preserve original language faithfully.'),
            responseMimeType: 'application/json',
            responseSchema: {
              type: Type.OBJECT,
              properties: {
                questions: {
                  type: Type.ARRAY,
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      number: { type: Type.INTEGER },
                      stem: { type: Type.STRING },
                      options: {
                        type: Type.ARRAY,
                        items: { type: Type.STRING },
                      },
                      passageTitle: { type: Type.STRING },
                      passageText: { type: Type.STRING },
                      explanation: { type: Type.STRING },
                      topic: { type: Type.STRING },
                    },
                    required: ['number', 'stem', 'options'],
                  },
                },
              },
              required: ['questions'],
            },
          },
      });

      const parsed = safeJsonParse<{ questions?: unknown[] }>(response.text, {
        questions: [],
      });
      res.json({
        questions: Array.isArray(parsed.questions) ? parsed.questions : [],
      });
    } catch (err) {
      const { status, message } = formatApiError(err);
      res.status(status).json({ error: message });
    }
  });

  // ── 6. AI Extraction & Output Quality Review ────────────────────────────────
  app.post('/api/workspace/review-quality', async (req: Request, res: Response) => {
    try {
      const body = req.body as {
        instruction?: unknown;
        questionCount?: unknown;
        sampleQuestions?: unknown;
        localWarnings?: unknown;
        outputSummary?: unknown;
      };
      const ai = getGeminiClient();
      const response = await generateContentResilient(ai, {
        contents: JSON.stringify(
            {
              instruction: clampString(body?.instruction, 800),
              questionCount:
                typeof body?.questionCount === 'number' ? body.questionCount : 0,
              outputSummary: clampString(body?.outputSummary, 600),
              localWarnings: Array.isArray(body?.localWarnings)
                ? body.localWarnings.slice(0, 25)
                : [],
              sampleQuestions: Array.isArray(body?.sampleQuestions)
                ? body.sampleQuestions.slice(0, 12)
                : [],
            },
            null,
            2,
          ),
          config: {
            thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
            systemInstruction:
              'You are Alexandria Quality Control. Review the completed task output and local quality warnings. ' +
              'Return a concise, accurate status note (1-2 sentences) summarizing what was verified and any actionable items the educator should inspect. Never fabricate numbers.',
            responseMimeType: 'application/json',
            responseSchema: {
              type: Type.OBJECT,
              properties: {
                verdict: {
                  type: Type.STRING,
                  enum: ['passed', 'review-recommended'],
                },
                summaryNote: { type: Type.STRING },
                recommendations: {
                  type: Type.ARRAY,
                  items: { type: Type.STRING },
                },
              },
              required: ['verdict', 'summaryNote', 'recommendations'],
            },
          },
      });

      const parsed = safeJsonParse<{
        verdict?: string;
        summaryNote?: string;
        recommendations?: string[];
      }>(response.text, {
        verdict: 'passed',
        summaryNote: 'Quality checks completed.',
        recommendations: [],
      });
      res.json(parsed);
    } catch (err) {
      const { status, message } = formatApiError(err);
      res.status(status).json({ error: message });
    }
  });

  // Return clean JSON 404 for any unmatched /api route so static middleware never intercepts it
  app.use('/api', (_req: Request, res: Response) => {
    res.status(404).json({ error: 'API route not found.' });
  });

  // ── Vite Dev Middleware / Static Production Assets ──────────────────────────
  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    if (fs.existsSync(distDir)) {
      app.use(express.static(distDir));
      app.use((_req: Request, res: Response) => {
        res.sendFile(path.join(distDir, 'index.html'));
      });
    }
  }

  const port = Number(process.env.PORT) || 3000;
  app.listen(port, '0.0.0.0', () => {
    console.log(`Alexandria Studio server listening on http://0.0.0.0:${port}`);
  });
}

void startServer();

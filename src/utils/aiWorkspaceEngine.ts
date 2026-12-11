import {
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  TextRun,
} from 'docx';
import type {
  AiWorkspaceTaskPlan,
  BulkGenerationConfig,
  ExtractedQuestion,
  PptxTemplate,
  QuestionSet,
  SlideCustomStyle,
  WorkspaceDuplicateReportData,
  WorkspaceFileFormat,
  WorkspaceFileRole,
  WorkspaceOutputArtifact,
  WorkspaceOutputFormat,
  WorkspacePptxConfig,
  WorkspaceQualityWarning,
  WorkspaceTaskStep,
  WorkspaceUploadedFile,
} from '../types';
import {
  buildCompiledDocxBlob,
  buildCompiledPdfBlob,
  buildCompiledSections,
  buildCompiledTxtBlob,
  buildCompiledXlsxBlob,
  detectDuplicatesAndSimilarities,
  stripHindiText,
  type CompilationExportConfig,
} from './compilationEngine';
import {
  analyzeQuestionQuality,
  buildPptxBlob,
  parseQuestionsFromRawText,
  parseUploadedPptxTemplate,
  parseUploadedQuestionFile,
} from './documentEngine';
import { parseLocalSlideCommand } from './localSlideCommandParser';
import {
  analyzeWorkspaceFilesLocally,
  classifyQuestionsLocally,
  planWorkspaceTaskLocally,
} from './localWorkspaceFallback';
import {
  buildPreGenerationValidationReport,
  buildSlideDeckPlan,
  DEFAULT_FONT_FAMILY,
  DEFAULT_LINE_SPACING_PCT,
  DEFAULT_OPTION_FONT_PT,
  DEFAULT_PARAGRAPH_SPACING_PT,
  DEFAULT_QUESTION_FONT_PT,
  resolveSafeTextColorHex,
} from './slideDeckEngine';

export const WORKSPACE_ROLE_LABELS: Record<WorkspaceFileRole, string> = {
  'question-paper': 'Question paper',
  source: 'Source document',
  reference: 'Reference document',
  'master-pptx': 'Master PowerPoint template',
  'output-target': 'Output document',
  supporting: 'Supporting material',
  other: 'Other',
};

export const ALL_WORKSPACE_ROLES: WorkspaceFileRole[] = [
  'question-paper',
  'source',
  'master-pptx',
  'reference',
  'output-target',
  'supporting',
  'other',
];

export const DEFAULT_WORKSPACE_PPTX_CONFIG: WorkspacePptxConfig = {
  placementMode: 'template',
  optionLayout: 'stacked',
  fontFamily: DEFAULT_FONT_FAMILY,
  questionFontSizePt: DEFAULT_QUESTION_FONT_PT,
  optionFontSizePt: DEFAULT_OPTION_FONT_PT,
  textColorHex: undefined,
  optionColorHex: undefined,
  boldStem: false,
  boldOptions: false,
  italicStem: false,
  align: 'left',
  lineSpacingPct: DEFAULT_LINE_SPACING_PCT,
  paragraphSpacingPt: DEFAULT_PARAGRAPH_SPACING_PT,
  questionsPerSlide: 1,
  includeSectionSlides: false,
  includeAnswerSlides: false,
  includeExplanationSlides: false,
  preserveTemplateElements: true,
  selectedSlideIdx: 1,
  autoFit: true,
};

export function detectWorkspaceFileFormat(fileName: string): WorkspaceFileFormat | null {
  const ext = fileName.split('.').pop()?.toLowerCase() ?? '';
  switch (ext) {
    case 'pdf':
      return 'PDF';
    case 'doc':
      return 'DOC';
    case 'docx':
      return 'DOCX';
    case 'ppt':
      return 'PPT';
    case 'pptx':
      return 'PPTX';
    case 'txt':
      return 'TXT';
    case 'png':
      return 'PNG';
    case 'jpg':
      return 'JPG';
    case 'jpeg':
      return 'JPEG';
    default:
      return null;
  }
}

export function getMimeTypeForFormat(format: WorkspaceOutputFormat): string {
  switch (format) {
    case 'PPTX':
      return 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    case 'DOCX':
      return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    case 'PDF':
      return 'application/pdf';
    case 'XLSX':
      return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    case 'TXT':
    default:
      return 'text/plain;charset=utf-8';
  }
}

function defaultRoleForFormat(format: WorkspaceFileFormat): WorkspaceFileRole {
  if (format === 'PPTX' || format === 'PPT') return 'master-pptx';
  if (format === 'PNG' || format === 'JPG' || format === 'JPEG') return 'supporting';
  return 'question-paper';
}

function formatNowShort(): string {
  return new Date().toLocaleTimeString('en-US', {
    hour: 'numeric',
    minute: '2-digit',
  });
}

function sanitizeOutputFilename(
  suggestedName: string | undefined,
  fallbackBase: string,
  format: WorkspaceOutputFormat,
): string {
  const ext = format.toLowerCase();
  const baseRaw = (suggestedName || fallbackBase)
    .replace(/\.[^.]+$/, '')
    .replace(/[^a-zA-Z0-9_\- ]+/g, '')
    .trim()
    .replace(/\s+/g, '_');
  return `${baseRaw || 'Alexandria_Output'}.${ext}`;
}

/**
 * Extracts readable UTF-16LE and ASCII text runs from legacy binary .doc / .ppt files
 * so educators uploading older Office binaries still get real extracted content.
 */
function extractLegacyBinaryOfficeText(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const runs: string[] = [];

  // Attempt UTF-16LE readable text segments (common in Word .doc WordDocument streams)
  let current = '';
  for (let i = 0; i + 1 < bytes.length; i += 2) {
    const code = bytes[i] | (bytes[i + 1] << 8);
    if (
      (code >= 0x20 && code <= 0x7e) ||
      code === 0x0a ||
      code === 0x0d ||
      code === 0x09 ||
      (code >= 0x0900 && code <= 0x097f) ||
      (code >= 0x0370 && code <= 0x03ff) ||
      (code >= 0x2200 && code <= 0x22ff)
    ) {
      current += code === 0x0d ? '\n' : String.fromCharCode(code);
    } else {
      if (current.trim().length >= 20 && /[A-Za-z]{3,}/.test(current)) {
        runs.push(current.trim());
      }
      current = '';
    }
  }
  if (current.trim().length >= 20 && /[A-Za-z]{3,}/.test(current)) {
    runs.push(current.trim());
  }

  // Fallback ASCII scan if UTF-16LE yielded minimal text
  if (runs.join('\n').length < 120) {
    let ascii = '';
    for (let i = 0; i < bytes.length; i += 1) {
      const b = bytes[i];
      if ((b >= 32 && b <= 126) || b === 10 || b === 13 || b === 9) {
        ascii += b === 13 ? '\n' : String.fromCharCode(b);
      } else {
        if (ascii.trim().length >= 24 && /[A-Za-z]{4,}/.test(ascii)) {
          runs.push(ascii.trim());
        }
        ascii = '';
      }
    }
  }

  const deduped = Array.from(new Set(runs)).filter(
    (line) =>
      !/^(Root Entry|WordDocument|SummaryInformation|Microsoft|Times New Roman|Calibri|Arial|Normal|Heading)/i.test(
        line,
      ),
  );
  return deduped.join('\n').slice(0, 80000);
}

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : '');
    reader.onerror = () => reject(new Error(`Could not read ${file.name}`));
    reader.readAsDataURL(file);
  });
}

function buildTemplateSummary(template: PptxTemplate): string {
  const slideDesc = template.slides
    .slice(0, 6)
    .map((s) => {
      const roles = (s.elements ?? [])
        .map((e) => `${e.role}(${e.kind})`)
        .slice(0, 6)
        .join(', ');
      const sample = (s.textBoxes ?? [])
        .map((t) => t.sampleText?.trim())
        .filter(Boolean)
        .slice(0, 2)
        .join(' | ');
      return `Slide ${s.index} [${s.label}, bg:${s.bgColorHex ?? 'theme'}]: ${roles || 'layout ready'}${sample ? ` — "${sample.slice(0, 80)}"` : ''}`;
    })
    .join('; ');
  return `${template.slideCount} slides (${template.aspect}). ${slideDesc}`;
}

class StaticHostApiUnavailableError extends Error {
  constructor(endpoint: string, status: number) {
    super(
      `Static host returned status ${status} for ${endpoint} (no Node backend mounted).`,
    );
    this.name = 'StaticHostApiUnavailableError';
  }
}

function isStaticHostApiUnavailable(err: unknown): boolean {
  return (
    err instanceof StaticHostApiUnavailableError ||
    (err instanceof Error && err.name === 'StaticHostApiUnavailableError')
  );
}

function resolveWorkspaceApiUrl(endpoint: string): string {
  const configuredBase = (
    (import.meta as unknown as { env?: Record<string, string | undefined> }).env
      ?.VITE_API_BASE_URL || ''
  )
    .trim()
    .replace(/\/+$/, '');
  return configuredBase ? `${configuredBase}${endpoint}` : endpoint;
}

// Cached one-time GET /api/health probe so static hosts (GitHub Pages, static previews)
// never even issue a POST /api/* request that would return HTTP 405 Method Not Allowed.
let cachedBackendAvailable: boolean | null = null;
let backendProbePromise: Promise<boolean> | null = null;

async function isWorkspaceBackendAvailable(signal?: AbortSignal): Promise<boolean> {
  if (cachedBackendAvailable !== null) {
    return cachedBackendAvailable;
  }
  if (!backendProbePromise) {
    backendProbePromise = (async () => {
      try {
        const healthUrl = resolveWorkspaceApiUrl('/api/health');
        const res = await fetch(healthUrl, {
          method: 'GET',
          headers: { Accept: 'application/json' },
          cache: 'no-store',
        });
        const ct = (res.headers.get('content-type') || '').toLowerCase();
        if (!res.ok || !ct.includes('application/json')) {
          cachedBackendAvailable = false;
          return false;
        }
        const data = (await res.json().catch(() => null)) as { status?: string } | null;
        cachedBackendAvailable = Boolean(data && data.status === 'ok');
        return cachedBackendAvailable;
      } catch {
        cachedBackendAvailable = false;
        return false;
      } finally {
        backendProbePromise = null;
      }
    })();
  }
  if (signal?.aborted) {
    throw new DOMException('Task cancelled by user.', 'AbortError');
  }
  return backendProbePromise;
}

async function runBrowserTesseractOcr(imageDataUrl: string): Promise<string> {
  try {
    const tesseract = await import('tesseract.js');
    const result = await tesseract.recognize(imageDataUrl, 'eng');
    return (result?.data?.text ?? '').trim();
  } catch {
    return '';
  }
}

async function postWorkspaceJson<T>(
  endpoint: string,
  payload: unknown,
  signal?: AbortSignal,
): Promise<T> {
  const hasBackend = await isWorkspaceBackendAvailable(signal);
  if (!hasBackend) {
    throw new StaticHostApiUnavailableError(endpoint, 405);
  }

  const url = resolveWorkspaceApiUrl(endpoint);
  let res: Response;
  try {
    res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
      signal,
    });
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      throw err;
    }
    cachedBackendAvailable = false;
    throw new StaticHostApiUnavailableError(endpoint, 0);
  }

  const contentType = (res.headers.get('content-type') || '').toLowerCase();
  const isJson = contentType.includes('application/json');

  // Static hosts (such as GitHub Pages / nginx) return HTTP 405 Method Not Allowed
  // or non-JSON 404/HTML SPA fallback when no Express backend is running.
  if (
    res.status === 405 ||
    (res.status === 404 && !isJson) ||
    (res.ok && contentType.includes('text/html'))
  ) {
    cachedBackendAvailable = false;
    throw new StaticHostApiUnavailableError(endpoint, res.status);
  }

  const data = (await res.json().catch(() => ({}))) as T & { error?: string };
  if (!res.ok) {
    throw new Error(
      data?.error || `Server request to ${endpoint} failed with status ${res.status}.`,
    );
  }
  return data;
}

/**
 * Parses any uploaded workspace file (PDF, DOC, DOCX, PPT, PPTX, TXT, PNG, JPG, JPEG)
 * using Alexandria's real parsing engines and Gemini multimodal extraction for images.
 */
export async function parseWorkspaceFile(
  file: File,
  existingId?: string,
): Promise<WorkspaceUploadedFile> {
  const format = detectWorkspaceFileFormat(file.name);
  if (!format) {
    throw new Error(
      `Unsupported file format "${file.name}". Supported: PDF, DOC, DOCX, PPT, PPTX, TXT, PNG, JPG, JPEG.`,
    );
  }

  const id = existingId ?? `ws-file-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
  const uploadedAt = formatNowShort();
  const baseRole = defaultRoleForFormat(format);

  if (format === 'PPTX') {
    const parsedTpl = await parseUploadedPptxTemplate(file);
    const extractedSlideText = parsedTpl.slides
      .flatMap((s) => (s.textBoxes ?? []).map((tb) => tb.sampleText))
      .filter((t) => Boolean(t?.trim()))
      .join('\n');
    const templateSummary = buildTemplateSummary(parsedTpl);
    const questionsFromSlides =
      extractedSlideText.length > 60
        ? analyzeQuestionQuality(
            parseQuestionsFromRawText(extractedSlideText, file.name, {
              excludeHindi: false,
              ignoreHandwritten: true,
              preserveMath: true,
              detectPassages: true,
            }),
          )
        : [];
    return {
      id,
      name: file.name,
      format,
      mimeType:
        file.type ||
        'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      sizeBytes: file.size,
      uploadedAt,
      status: 'ready',
      role: 'master-pptx',
      detectedRole: 'master-pptx',
      roleLockedByUser: false,
      detectedSubjects: [],
      slideCount: parsedTpl.slideCount,
      rawText: extractedSlideText,
      textExcerpt: extractedSlideText.slice(0, 2800),
      parsedQuestions: questionsFromSlides,
      pptxTemplate: parsedTpl,
      templateSummary,
    };
  }

  if (format === 'PDF' || format === 'DOCX' || format === 'TXT') {
    const parsed = await parseUploadedQuestionFile(file, {
      excludeHindi: false,
      ignoreHandwritten: true,
      preserveMath: true,
      detectPassages: true,
    });
    const questions = parsed.questions.map((q) => ({
      ...q,
      sourceFileName: file.name,
      sourceSetName: file.name.replace(/\.[^.]+$/, ''),
    }));
    const rawText = parsed.rawFullText || parsed.rawTextPreview || '';
    return {
      id,
      name: file.name,
      format,
      mimeType: file.type || 'application/octet-stream',
      sizeBytes: file.size,
      uploadedAt,
      status: 'ready',
      role: baseRole,
      detectedRole: baseRole,
      roleLockedByUser: false,
      detectedSubjects: [],
      pageCount: parsed.pageCount,
      rawText,
      textExcerpt: rawText.slice(0, 2800),
      parsedQuestions: questions,
      pageImages: parsed.pageImages,
    };
  }

  if (format === 'DOC' || format === 'PPT') {
    const buffer = await file.arrayBuffer();
    const rawText = extractLegacyBinaryOfficeText(buffer);
    const questions = rawText
      ? analyzeQuestionQuality(
          parseQuestionsFromRawText(rawText, file.name, {
            excludeHindi: false,
            ignoreHandwritten: true,
            preserveMath: true,
            detectPassages: true,
          }).map((q) => ({
            ...q,
            sourceFileName: file.name,
            sourceSetName: file.name.replace(/\.[^.]+$/, ''),
          })),
        )
      : [];
    return {
      id,
      name: file.name,
      format,
      mimeType: file.type || 'application/octet-stream',
      sizeBytes: file.size,
      uploadedAt,
      status: 'ready',
      role: baseRole,
      detectedRole: baseRole,
      roleLockedByUser: false,
      detectedSubjects: [],
      pageCount: Math.max(1, Math.ceil(rawText.length / 2200)),
      rawText,
      textExcerpt: rawText.slice(0, 2800),
      parsedQuestions: questions,
    };
  }

  // Image formats: PNG / JPG / JPEG — read data URL + extract questions via Gemini multimodal
  const imageDataUrl = await readFileAsDataUrl(file);
  const commaIdx = imageDataUrl.indexOf(',');
  const base64Data = commaIdx >= 0 ? imageDataUrl.slice(commaIdx + 1) : '';
  const safeMime =
    format === 'PNG' ? 'image/png' : 'image/jpeg';

  let rawText = '';
  let parsedQuestions: ExtractedQuestion[] = [];
  try {
    const extracted = await postWorkspaceJson<{
      rawText: string;
      questions: Array<{
        number: number;
        stem: string;
        options: string[];
        explanation?: string;
        hasDiagram?: boolean;
        topic?: string;
      }>;
    }>('/api/workspace/extract-from-image', {
      mimeType: safeMime,
      base64Data,
      fileName: file.name,
      excludeHindi: false,
    });
    rawText = extracted.rawText || '';
    parsedQuestions = analyzeQuestionQuality(
      (extracted.questions ?? []).map((q, idx) => {
        const opts = Array.isArray(q.options) ? q.options : [];
        return {
          id: `${id}-img-q-${idx + 1}`,
          number: typeof q.number === 'number' && q.number > 0 ? q.number : idx + 1,
          stem: (q.stem || '').trim(),
          options: [
            (opts[0] || '').trim(),
            (opts[1] || '').trim(),
            (opts[2] || '').trim(),
            (opts[3] || '').trim(),
          ],
          confidence: 0.94,
          explanation: q.explanation?.trim() || undefined,
          hasDiagram: Boolean(q.hasDiagram),
          topic: q.topic?.trim() || undefined,
          sourceFileName: file.name,
          sourceSetName: file.name.replace(/\.[^.]+$/, ''),
          sourceQuestionLabel: `Q.${typeof q.number === 'number' && q.number > 0 ? q.number : idx + 1}`,
        };
      }),
    );
  } catch (err) {
    if (isStaticHostApiUnavailable(err) && imageDataUrl) {
      rawText = await runBrowserTesseractOcr(imageDataUrl);
      if (rawText.length >= 25) {
        parsedQuestions = analyzeQuestionQuality(
          parseQuestionsFromRawText(rawText, file.name, {
            excludeHindi: false,
            ignoreHandwritten: true,
            preserveMath: true,
            detectPassages: true,
          }).map((q) => ({
            ...q,
            sourceFileName: file.name,
            sourceSetName: file.name.replace(/\.[^.]+$/, ''),
          })),
        );
      }
    } else {
      // Keep image uploaded and previewable even if OCR extraction needs retry later
      rawText = '';
    }
  }

  return {
    id,
    name: file.name,
    format,
    mimeType: safeMime,
    sizeBytes: file.size,
    uploadedAt,
    status: 'ready',
    role: parsedQuestions.length > 0 ? 'question-paper' : 'supporting',
    detectedRole: parsedQuestions.length > 0 ? 'question-paper' : 'supporting',
    roleLockedByUser: false,
    detectedSubjects: [],
    pageCount: 1,
    rawText,
    textExcerpt: rawText.slice(0, 2800),
    parsedQuestions,
    imageDataUrl,
  };
}

/**
 * Sends compact manifests of uploaded files to Gemini so Alexandria understands
 * each file's actual role, content, subjects, Hindi presence, and math notation.
 */
export async function analyzeWorkspaceFilesWithGemini(
  files: WorkspaceUploadedFile[],
  signal?: AbortSignal,
): Promise<
  Array<{
    fileId: string;
    detectedRole: WorkspaceFileRole;
    summary: string;
    detectedSubjects: string[];
    hasHindiContent: boolean;
    hasMathNotation: boolean;
    isAnswerKey: boolean;
  }>
> {
  if (files.length === 0) return [];
  const manifest = files.map((f) => ({
    id: f.id,
    name: f.name,
    format: f.format,
    sizeBytes: f.sizeBytes,
    pageCount: f.pageCount,
    slideCount: f.slideCount,
    parsedQuestionCount: f.parsedQuestions.length,
    templateSummary: f.templateSummary ?? '',
    textExcerpt: f.textExcerpt || f.rawText.slice(0, 2600),
  }));

  try {
    const data = await postWorkspaceJson<{
      analyses: Array<{
        fileId: string;
        detectedRole: WorkspaceFileRole;
        summary: string;
        detectedSubjects: string[];
        hasHindiContent: boolean;
        hasMathNotation: boolean;
        isAnswerKey: boolean;
      }>;
    }>('/api/workspace/analyze-files', { files: manifest }, signal);

    return data.analyses ?? [];
  } catch (err) {
    if (isStaticHostApiUnavailable(err)) {
      return analyzeWorkspaceFilesLocally(files);
    }
    throw err;
  }
}

/**
 * Uses Gemini Task Planning Engine to convert natural language instructions +
 * uploaded files + active conversation session context into a structured plan.
 */
export async function planWorkspaceTaskWithGemini(params: {
  instruction: string;
  files: WorkspaceUploadedFile[];
  activeQuestionsCount: number;
  activeTemplateFileId: string | null;
  activePptxConfig: WorkspacePptxConfig;
  recentTurns: Array<{ role: 'user' | 'assistant'; text: string }>;
  existingOutputs: Array<{ fileName: string; format: string; questionCount: number; slideCount?: number }>;
  signal?: AbortSignal;
}): Promise<AiWorkspaceTaskPlan> {
  const fileManifest = params.files.map((f) => ({
    id: f.id,
    name: f.name,
    format: f.format,
    role: f.role,
    roleLockedByUser: f.roleLockedByUser,
    parsedQuestionCount: f.parsedQuestions.length,
    slideCount: f.slideCount,
    detectedSubjects: f.detectedSubjects,
    aiSummary: f.aiSummary ?? '',
    templateSummary: f.templateSummary ?? '',
    textExcerpt: f.textExcerpt.slice(0, 1100),
  }));

  try {
    const data = await postWorkspaceJson<{ plan: AiWorkspaceTaskPlan }>(
      '/api/workspace/plan',
      {
        instruction: params.instruction,
        files: fileManifest,
        sessionState: {
          activeQuestionsCount: params.activeQuestionsCount,
          activeTemplateFileId: params.activeTemplateFileId,
          activePptxConfig: params.activePptxConfig,
          existingOutputs: params.existingOutputs.slice(-6),
          recentTurns: params.recentTurns.slice(-8),
        },
      },
      params.signal,
    );

    return data.plan;
  } catch (err) {
    if (isStaticHostApiUnavailable(err)) {
      return planWorkspaceTaskLocally({
        instruction: params.instruction,
        files: params.files,
        activeQuestionsCount: params.activeQuestionsCount,
        activeTemplateFileId: params.activeTemplateFileId,
        activePptxConfig: params.activePptxConfig,
        existingOutputs: params.existingOutputs,
      });
    }
    throw err;
  }
}

function checkAborted(signal?: AbortSignal) {
  if (signal?.aborted) {
    throw new DOMException('Task cancelled by user.', 'AbortError');
  }
}

function buildReferenceAnswerMap(referenceFiles: WorkspaceUploadedFile[]): Map<number, string> {
  const answerMap = new Map<number, string>();
  for (const ref of referenceFiles) {
    // Check parsed questions first
    for (const q of ref.parsedQuestions) {
      if (q.explanation?.trim()) {
        answerMap.set(q.number, q.explanation.trim());
      }
    }
    // Parse standard answer key patterns like "1. (A) Explanation..." or "Q1: B - ..."
    const lines = (ref.rawText || '').split(/\r?\n/);
    for (const rawLine of lines) {
      const line = rawLine.trim();
      const match = line.match(
        /^(?:Q\.?\s*)?(\d{1,4})[.):\-\s]+(?:\(?([A-E])\)?[\s\-:.)]*)?(.{2,300})$/i,
      );
      if (match) {
        const num = parseInt(match[1], 10);
        if (Number.isFinite(num) && num > 0 && !answerMap.has(num)) {
          const letter = match[2] ? `Answer: (${match[2].toUpperCase()}) ` : '';
          answerMap.set(num, `${letter}${match[3].trim()}`.trim());
        }
      }
    }
  }
  return answerMap;
}

async function buildDuplicateComparisonDocxBlob(params: {
  title: string;
  sourceFiles: string[];
  report: WorkspaceDuplicateReportData;
}): Promise<Blob> {
  const children: Paragraph[] = [
    new Paragraph({
      text: params.title,
      heading: HeadingLevel.HEADING_1,
    }),
    new Paragraph({
      children: [
        new TextRun({
          text: `Compared Files: ${params.sourceFiles.join(', ')}`,
          italics: true,
          size: 20,
        }),
      ],
      spacing: { after: 160 },
    }),
    new Paragraph({
      children: [
        new TextRun({
          text: `Summary: ${params.report.exactCount} exact duplicate pair(s) and ${params.report.similarCount} similar question pair(s) identified.`,
          bold: true,
          size: 22,
        }),
      ],
      spacing: { after: 280 },
    }),
  ];

  if (params.report.pairs.length === 0) {
    children.push(
      new Paragraph({
        text: 'No duplicate or near-duplicate questions were found across the compared documents.',
        spacing: { after: 200 },
      }),
    );
  } else {
    params.report.pairs.forEach((pair, idx) => {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: `${idx + 1}. [${pair.kind === 'exact' ? 'EXACT DUPLICATE' : 'SIMILAR'} · ${pair.similarityPct}% match] `,
              bold: true,
              size: 22,
            }),
            new TextRun({ text: pair.reason, italics: true, size: 20 }),
          ],
          spacing: { before: 180, after: 80 },
        }),
        new Paragraph({
          children: [
            new TextRun({
              text: `Source A (${pair.leftFile} · Q.${pair.leftNumber}): `,
              bold: true,
              size: 20,
            }),
            new TextRun({ text: pair.leftStem, size: 20 }),
          ],
          spacing: { after: 60 },
        }),
        new Paragraph({
          children: [
            new TextRun({
              text: `Source B (${pair.rightFile} · Q.${pair.rightNumber}): `,
              bold: true,
              size: 20,
            }),
            new TextRun({ text: pair.rightStem, size: 20 }),
          ],
          spacing: { after: 160 },
        }),
      );
    });
  }

  const doc = new Document({ sections: [{ children }] });
  return Packer.toBlob(doc);
}

export interface ExecuteWorkspacePlanResult {
  summaryText: string;
  workingQuestions: ExtractedQuestion[];
  activePptxConfig: WorkspacePptxConfig;
  activeTemplateFileId: string | null;
  outputs: WorkspaceOutputArtifact[];
  duplicateReport?: WorkspaceDuplicateReportData;
  qcWarnings: WorkspaceQualityWarning[];
  qcSummary: string;
}

/**
 * Executes an approved AI Workspace Task Plan end-to-end:
 * reads files, extracts/filters/merges/compares questions, runs QC checks,
 * and generates real downloadable DOCX / PPTX / PDF / TXT / XLSX files.
 */
export async function executeWorkspaceTaskPlan(params: {
  plan: AiWorkspaceTaskPlan;
  instruction: string;
  files: WorkspaceUploadedFile[];
  activeQuestions: ExtractedQuestion[];
  activePptxConfig: WorkspacePptxConfig;
  activeTemplateFileId: string | null;
  fallbackTemplate: PptxTemplate;
  darkTheme: boolean;
  signal?: AbortSignal;
  onStepUpdate: (steps: WorkspaceTaskStep[], currentStageText: string) => void;
}): Promise<ExecuteWorkspacePlanResult> {
  const {
    plan,
    instruction,
    files,
    activeQuestions,
    fallbackTemplate,
    darkTheme,
    signal,
    onStepUpdate,
  } = params;

  const liveSteps: WorkspaceTaskStep[] = (plan.steps?.length
    ? plan.steps
    : [
        { id: 's1', label: 'Reading uploaded files', operationType: 'read' as const },
        { id: 's2', label: 'Processing questions', operationType: 'extract' as const },
        { id: 's3', label: 'Running quality control', operationType: 'validate' as const },
        { id: 's4', label: 'Exporting final file', operationType: 'export' as const },
      ]
  ).map((s) => ({ ...s, status: 'pending' as const }));

  const advanceStep = (
    opTypes: WorkspaceTaskStep['operationType'][],
    stageLabel: string,
  ) => {
    let markedRunning = false;
    for (const s of liveSteps) {
      if (s.status === 'running') {
        s.status = 'completed';
      }
      if (!markedRunning && s.status === 'pending' && opTypes.includes(s.operationType)) {
        s.status = 'running';
        markedRunning = true;
      }
    }
    if (!markedRunning) {
      const nextPending = liveSteps.find((s) => s.status === 'pending');
      if (nextPending) nextPending.status = 'running';
    }
    onStepUpdate(
      liveSteps.map((s) => ({ ...s })),
      stageLabel,
    );
  };

  // Pure analytical Q&A without file generation
  if (plan.intent === 'analyze-qa' && plan.operations.outputs.length === 0) {
    advanceStep(['read', 'analyze'], 'Analyzing uploaded documents...');
    checkAborted(signal);
    for (const s of liveSteps) s.status = 'completed';
    onStepUpdate(
      liveSteps.map((s) => ({ ...s })),
      'Analysis complete',
    );
    return {
      summaryText: plan.directAnswer || plan.summary,
      workingQuestions: activeQuestions,
      activePptxConfig: params.activePptxConfig,
      activeTemplateFileId: params.activeTemplateFileId,
      outputs: [],
      qcWarnings: [],
      qcSummary: 'Document analysis completed without modifying source files.',
    };
  }

  // ── Phase 1: Select & read relevant files ───────────────────────────────────
  advanceStep(['read'], 'Reading uploaded files...');
  checkAborted(signal);

  const fileById = new Map(files.map((f) => [f.id, f]));
  const selectedSourceFiles: WorkspaceUploadedFile[] = [];

  if (plan.relevantFileIds.length > 0) {
    if (plan.operations.preserveUploadedOrder) {
      const relevantSet = new Set(plan.relevantFileIds);
      for (const f of files) {
        if (relevantSet.has(f.id) && f.role !== 'master-pptx') {
          selectedSourceFiles.push(f);
        }
      }
    } else {
      for (const id of plan.relevantFileIds) {
        const f = fileById.get(id);
        if (f && f.role !== 'master-pptx') selectedSourceFiles.push(f);
      }
    }
  }

  // Fallback if Gemini didn't include source files when not reusing session questions
  if (selectedSourceFiles.length === 0 && !plan.useActiveSessionQuestions) {
    for (const f of files) {
      if (f.role !== 'master-pptx' && (f.parsedQuestions.length > 0 || f.rawText.trim().length > 40)) {
        selectedSourceFiles.push(f);
      }
    }
  }

  // Identify master PPTX template (if uploaded or active in session)
  let resolvedTemplateFile: WorkspaceUploadedFile | undefined;
  if (plan.templateFileId && fileById.get(plan.templateFileId)?.pptxTemplate) {
    resolvedTemplateFile = fileById.get(plan.templateFileId);
  }
  if (!resolvedTemplateFile && params.activeTemplateFileId) {
    const activeTpl = fileById.get(params.activeTemplateFileId);
    if (activeTpl?.pptxTemplate) resolvedTemplateFile = activeTpl;
  }
  if (!resolvedTemplateFile) {
    resolvedTemplateFile = files.find(
      (f) => f.role === 'master-pptx' && Boolean(f.pptxTemplate),
    );
  }
  if (!resolvedTemplateFile) {
    resolvedTemplateFile = files.find((f) => Boolean(f.pptxTemplate));
  }

  const referenceFiles: WorkspaceUploadedFile[] = (plan.referenceFileIds ?? [])
    .map((id) => fileById.get(id))
    .filter((f): f is WorkspaceUploadedFile => Boolean(f));
  if (referenceFiles.length === 0) {
    files.forEach((f) => {
      if (
        (f.role === 'reference' || f.isAnswerKey) &&
        !selectedSourceFiles.some((sf) => sf.id === f.id)
      ) {
        referenceFiles.push(f);
      }
    });
  }

  // ── Phase 2: Extract & group complete questions ─────────────────────────────
  advanceStep(['extract'], 'Extracting and verifying question structure...');
  checkAborted(signal);

  let workingQuestions: ExtractedQuestion[] = [];
  const sourceFileNames: string[] = [];

  if (plan.useActiveSessionQuestions && activeQuestions.length > 0) {
    workingQuestions = activeQuestions.map((q) => ({ ...q, options: [...q.options] as [string, string, string, string] }));
    const seenNames = new Set<string>();
    workingQuestions.forEach((q) => {
      const n = q.sourceFileName || q.sourceSetName;
      if (n && !seenNames.has(n)) {
        seenNames.add(n);
        sourceFileNames.push(n);
      }
    });
  } else {
    for (const sf of selectedSourceFiles) {
      checkAborted(signal);
      sourceFileNames.push(sf.name);
      let fileQs = sf.parsedQuestions;

      // If regex parser found 0 questions and this is a scanned PDF with rendered page images, run Gemini vision OCR
      if (fileQs.length === 0 && sf.pageImages && sf.pageImages.length > 0) {
        const pagesToScan = sf.pageImages.slice(0, 10);
        const scannedQuestions: ExtractedQuestion[] = [];
        for (let pIdx = 0; pIdx < pagesToScan.length; pIdx += 1) {
          checkAborted(signal);
          onStepUpdate(
            liveSteps.map((s) => ({ ...s })),
            `Running AI OCR on scanned page ${pIdx + 1} of ${pagesToScan.length} (${sf.name})...`,
          );
          const dataUrl = pagesToScan[pIdx];
          const commaPos = dataUrl.indexOf(',');
          const b64 = commaPos >= 0 ? dataUrl.slice(commaPos + 1) : '';
          const mimeMatch = dataUrl.match(/^data:(image\/[a-zA-Z0-9+.-]+);base64,/);
          const mime = mimeMatch ? mimeMatch[1] : 'image/jpeg';
          if (!b64) continue;
          try {
            const ocrRes = await postWorkspaceJson<{
              rawText: string;
              questions: Array<{
                number: number;
                stem: string;
                options: string[];
                explanation?: string;
                hasDiagram?: boolean;
                topic?: string;
              }>;
            }>(
              '/api/workspace/extract-from-image',
              {
                mimeType: mime === 'image/png' ? 'image/png' : 'image/jpeg',
                base64Data: b64,
                fileName: `${sf.name} (Page ${pIdx + 1})`,
                excludeHindi: Boolean(plan.operations.excludeHindi),
              },
              signal,
            );
            (ocrRes.questions ?? []).forEach((q, qIdx) => {
              const opts = Array.isArray(q.options) ? q.options : [];
              const qNum =
                typeof q.number === 'number' && q.number > 0
                  ? q.number
                  : scannedQuestions.length + qIdx + 1;
              scannedQuestions.push({
                id: `${sf.id}-ocr-p${pIdx + 1}-q${qIdx + 1}`,
                number: qNum,
                stem: (q.stem || '').trim(),
                options: [
                  (opts[0] || '').trim(),
                  (opts[1] || '').trim(),
                  (opts[2] || '').trim(),
                  (opts[3] || '').trim(),
                ],
                confidence: 0.92,
                explanation: q.explanation?.trim() || undefined,
                hasDiagram: Boolean(q.hasDiagram),
                topic: q.topic?.trim() || undefined,
                sourcePage: pIdx + 1,
                sourceFileName: sf.name,
                sourceSetName: sf.name.replace(/\.[^.]+$/, ''),
                sourceQuestionLabel: `Q.${qNum}`,
              });
            });
          } catch (ocrErr) {
            if (isStaticHostApiUnavailable(ocrErr)) {
              const ocrText = await runBrowserTesseractOcr(dataUrl);
              if (ocrText.length >= 25) {
                const pageQs = parseQuestionsFromRawText(ocrText, sf.name, {
                  excludeHindi: Boolean(plan.operations.excludeHindi),
                  ignoreHandwritten: true,
                  preserveMath: true,
                  detectPassages: true,
                });
                pageQs.forEach((q, qIdx) => {
                  scannedQuestions.push({
                    ...q,
                    id: `${sf.id}-ocr-p${pIdx + 1}-q${qIdx + 1}`,
                    sourcePage: pIdx + 1,
                    sourceFileName: sf.name,
                    sourceSetName: sf.name.replace(/\.[^.]+$/, ''),
                    sourceQuestionLabel: `Q.${q.number}`,
                  });
                });
              }
            }
            // Continue scanning remaining pages if one page fails
          }
        }
        if (scannedQuestions.length > 0) {
          fileQs = analyzeQuestionQuality(scannedQuestions);
        }
      }

      // If regex parser found 0 questions but the file has substantial text, use Gemini extraction
      if (fileQs.length === 0 && sf.rawText.trim().length >= 50) {
        onStepUpdate(
          liveSteps.map((s) => ({ ...s })),
          `Using AI to extract structured questions from ${sf.name}...`,
        );
        try {
          const aiExtracted = await postWorkspaceJson<{
            questions: Array<{
              number: number;
              stem: string;
              options: string[];
              passageTitle?: string;
              passageText?: string;
              explanation?: string;
              topic?: string;
            }>;
          }>(
            '/api/workspace/extract-from-text',
            {
              rawText: sf.rawText.slice(0, 68000),
              fileName: sf.name,
              excludeHindi: Boolean(plan.operations.excludeHindi),
            },
            signal,
          );
          fileQs = analyzeQuestionQuality(
            (aiExtracted.questions ?? []).map((q, idx) => {
              const opts = Array.isArray(q.options) ? q.options : [];
              const qNum =
                typeof q.number === 'number' && q.number > 0 ? q.number : idx + 1;
              return {
                id: `${sf.id}-ai-q-${idx + 1}`,
                number: qNum,
                stem: (q.stem || '').trim(),
                options: [
                  (opts[0] || '').trim(),
                  (opts[1] || '').trim(),
                  (opts[2] || '').trim(),
                  (opts[3] || '').trim(),
                ],
                passageTitle: q.passageTitle?.trim() || undefined,
                passageText: q.passageText?.trim() || undefined,
                explanation: q.explanation?.trim() || undefined,
                topic: q.topic?.trim() || undefined,
                confidence: 0.95,
                sourceFileName: sf.name,
                sourceSetName: sf.name.replace(/\.[^.]+$/, ''),
                sourceQuestionLabel: `Q.${qNum}`,
              };
            }),
          );
        } catch (extractErr) {
          if (!isStaticHostApiUnavailable(extractErr)) {
            throw extractErr;
          }
        }
      }

      const cloned = fileQs.map((q, idx) => ({
        ...q,
        id: `${sf.id}::${q.id || `q-${idx + 1}`}`,
        options: [...q.options] as [string, string, string, string],
        sourceFileName: q.sourceFileName || sf.name,
        sourceSetName: q.sourceSetName || sf.name.replace(/\.[^.]+$/, ''),
      }));
      workingQuestions.push(...cloned);
    }
  }

  if (workingQuestions.length === 0) {
    throw new Error(
      'No extractable questions were found in the selected files. Upload a question paper (PDF, DOCX, TXT, or exam image) or assign its role as "Question paper".',
    );
  }

  // Enrich with reference answer key explanations if provided
  if (referenceFiles.length > 0) {
    const answerMap = buildReferenceAnswerMap(referenceFiles);
    if (answerMap.size > 0) {
      workingQuestions = workingQuestions.map((q) => {
        if (!q.explanation && answerMap.has(q.number)) {
          return { ...q, explanation: answerMap.get(q.number) };
        }
        return q;
      });
    }
  }

  // ── Phase 3: Subject / Topic Classification & Filtering (Gemini) ────────────
  const targetSubjects = (plan.operations.subjectFilter ?? []).filter((s) =>
    Boolean(s?.trim()),
  );
  if (targetSubjects.length > 0) {
    advanceStep(
      ['filter'],
      `Filtering questions for ${targetSubjects.join(', ')} with Gemini...`,
    );
    checkAborted(signal);

    const matchingIds = new Set<string>();
    const topicById = new Map<string, string>();
    const batchSize = 80;

    for (let i = 0; i < workingQuestions.length; i += batchSize) {
      checkAborted(signal);
      const batch = workingQuestions.slice(i, i + batchSize);
      let classifications: Array<{
        id: string;
        subject: string;
        topic: string;
        matchesTarget: boolean;
      }> = [];
      try {
        const res = await postWorkspaceJson<{
          classifications: Array<{
            id: string;
            subject: string;
            topic: string;
            matchesTarget: boolean;
          }>;
        }>(
          '/api/workspace/classify-questions',
          {
            targetSubjects,
            instruction,
            questions: batch.map((q) => ({
              id: q.id,
              number: q.number,
              stem: q.stem.slice(0, 480),
              optionsPreview: q.options.filter(Boolean).join(' | ').slice(0, 220),
            })),
          },
          signal,
        );
        classifications = res.classifications ?? [];
      } catch (classifyErr) {
        if (isStaticHostApiUnavailable(classifyErr)) {
          classifications = classifyQuestionsLocally(batch, targetSubjects);
        } else {
          throw classifyErr;
        }
      }

      for (const c of classifications) {
        if (c.matchesTarget) {
          matchingIds.add(c.id);
        }
        if (c.topic || c.subject) {
          topicById.set(c.id, c.topic ? `${c.subject} · ${c.topic}` : c.subject);
        }
      }
    }

    workingQuestions = workingQuestions
      .filter((q) => matchingIds.has(q.id))
      .map((q) => ({
        ...q,
        topic: topicById.get(q.id) ?? q.topic,
      }));

    if (workingQuestions.length === 0) {
      throw new Error(
        `No questions matching "${targetSubjects.join(', ')}" were found in the uploaded files.`,
      );
    }
  }

  // Apply explicit question number range if requested
  if (
    typeof plan.operations.rangeFrom === 'number' ||
    typeof plan.operations.rangeTo === 'number'
  ) {
    const fromN = plan.operations.rangeFrom ?? 1;
    const toN = plan.operations.rangeTo ?? Number.MAX_SAFE_INTEGER;
    const asksFirstN = /\bfirst\s+\d+\b/i.test(instruction);
    if (asksFirstN && fromN === 1 && Number.isFinite(toN)) {
      workingQuestions = workingQuestions.slice(0, toN);
    } else {
      const byNumber = workingQuestions.filter(
        (q) => q.number >= fromN && q.number <= toN,
      );
      workingQuestions =
        byNumber.length > 0
          ? byNumber
          : workingQuestions.slice(Math.max(0, fromN - 1), toN);
    }
  }

  // Apply Hindi removal if requested
  if (plan.operations.excludeHindi) {
    workingQuestions = workingQuestions.map((q) => ({
      ...q,
      stem: stripHindiText(q.stem),
      options: q.options.map((opt) => stripHindiText(opt)) as [
        string,
        string,
        string,
        string,
      ],
      optionE: q.optionE ? stripHindiText(q.optionE) : undefined,
      passageText: q.passageText ? stripHindiText(q.passageText) : undefined,
      explanation: q.explanation ? stripHindiText(q.explanation) : undefined,
    }));
  }

  // ── Phase 4: Duplicate Comparison / Deduplication ───────────────────────────
  let duplicateReport: WorkspaceDuplicateReportData | undefined;
  const shouldCheckDupes =
    plan.intent === 'compare-duplicates' ||
    plan.operations.deduplicateMode !== 'none' ||
    selectedSourceFiles.length > 1;

  if (shouldCheckDupes) {
    advanceStep(['dedupe', 'merge'], 'Checking for duplicate and similar questions...');
    checkAborted(signal);

    // Group questions into synthetic QuestionSets by sourceFileName for Alexandria's duplicate engine
    const groupedByFile = new Map<string, ExtractedQuestion[]>();
    for (const q of workingQuestions) {
      const key = q.sourceFileName || q.sourceSetName || 'Uploaded Document';
      const arr = groupedByFile.get(key) ?? [];
      arr.push(q);
      groupedByFile.set(key, arr);
    }
    const syntheticSets: QuestionSet[] = Array.from(groupedByFile.entries()).map(
      ([fname, qs], idx) => ({
        id: `ws-set-${idx}`,
        name: fname.replace(/\.[^.]+$/, ''),
        subject: fname.replace(/\.[^.]+$/, ''),
        sourceFileName: fname,
        fileType: fname.toLowerCase().endsWith('.docx') ? 'DOCX' : 'PDF',
        pageCount: 1,
        totalCount: qs.length,
        questions: qs,
        createdAt: formatNowShort(),
      }),
    );

    const { selectedItems } = buildCompiledSections({
      activeSets: syntheticSets,
      deselectedKeys: new Set(),
      customSectionHeadings: {},
      mergedQuestionOverrides: {},
      numberingMode: plan.operations.continuousNumbering ? 'sequential' : 'original',
      customStartNumber: 1,
      customNumberPrefix: '',
      removeHindi: Boolean(plan.operations.excludeHindi),
    });

    const detected = detectDuplicatesAndSimilarities(selectedItems);
    const allPairs = [...detected.exactMatches, ...detected.similarMatches];
    if (
      plan.intent === 'compare-duplicates' ||
      plan.operations.deduplicateMode !== 'none' ||
      allPairs.length > 0
    ) {
      duplicateReport = {
        exactCount: detected.exactMatches.length,
        similarCount: detected.similarMatches.length,
        pairs: allPairs.map((p) => ({
          id: p.id,
          kind: p.kind,
          similarityPct: p.similarityPct,
          reason: p.reason,
          leftFile: p.left.sourceFileName,
          leftNumber: p.left.originalNumber,
          leftStem: p.left.question.stem,
          rightFile: p.right.sourceFileName,
          rightNumber: p.right.originalNumber,
          rightStem: p.right.question.stem,
        })),
      };
    }

    if (plan.operations.deduplicateMode === 'remove-exact' && detected.exactMatches.length > 0) {
      const removeIds = new Set(detected.exactMatches.map((m) => m.right.question.id));
      workingQuestions = workingQuestions.filter((q) => !removeIds.has(q.id));
    }
  }

  // Apply continuous sequential numbering if requested (preserving original in sourceQuestionLabel)
  if (plan.operations.continuousNumbering && !plan.operations.preserveOriginalNumbering) {
    workingQuestions = workingQuestions.map((q, idx) => ({
      ...q,
      sourceQuestionLabel: q.sourceQuestionLabel ?? `Q.${q.number}`,
      number: idx + 1,
    }));
  }

  // Run question-level QC
  workingQuestions = analyzeQuestionQuality(workingQuestions);

  // ── Phase 5: Merge PPTX Formatting State ────────────────────────────────────
  // Supplement Gemini's pptxFormatting with deterministic parsing of explicit
  // formatting directives in the user's instruction (e.g., "font to 26", "two columns",
  // "yellow options") so optional schema fields are never silently dropped.
  const localCmd = parseLocalSlideCommand(instruction, {
    currentSlideIndex: params.activePptxConfig.selectedSlideIdx || 1,
  });
  const localPatch = localCmd.settingsPatch ?? {};
  const localStyle = localPatch.customStyle ?? {};
  const incomingPptx = {
    ...(localPatch.placementMode ? { placementMode: localPatch.placementMode } : {}),
    ...(localPatch.optionLayout ? { optionLayout: localPatch.optionLayout } : {}),
    ...(localStyle.fontFamily ? { fontFamily: localStyle.fontFamily } : {}),
    ...(typeof localStyle.questionFontSizePt === 'number'
      ? { questionFontSizePt: localStyle.questionFontSizePt }
      : typeof localPatch.fontSizePt === 'number'
        ? { questionFontSizePt: localPatch.fontSizePt }
        : {}),
    ...(typeof localStyle.optionFontSizePt === 'number'
      ? { optionFontSizePt: localStyle.optionFontSizePt }
      : typeof localPatch.optionFontSizePt === 'number'
        ? { optionFontSizePt: localPatch.optionFontSizePt }
        : {}),
    ...(localStyle.textColorHex ? { textColorHex: localStyle.textColorHex } : {}),
    ...(localStyle.optionColorHex ? { optionColorHex: localStyle.optionColorHex } : {}),
    ...(typeof localStyle.boldStem === 'boolean' ? { boldStem: localStyle.boldStem } : {}),
    ...(typeof localStyle.boldOptions === 'boolean'
      ? { boldOptions: localStyle.boldOptions }
      : {}),
    ...(typeof localStyle.italicStem === 'boolean'
      ? { italicStem: localStyle.italicStem }
      : {}),
    ...(localStyle.align ? { align: localStyle.align } : {}),
    ...(typeof localStyle.lineSpacingPct === 'number'
      ? { lineSpacingPct: localStyle.lineSpacingPct }
      : {}),
    ...(typeof localStyle.paragraphSpacingPt === 'number'
      ? { paragraphSpacingPt: localStyle.paragraphSpacingPt }
      : {}),
    ...(localStyle.questionHeading
      ? { questionHeading: localStyle.questionHeading }
      : {}),
    ...(plan.operations.pptxFormatting ?? {}),
  };
  const nextPptxConfig: WorkspacePptxConfig = {
    ...params.activePptxConfig,
    ...(incomingPptx.placementMode ? { placementMode: incomingPptx.placementMode } : {}),
    ...(incomingPptx.optionLayout ? { optionLayout: incomingPptx.optionLayout } : {}),
    ...(incomingPptx.fontFamily ? { fontFamily: incomingPptx.fontFamily } : {}),
    ...(typeof incomingPptx.questionFontSizePt === 'number' &&
    incomingPptx.questionFontSizePt >= 10
      ? { questionFontSizePt: incomingPptx.questionFontSizePt }
      : {}),
    ...(typeof incomingPptx.optionFontSizePt === 'number' &&
    incomingPptx.optionFontSizePt >= 10
      ? { optionFontSizePt: incomingPptx.optionFontSizePt }
      : {}),
    ...(typeof incomingPptx.textColorHex === 'string' &&
    /^#[0-9A-Fa-f]{6}$/.test(incomingPptx.textColorHex.trim())
      ? { textColorHex: incomingPptx.textColorHex.trim().toUpperCase() }
      : {}),
    ...(typeof incomingPptx.optionColorHex === 'string' &&
    /^#[0-9A-Fa-f]{6}$/.test(incomingPptx.optionColorHex.trim())
      ? { optionColorHex: incomingPptx.optionColorHex.trim().toUpperCase() }
      : {}),
    ...(typeof incomingPptx.boldStem === 'boolean'
      ? { boldStem: incomingPptx.boldStem }
      : {}),
    ...(typeof incomingPptx.boldOptions === 'boolean'
      ? { boldOptions: incomingPptx.boldOptions }
      : {}),
    ...(typeof incomingPptx.italicStem === 'boolean'
      ? { italicStem: incomingPptx.italicStem }
      : {}),
    ...(incomingPptx.align ? { align: incomingPptx.align } : {}),
    ...(typeof incomingPptx.lineSpacingPct === 'number' &&
    incomingPptx.lineSpacingPct > 0
      ? {
          lineSpacingPct: Math.min(
            250,
            Math.max(
              80,
              incomingPptx.lineSpacingPct <= 4
                ? Math.round(incomingPptx.lineSpacingPct * 100)
                : Math.round(incomingPptx.lineSpacingPct),
            ),
          ),
        }
      : {}),
    ...(typeof incomingPptx.paragraphSpacingPt === 'number'
      ? { paragraphSpacingPt: incomingPptx.paragraphSpacingPt }
      : {}),
    // MANDATORY RULE: default 1 complete question per slide unless explicitly 2 or 3
    questionsPerSlide:
      incomingPptx.questionsPerSlide === 2 || incomingPptx.questionsPerSlide === 3
        ? incomingPptx.questionsPerSlide
        : params.activePptxConfig.questionsPerSlide || 1,
    includeSectionSlides:
      typeof incomingPptx.includeSectionSlides === 'boolean'
        ? incomingPptx.includeSectionSlides
        : params.activePptxConfig.includeSectionSlides,
    includeAnswerSlides:
      typeof incomingPptx.includeAnswerSlides === 'boolean'
        ? incomingPptx.includeAnswerSlides
        : params.activePptxConfig.includeAnswerSlides,
    includeExplanationSlides:
      typeof incomingPptx.includeExplanationSlides === 'boolean'
        ? incomingPptx.includeExplanationSlides
        : params.activePptxConfig.includeExplanationSlides,
    questionHeading:
      incomingPptx.questionHeading !== undefined
        ? incomingPptx.questionHeading
        : params.activePptxConfig.questionHeading,
    preserveTemplateElements:
      typeof incomingPptx.preserveTemplateElements === 'boolean'
        ? incomingPptx.preserveTemplateElements
        : true,
    selectedSlideIdx:
      typeof incomingPptx.selectedSlideIdx === 'number' &&
      incomingPptx.selectedSlideIdx >= 1
        ? incomingPptx.selectedSlideIdx
        : params.activePptxConfig.selectedSlideIdx || 1,
    autoFit:
      typeof incomingPptx.autoFit === 'boolean'
        ? incomingPptx.autoFit
        : params.activePptxConfig.autoFit,
  };

  // If no explicit outputs were specified for non-QA tasks, infer a sensible real output
  let requestedOutputs = [...(plan.operations.outputs ?? [])];
  if (requestedOutputs.length === 0) {
    if (plan.intent === 'generate-pptx' || plan.intent === 'modify-pptx') {
      requestedOutputs = [
        {
          format: 'PPTX',
          fileName: 'Alexandria_Questions_Deck.pptx',
          title: 'Alexandria Question Presentation',
        },
      ];
    } else if (plan.intent === 'compare-duplicates') {
      requestedOutputs = [
        {
          format: 'DOCX',
          fileName: 'Duplicate_Comparison_Report.docx',
          title: 'Duplicate Question Comparison Report',
        },
      ];
    } else {
      requestedOutputs = [
        {
          format: 'DOCX',
          fileName: 'Extracted_Questions.docx',
          title: 'Extracted Questions',
        },
      ];
    }
  }

  // ── Phase 6: Quality Control & File Generation ──────────────────────────────
  const allQcWarnings: WorkspaceQualityWarning[] = [];
  const generatedOutputs: WorkspaceOutputArtifact[] = [];

  // Question-level QC warnings
  workingQuestions.forEach((q) => {
    const missingOpts = ['A', 'B', 'C', 'D'].filter(
      (_, i) => q.questionType !== 'numerical' && !q.options[i]?.trim(),
    );
    if (missingOpts.length > 0 && q.questionType !== 'true-false') {
      allQcWarnings.push({
        id: `qc-opt-${q.id}`,
        severity: 'warning',
        category: 'Missing Options',
        questionNumber: q.number,
        message: `Q.${q.number} is missing option(s): ${missingOpts.join(', ')}.`,
      });
    }
    if (q.uncertainMath && q.uncertainMath.length > 0) {
      allQcWarnings.push({
        id: `qc-math-${q.id}`,
        severity: 'warning',
        category: 'Math Notation',
        questionNumber: q.number,
        message: `Q.${q.number} has uncertain math expression(s) to verify: ${q.uncertainMath.slice(0, 2).join(', ')}.`,
      });
    }
    if (!q.stem.trim()) {
      allQcWarnings.push({
        id: `qc-stem-${q.id}`,
        severity: 'error',
        category: 'Empty Stem',
        questionNumber: q.number,
        message: `Q.${q.number} has an empty question statement.`,
      });
    }
  });

  // Build compilation sections once for DOCX / PDF / TXT / XLSX outputs
  const groupedForExport = new Map<string, ExtractedQuestion[]>();
  for (const q of workingQuestions) {
    const key = q.sourceFileName || q.sourceSetName || 'Extracted Questions';
    const arr = groupedForExport.get(key) ?? [];
    arr.push(q);
    groupedForExport.set(key, arr);
  }
  const exportSets: QuestionSet[] = Array.from(groupedForExport.entries()).map(
    ([fname, qs], idx) => ({
      id: `ws-exp-${idx}`,
      name: fname.replace(/\.[^.]+$/, ''),
      subject:
        targetSubjects.length > 0
          ? targetSubjects.join(' & ')
          : fname.replace(/\.[^.]+$/, ''),
      sourceFileName: fname,
      fileType: fname.toLowerCase().endsWith('.docx') ? 'DOCX' : 'PDF',
      pageCount: 1,
      totalCount: qs.length,
      questions: qs,
      createdAt: formatNowShort(),
    }),
  );

  for (const outSpec of requestedOutputs) {
    checkAborted(signal);
    const outFileName = sanitizeOutputFilename(
      outSpec.fileName,
      outSpec.title || 'Alexandria_Export',
      outSpec.format,
    );

    if (outSpec.format === 'PPTX') {
      advanceStep(
        ['template', 'format'],
        resolvedTemplateFile?.pptxTemplate
          ? `Loading master template "${resolvedTemplateFile.name}" and mapping ${workingQuestions.length} question slides...`
          : `Building PowerPoint slides for ${workingQuestions.length} questions...`,
      );
      checkAborted(signal);

      const effectiveTemplate: PptxTemplate =
        resolvedTemplateFile?.pptxTemplate ?? fallbackTemplate;
      const slideIdx = Math.min(
        Math.max(1, nextPptxConfig.selectedSlideIdx),
        effectiveTemplate.slides.length || 1,
      );
      const slideMeta =
        effectiveTemplate.slides.find((s) => s.index === slideIdx) ??
        effectiveTemplate.slides[0];

      // Determine placement: if user uploaded a master template and didn't request left/right/full-width, use template placeholder
      const effectivePlacement =
        nextPptxConfig.placementMode === 'template' &&
        !effectiveTemplate.isUploadedMaster
          ? 'right-half'
          : nextPptxConfig.placementMode;

      const customStyle: SlideCustomStyle = {
        fontFamily: nextPptxConfig.fontFamily || DEFAULT_FONT_FAMILY,
        questionFontSizePt: nextPptxConfig.questionFontSizePt,
        optionFontSizePt: nextPptxConfig.optionFontSizePt,
        textColorHex: nextPptxConfig.textColorHex,
        optionColorHex: nextPptxConfig.optionColorHex,
        boldStem: nextPptxConfig.boldStem,
        boldOptions: nextPptxConfig.boldOptions,
        italicStem: nextPptxConfig.italicStem,
        align: nextPptxConfig.align ?? 'left',
        lineSpacingPct: nextPptxConfig.lineSpacingPct ?? DEFAULT_LINE_SPACING_PCT,
        paragraphSpacingPt:
          nextPptxConfig.paragraphSpacingPt ?? DEFAULT_PARAGRAPH_SPACING_PT,
        questionHeading: nextPptxConfig.questionHeading,
        maintainOriginalNumbering: !plan.operations.continuousNumbering,
        preserveTemplateElements: nextPptxConfig.preserveTemplateElements,
      };

      const bulkConfig: BulkGenerationConfig = {
        questionsPerSlide: nextPptxConfig.questionsPerSlide,
        includeSectionSlides: nextPptxConfig.includeSectionSlides,
        sectionTitle: outSpec.title || targetSubjects.join(' & ') || '',
        includeAnswerSlides: nextPptxConfig.includeAnswerSlides,
        includeExplanationSlides: nextPptxConfig.includeExplanationSlides,
        customSlideNumbering: false,
        slideNumberStart: 1,
        slideNumberFormat: 'Slide {n}',
      };

      const deckPlan = buildSlideDeckPlan({
        questions: workingQuestions,
        subjectLabel: outSpec.title || targetSubjects.join(' & ') || 'Question Bank',
        bulkConfig,
      });

      const hasFullBleedImage = Boolean(
        slideMeta?.images?.some((img) => img.isBackground || (img.wPct >= 90 && img.hPct >= 90)),
      );
      const effectiveBgHex =
        slideMeta?.bgColorHex ??
        (effectivePlacement === 'right-half' || effectivePlacement === 'left-half' || darkTheme
          ? '#000000'
          : '#FFFFFF');
      const effectiveTextHex = resolveSafeTextColorHex({
        bgHex: effectiveBgHex,
        explicitUserHex: customStyle.textColorHex,
        hasFullBleedImageBg: hasFullBleedImage,
      });
      const effectiveOptionHex = resolveSafeTextColorHex({
        bgHex: effectiveBgHex,
        explicitUserHex: customStyle.optionColorHex ?? customStyle.textColorHex,
        hasFullBleedImageBg: hasFullBleedImage,
      });

      advanceStep(['validate'], `Validating ${deckPlan.length} slides for mapping, contrast, and overflow...`);
      const validationReport = buildPreGenerationValidationReport({
        questions: workingQuestions,
        deckPlan,
        slideMeta,
        placementMode: effectivePlacement,
        placeholderMapping: slideMeta?.suggestedMapping,
        optionLayout: nextPptxConfig.optionLayout,
        includePassages: Boolean(plan.operations.includePassages),
        customStyle,
        questionFontSizePt: nextPptxConfig.questionFontSizePt,
        optionFontSizePt: nextPptxConfig.optionFontSizePt,
        autoFit: nextPptxConfig.autoFit,
        effectiveBgHex,
        effectiveTextHex,
        effectiveOptionHex,
        slideWidthEmu: effectiveTemplate.slideWidthEmu,
        slideHeightEmu: effectiveTemplate.slideHeightEmu,
      });

      const slideQcWarnings: WorkspaceQualityWarning[] = validationReport.allIssues.map(
        (iss) => ({
          id: iss.id,
          severity: iss.severity,
          category: iss.category,
          slideIndex: iss.slideIndex,
          message: `${iss.slideLabel}: ${iss.message}`,
        }),
      );
      allQcWarnings.push(...slideQcWarnings);

      advanceStep(['export'], `Generating editable PowerPoint "${outFileName}"...`);
      const blob = await buildPptxBlob({
        deckName: outFileName,
        templateName: effectiveTemplate.fileName,
        template: effectiveTemplate,
        slideLayoutIndex: slideIdx,
        placeholderMapping: slideMeta?.suggestedMapping,
        placementMode: effectivePlacement,
        optionLayout: nextPptxConfig.optionLayout,
        customStyle,
        subjectLabel: outSpec.title || 'Alexandria Deck',
        questions: workingQuestions,
        fontSizePt: nextPptxConfig.questionFontSizePt,
        optionFontSizePt: nextPptxConfig.optionFontSizePt,
        autoFit: nextPptxConfig.autoFit,
        includePassages: Boolean(plan.operations.includePassages),
        bulkConfig,
        darkTheme,
      });

      generatedOutputs.push({
        id: `out-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        fileName: outFileName,
        format: 'PPTX',
        mimeType: getMimeTypeForFormat('PPTX'),
        sizeBytes: blob.size,
        blob,
        createdAt: formatNowShort(),
        questionCount: workingQuestions.length,
        slideCount: deckPlan.length,
        status: slideQcWarnings.length > 0 ? 'review-recommended' : 'ready',
        qcWarnings: slideQcWarnings,
        questions: workingQuestions,
        template: effectiveTemplate,
        pptxConfig: {
          ...nextPptxConfig,
          placementMode: effectivePlacement,
          selectedSlideIdx: slideIdx,
        },
        slidePlan: deckPlan,
        validationReport,
        sourceFileNames,
      });
    } else if (
      plan.intent === 'compare-duplicates' &&
      duplicateReport &&
      outSpec.format === 'DOCX'
    ) {
      advanceStep(['export'], `Generating duplicate comparison report "${outFileName}"...`);
      const blob = await buildDuplicateComparisonDocxBlob({
        title: outSpec.title || 'Duplicate Question Comparison Report',
        sourceFiles: sourceFileNames,
        report: duplicateReport,
      });
      generatedOutputs.push({
        id: `out-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        fileName: outFileName,
        format: 'DOCX',
        mimeType: getMimeTypeForFormat('DOCX'),
        sizeBytes: blob.size,
        blob,
        createdAt: formatNowShort(),
        questionCount: workingQuestions.length,
        status: 'ready',
        qcWarnings: [],
        questions: workingQuestions,
        sourceFileNames,
      });
    } else {
      advanceStep(['export'], `Generating ${outSpec.format} file "${outFileName}"...`);
      const { sections } = buildCompiledSections({
        activeSets: exportSets,
        deselectedKeys: new Set(),
        customSectionHeadings: {},
        mergedQuestionOverrides: {},
        numberingMode: plan.operations.continuousNumbering ? 'sequential' : 'original',
        customStartNumber: 1,
        customNumberPrefix: '',
        removeHindi: Boolean(plan.operations.excludeHindi),
      });

      const exportCfg: CompilationExportConfig = {
        title: outSpec.title || 'Alexandria Question Bank',
        includeSectionHeadings:
          plan.operations.includeSectionHeadings ?? exportSets.length > 1,
        pageBreaksBetweenSets: Boolean(plan.operations.pageBreaksBetweenFiles),
        includeSourceReferences:
          plan.operations.includeSourceReferences ?? exportSets.length > 1,
        numberingMode: plan.operations.continuousNumbering ? 'sequential' : 'original',
        customStartNumber: 1,
        customNumberPrefix: '',
        optionFormat: 'ABCD',
        optionLayout: 'stacked',
        paragraphSpacingPt: 8,
        removeHindi: Boolean(plan.operations.excludeHindi),
        includeExplanations: Boolean(plan.operations.includeExplanations),
        includePassages: Boolean(plan.operations.includePassages),
        titlePage: {
          enabled: false,
          subtitle: '',
          institution: '',
          dateLabel: '',
          instructions: '',
        },
        headerFooter: {
          includeHeader: false,
          headerText: '',
          includeFooter: true,
          footerText: 'Generated by Alexandria Studio',
          includePageNumbers: true,
        },
      };

      let blob: Blob;
      if (outSpec.format === 'PDF') {
        blob = await buildCompiledPdfBlob(sections, exportCfg);
      } else if (outSpec.format === 'XLSX') {
        blob = await buildCompiledXlsxBlob(sections, exportCfg);
      } else if (outSpec.format === 'TXT') {
        blob = buildCompiledTxtBlob(sections, exportCfg);
      } else {
        blob = await buildCompiledDocxBlob(sections, exportCfg);
      }

      generatedOutputs.push({
        id: `out-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        fileName: outFileName,
        format: outSpec.format,
        mimeType: getMimeTypeForFormat(outSpec.format),
        sizeBytes: blob.size,
        blob,
        createdAt: formatNowShort(),
        questionCount: workingQuestions.length,
        status: allQcWarnings.length > 0 ? 'review-recommended' : 'ready',
        qcWarnings: allQcWarnings.slice(0, 30),
        questions: workingQuestions,
        sourceFileNames,
      });
    }
  }

  // Deduplicate warnings by id
  const uniqueWarnings = Array.from(
    new Map(allQcWarnings.map((w) => [w.id, w])).values(),
  );

  // Optional Gemini QC summary note (non-blocking if transient failure)
  let qcSummary =
    uniqueWarnings.length === 0
      ? `All ${workingQuestions.length} questions passed structural, numbering, option-mapping, and layout validation.`
      : `${uniqueWarnings.length} quality check note${uniqueWarnings.length === 1 ? '' : 's'} detected across ${workingQuestions.length} questions — review flagged items below.`;

  try {
    checkAborted(signal);
    const qcRes = await postWorkspaceJson<{
      verdict: string;
      summaryNote: string;
      recommendations?: string[];
    }>(
      '/api/workspace/review-quality',
      {
        instruction,
        questionCount: workingQuestions.length,
        outputSummary: generatedOutputs
          .map(
            (o) =>
              `${o.fileName} (${o.format}, ${o.questionCount} Qs${o.slideCount ? `, ${o.slideCount} slides` : ''})`,
          )
          .join('; '),
        localWarnings: uniqueWarnings.slice(0, 15).map((w) => w.message),
        sampleQuestions: workingQuestions.slice(0, 6).map((q) => ({
          number: q.number,
          stem: q.stem.slice(0, 180),
          optionsCount: q.options.filter(Boolean).length,
        })),
      },
      signal,
    );
    if (qcRes.summaryNote?.trim()) {
      qcSummary = qcRes.summaryNote.trim();
    }
  } catch {
    // Local QC summary already computed cleanly above
  }

  // Mark all steps complete
  for (const s of liveSteps) {
    s.status = 'completed';
  }
  onStepUpdate(
    liveSteps.map((s) => ({ ...s })),
    'Task completed',
  );

  // Build concise, factual completion message
  const outputSummaries = generatedOutputs.map((o) =>
    o.slideCount
      ? `${o.fileName} (${o.slideCount} slides)`
      : `${o.fileName} (${o.questionCount} questions)`,
  );
  let summaryText = `Task completed. Processed ${workingQuestions.length} question${workingQuestions.length === 1 ? '' : 's'}`;
  if (targetSubjects.length > 0) {
    summaryText += ` matching ${targetSubjects.join(', ')}`;
  }
  if (duplicateReport && plan.intent === 'compare-duplicates') {
    summaryText = `Comparison completed across ${sourceFileNames.length} file${sourceFileNames.length === 1 ? '' : 's'}. Found ${duplicateReport.exactCount} exact duplicate pair${duplicateReport.exactCount === 1 ? '' : 's'} and ${duplicateReport.similarCount} similar question pair${duplicateReport.similarCount === 1 ? '' : 's'}.`;
  }
  if (outputSummaries.length > 0) {
    summaryText += ` and generated ${outputSummaries.join(' and ')}.`;
  } else {
    summaryText += '.';
  }

  return {
    summaryText,
    workingQuestions,
    activePptxConfig: nextPptxConfig,
    activeTemplateFileId: resolvedTemplateFile?.id ?? params.activeTemplateFileId,
    outputs: generatedOutputs,
    duplicateReport,
    qcWarnings: uniqueWarnings,
    qcSummary,
  };
}

/**
 * Rebuilds a real downloadable output artifact (PPTX, DOCX, PDF, TXT, or XLSX)
 * after the user edits/fixes QC-flagged questions directly inside AI Workspace.
 */
export async function regenerateWorkspaceOutputArtifact(params: {
  artifact: WorkspaceOutputArtifact;
  updatedQuestions: ExtractedQuestion[];
  darkTheme: boolean;
}): Promise<WorkspaceOutputArtifact> {
  const { artifact, darkTheme } = params;
  const cleanedQuestions = analyzeQuestionQuality(params.updatedQuestions);
  const title = artifact.fileName.replace(/\.[^.]+$/, '').replace(/_/g, ' ');

  if (artifact.format === 'PPTX' && artifact.template && artifact.pptxConfig) {
    const cfg = artifact.pptxConfig;
    const tpl = artifact.template;
    const slideIdx = Math.min(
      Math.max(1, cfg.selectedSlideIdx),
      tpl.slides.length || 1,
    );
    const slideMeta =
      tpl.slides.find((s) => s.index === slideIdx) ?? tpl.slides[0];
    const customStyle: SlideCustomStyle = {
      fontFamily: cfg.fontFamily || DEFAULT_FONT_FAMILY,
      questionFontSizePt: cfg.questionFontSizePt,
      optionFontSizePt: cfg.optionFontSizePt,
      textColorHex: cfg.textColorHex,
      optionColorHex: cfg.optionColorHex,
      boldStem: cfg.boldStem,
      boldOptions: cfg.boldOptions,
      italicStem: cfg.italicStem,
      align: cfg.align ?? 'left',
      lineSpacingPct: cfg.lineSpacingPct ?? DEFAULT_LINE_SPACING_PCT,
      paragraphSpacingPt:
        cfg.paragraphSpacingPt ?? DEFAULT_PARAGRAPH_SPACING_PT,
      questionHeading: cfg.questionHeading,
      maintainOriginalNumbering: true,
      preserveTemplateElements: cfg.preserveTemplateElements,
    };
    const bulkConfig: BulkGenerationConfig = {
      questionsPerSlide: cfg.questionsPerSlide,
      includeSectionSlides: cfg.includeSectionSlides,
      sectionTitle: title,
      includeAnswerSlides: cfg.includeAnswerSlides,
      includeExplanationSlides: cfg.includeExplanationSlides,
      customSlideNumbering: false,
      slideNumberStart: 1,
      slideNumberFormat: 'Slide {n}',
    };
    const deckPlan = buildSlideDeckPlan({
      questions: cleanedQuestions,
      subjectLabel: title,
      bulkConfig,
    });
    const hasFullBleed = Boolean(
      slideMeta?.images?.some(
        (img) => img.isBackground || (img.wPct >= 90 && img.hPct >= 90),
      ),
    );
    const bgHex =
      slideMeta?.bgColorHex ??
      (cfg.placementMode === 'right-half' || cfg.placementMode === 'left-half' || darkTheme
        ? '#000000'
        : '#FFFFFF');
    const textHex = resolveSafeTextColorHex({
      bgHex,
      explicitUserHex: customStyle.textColorHex,
      hasFullBleedImageBg: hasFullBleed,
    });
    const optHex = resolveSafeTextColorHex({
      bgHex,
      explicitUserHex: customStyle.optionColorHex ?? customStyle.textColorHex,
      hasFullBleedImageBg: hasFullBleed,
    });
    const validationReport = buildPreGenerationValidationReport({
      questions: cleanedQuestions,
      deckPlan,
      slideMeta,
      placementMode: cfg.placementMode,
      placeholderMapping: slideMeta?.suggestedMapping,
      optionLayout: cfg.optionLayout,
      includePassages: true,
      customStyle,
      questionFontSizePt: cfg.questionFontSizePt,
      optionFontSizePt: cfg.optionFontSizePt,
      autoFit: cfg.autoFit,
      effectiveBgHex: bgHex,
      effectiveTextHex: textHex,
      effectiveOptionHex: optHex,
      slideWidthEmu: tpl.slideWidthEmu,
      slideHeightEmu: tpl.slideHeightEmu,
    });
    const slideWarnings: WorkspaceQualityWarning[] = validationReport.allIssues.map(
      (iss) => ({
        id: iss.id,
        severity: iss.severity,
        category: iss.category,
        slideIndex: iss.slideIndex,
        message: `${iss.slideLabel}: ${iss.message}`,
      }),
    );
    const blob = await buildPptxBlob({
      deckName: artifact.fileName,
      templateName: tpl.fileName,
      template: tpl,
      slideLayoutIndex: slideIdx,
      placeholderMapping: slideMeta?.suggestedMapping,
      placementMode: cfg.placementMode,
      optionLayout: cfg.optionLayout,
      customStyle,
      subjectLabel: title,
      questions: cleanedQuestions,
      fontSizePt: cfg.questionFontSizePt,
      optionFontSizePt: cfg.optionFontSizePt,
      autoFit: cfg.autoFit,
      includePassages: true,
      bulkConfig,
      darkTheme,
    });

    return {
      ...artifact,
      blob,
      sizeBytes: blob.size,
      createdAt: formatNowShort(),
      questionCount: cleanedQuestions.length,
      slideCount: deckPlan.length,
      status: slideWarnings.length > 0 ? 'review-recommended' : 'ready',
      qcWarnings: slideWarnings,
      questions: cleanedQuestions,
      slidePlan: deckPlan,
      validationReport,
    };
  }

  // Non-PPTX rebuild (DOCX, PDF, TXT, XLSX)
  const syntheticSet: QuestionSet = {
    id: `ws-regen-${Date.now()}`,
    name: title,
    subject: title,
    sourceFileName: artifact.sourceFileNames[0] ?? artifact.fileName,
    fileType: 'DOCX',
    pageCount: Math.max(1, Math.ceil(cleanedQuestions.length / 5)),
    totalCount: cleanedQuestions.length,
    questions: cleanedQuestions,
    createdAt: formatNowShort(),
  };
  const { sections } = buildCompiledSections({
    activeSets: [syntheticSet],
    deselectedKeys: new Set(),
    customSectionHeadings: {},
    mergedQuestionOverrides: {},
    numberingMode: 'original',
    customStartNumber: 1,
    customNumberPrefix: '',
    removeHindi: false,
  });
  const cfg: CompilationExportConfig = {
    title,
    includeSectionHeadings: false,
    pageBreaksBetweenSets: false,
    includeSourceReferences: artifact.sourceFileNames.length > 1,
    numberingMode: 'original',
    customStartNumber: 1,
    customNumberPrefix: '',
    optionFormat: 'ABCD',
    optionLayout: 'stacked',
    paragraphSpacingPt: 8,
    removeHindi: false,
    includeExplanations: true,
    includePassages: true,
    titlePage: {
      enabled: false,
      subtitle: '',
      institution: '',
      dateLabel: '',
      instructions: '',
    },
    headerFooter: {
      includeHeader: false,
      headerText: '',
      includeFooter: true,
      footerText: 'Generated by Alexandria Studio',
      includePageNumbers: true,
    },
  };

  let blob: Blob;
  if (artifact.format === 'PDF') {
    blob = await buildCompiledPdfBlob(sections, cfg);
  } else if (artifact.format === 'XLSX') {
    blob = await buildCompiledXlsxBlob(sections, cfg);
  } else if (artifact.format === 'TXT') {
    blob = buildCompiledTxtBlob(sections, cfg);
  } else {
    blob = await buildCompiledDocxBlob(sections, cfg);
  }

  const qWarnings: WorkspaceQualityWarning[] = [];
  cleanedQuestions.forEach((q) => {
    const missingOpts = ['A', 'B', 'C', 'D'].filter(
      (_, i) => q.questionType !== 'numerical' && !q.options[i]?.trim(),
    );
    if (missingOpts.length > 0 && q.questionType !== 'true-false') {
      qWarnings.push({
        id: `qc-opt-${q.id}`,
        severity: 'warning',
        category: 'Missing Options',
        questionNumber: q.number,
        message: `Q.${q.number} is missing option(s): ${missingOpts.join(', ')}.`,
      });
    }
  });

  return {
    ...artifact,
    blob,
    sizeBytes: blob.size,
    createdAt: formatNowShort(),
    questionCount: cleanedQuestions.length,
    status: qWarnings.length > 0 ? 'review-recommended' : 'ready',
    qcWarnings: qWarnings,
    questions: cleanedQuestions,
  };
}


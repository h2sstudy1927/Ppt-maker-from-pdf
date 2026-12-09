import 'dotenv/config';
import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT) || 3000;
const IS_PROD = process.env.NODE_ENV === 'production';

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error(
      'GEMINI_API_KEY is not configured. Please check Settings > Secrets.',
    );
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

const ALLOWED_IMAGE_MIME_TYPES = new Set([
  'image/png',
  'image/jpeg',
  'image/webp',
]);
const MAX_PROMPT_LENGTH = 4000;
const MAX_OCR_BASE64_LENGTH = 12 * 1024 * 1024; // ~9 MB raw image

function getAllowedOrigins(): Set<string> {
  const raw = process.env.ALLOWED_ORIGINS ?? '';
  return new Set(
    raw
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean),
  );
}

async function startServer() {
  const app = express();
  app.disable('x-powered-by');
  app.use(express.json({ limit: '15mb' }));

  // Baseline security headers (omit X-Frame-Options so AI Studio iframe preview works)
  app.use((req, res, next) => {
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
    res.setHeader(
      'Permissions-Policy',
      'camera=(), microphone=(), geolocation=()',
    );

    const origin = req.headers.origin;
    if (origin && req.path.startsWith('/api/')) {
      const allowedOrigins = getAllowedOrigins();
      if (allowedOrigins.has(origin)) {
        res.setHeader('Access-Control-Allow-Origin', origin);
        res.setHeader('Vary', 'Origin');
        res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
        res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
      }
      if (req.method === 'OPTIONS') {
        res.status(allowedOrigins.has(origin) ? 204 : 403).end();
        return;
      }
    }
    next();
  });

  app.get('/api/health', (_req, res) => {
    res.json({
      status: 'ok',
      geminiConfigured: Boolean(process.env.GEMINI_API_KEY),
    });
  });

  app.post('/api/ppt-command', async (req, res) => {
    try {
      const { prompt, currentSettings, questions } = req.body ?? {};

      if (typeof prompt !== 'string' || !prompt.trim()) {
        res.status(400).json({ error: 'Please enter a prompt instruction.' });
        return;
      }

      if (prompt.trim().length > MAX_PROMPT_LENGTH) {
        res.status(400).json({
          error: `Prompt is too long (maximum ${MAX_PROMPT_LENGTH} characters).`,
        });
        return;
      }

      if (
        currentSettings !== undefined &&
        (typeof currentSettings !== 'object' ||
          currentSettings === null ||
          Array.isArray(currentSettings))
      ) {
        res.status(400).json({ error: 'Invalid currentSettings payload.' });
        return;
      }

      const safeQuestions = Array.isArray(questions) ? questions.slice(0, 60) : [];
      const ai = getGeminiClient();

      const systemInstruction = `You are the intelligent PowerPoint formatting command interpreter inside Alexandria Studio's PPT Inserter.
You ONLY translate natural-language instructions into structured JSON operations that Alexandria's deterministic PowerPoint editing engine executes on the 16:9 live preview and exported .pptx file.

STRICT SAFETY & ACCURACY RULES:
1. ONLY include fields in settingsPatch / customStyle / relativeOffset that the user explicitly asked to change. Preserve all previously applied settings by omitting untouched fields.
2. NEVER modify question wording (keep modifyQuestions: false and preservesQuestionWording: true) when the user's instruction is about formatting, layout, typography, colors, spacing, headings, numbering, or positioning. ONLY set modifyQuestions: true if the user explicitly asks to rewrite, translate, fix wording, shorten, or filter actual question text.
3. NEVER delete or overwrite template logos, banners, headers, footers, images, or watermarks. Always set preservesTemplateElements: true.
4. AMBIGUITY DETECTION: If the user's instruction is vague, incomplete, contradictory, or does not specify any concrete slide change (e.g., "make it look better", "fix this", "change it", "do something nice"), set ambiguous: true, provide a helpful 1-2 sentence clarificationMessage telling the user what to specify, leave settingsPatch empty/omitted, and set summary to the clarification message. Never claim an operation succeeded if nothing concrete was requested.
5. MULTI-INSTRUCTION SUPPORT: Break multi-part prompts into every individual structured change in settingsPatch/customStyle/relativeOffset AND list each planned step in operations[].
6. TARGET SCOPE (targetScope):
   - Default to { scopeType: "all" } ("apply the same formatting to all slides" or unspecified).
   - If the user says "current slide", "this slide", or "selected slide" -> { scopeType: "current-slide", slideIndex: currentSettings.currentSlideIndex }.
   - If the user targets a slide range (e.g., "slides 2 to 4", "slide 3 only") -> { scopeType: "slide-range", fromSlide: 2, toSlide: 4 }.
   - If the user targets specific questions (e.g., "for question 3", "questions 2 and 5") -> { scopeType: "questions", questionNumbers: [2, 5] }.
   - Note: Only change fromNum/toNum when the user explicitly asks to restrict/filter the deck's exported question range ("export only Q1 to Q10").
7. PLACEMENT & RELATIVE POSITIONING:
   - "right half", "right side", "keep left side empty for diagrams/teaching" -> placementMode: "right-half"
   - "left half", "left side" -> placementMode: "left-half"
   - "full width", "across slide" -> placementMode: "full-width"
   - "original box", "template box" -> placementMode: "template"
   - "move 20 pixels downward" / "shift down 20px" / "move up 15px" / "move right 30px" -> use relativeOffset: { offsetYPx: 20 } (positive = down/right, negative = up/left).
   - "insert below the existing banner" / "below top header" -> relativeOffset: { placeBelowBanner: true }.
   - Explicit percentage coordinates -> customStyle.customBox { xPct, yPct, wPct, hPct }.
8. TYPOGRAPHY, SPACING, ALIGNMENT & HEADINGS:
   - Default question size is 24pt (fontSizePt / customStyle.questionFontSizePt); option size is 20pt (optionFontSizePt / customStyle.optionFontSizePt).
   - "justify question paragraphs without forced justification" -> customStyle.align: "justify" (the deterministic engine applies OOXML algn="just", never forced dist).
   - "add 10 pt paragraph spacing" -> customStyle.paragraphSpacingPt: 10.
   - "reduce excessive gaps between options" / "tighten option spacing" -> customStyle.optionSpacingPt: 2 (0-20pt).
   - "add a heading above every question" -> customStyle.questionHeading: e.g. "Question {n}" (or custom text user named).
   - "maintain original question numbering" -> customStyle.maintainOriginalNumbering: true (and settingsPatch.maintainOriginalNumbering: true).
   - Colors: Always valid 6-digit hex with leading '#', e.g. "#FFFFFF", "#FACC15" (yellow), "#38BDF8" (cyan), "#4ADE80" (green), "#000000".
   - Option labels: "paren-upper" (A), "paren-lower" (a), "dot-upper" A., "dot-lower" a.
   - Bulk generation: questionsPerSlide (1|2|3), includeSectionSlides, includeAnswerSlides, includeExplanationSlides, customSlideNumbering, slideNumberStart.
9. Set autoDownload: true ONLY if the user explicitly asks to download or export the PPTX immediately.
10. Keep summary crisp (1-2 sentences) describing only the exact changes produced.`;

      const userPayload = JSON.stringify({
        userPrompt: prompt.trim(),
        currentSettings: currentSettings ?? {},
        questionCount: safeQuestions.length,
        questionsPreview: safeQuestions.map(
          (q: {
            id: string;
            number: number;
            stem: string;
            options: string[];
          }) => ({
            id: q.id,
            number: q.number,
            stem: q.stem,
            options: q.options,
          }),
        ),
      });

      const response = await ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: userPayload,
        config: {
          systemInstruction,
          thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            required: ['summary', 'modifyQuestions', 'ambiguous'],
            properties: {
              summary: {
                type: Type.STRING,
                description:
                  'Short 1-2 sentence confirmation of the planned changes or clarification.',
              },
              ambiguous: {
                type: Type.BOOLEAN,
                description:
                  'True if the user instruction is too vague or ambiguous to apply concrete formatting operations.',
              },
              clarificationMessage: {
                type: Type.STRING,
                description:
                  'Clear message explaining what needs to be clarified when ambiguous is true.',
              },
              autoDownload: {
                type: Type.BOOLEAN,
                description:
                  'True only if the user explicitly asked to download/export the PPTX immediately.',
              },
              preservesTemplateElements: {
                type: Type.BOOLEAN,
              },
              preservesQuestionWording: {
                type: Type.BOOLEAN,
              },
              targetScope: {
                type: Type.OBJECT,
                required: ['scopeType'],
                properties: {
                  scopeType: {
                    type: Type.STRING,
                    enum: ['all', 'current-slide', 'slide-range', 'questions'],
                  },
                  slideIndex: { type: Type.INTEGER },
                  fromSlide: { type: Type.INTEGER },
                  toSlide: { type: Type.INTEGER },
                  questionNumbers: {
                    type: Type.ARRAY,
                    items: { type: Type.INTEGER },
                  },
                },
              },
              relativeOffset: {
                type: Type.OBJECT,
                properties: {
                  offsetXPx: { type: Type.NUMBER },
                  offsetYPx: { type: Type.NUMBER },
                  placeBelowBanner: { type: Type.BOOLEAN },
                },
              },
              operations: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  required: ['targetElement', 'action', 'detail'],
                  properties: {
                    targetElement: { type: Type.STRING },
                    action: { type: Type.STRING },
                    detail: { type: Type.STRING },
                  },
                },
              },
              settingsPatch: {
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
                  fontSizePt: { type: Type.INTEGER },
                  optionFontSizePt: { type: Type.INTEGER },
                  autoFit: { type: Type.BOOLEAN },
                  includePassages: { type: Type.BOOLEAN },
                  fromNum: { type: Type.INTEGER },
                  toNum: { type: Type.INTEGER },
                  selectedSlideIdx: { type: Type.INTEGER },
                  questionsPerSlide: { type: Type.INTEGER },
                  includeSectionSlides: { type: Type.BOOLEAN },
                  includeAnswerSlides: { type: Type.BOOLEAN },
                  includeExplanationSlides: { type: Type.BOOLEAN },
                  customSlideNumbering: { type: Type.BOOLEAN },
                  slideNumberStart: { type: Type.INTEGER },
                  maintainOriginalNumbering: { type: Type.BOOLEAN },
                  customStyle: {
                    type: Type.OBJECT,
                    properties: {
                      textColorHex: { type: Type.STRING },
                      optionColorHex: { type: Type.STRING },
                      fontFamily: { type: Type.STRING },
                      questionFontSizePt: { type: Type.INTEGER },
                      optionFontSizePt: { type: Type.INTEGER },
                      boldStem: { type: Type.BOOLEAN },
                      boldOptions: { type: Type.BOOLEAN },
                      italicStem: { type: Type.BOOLEAN },
                      italicOptions: { type: Type.BOOLEAN },
                      align: {
                        type: Type.STRING,
                        enum: ['left', 'center', 'right', 'justify'],
                      },
                      verticalAlign: {
                        type: Type.STRING,
                        enum: ['top', 'middle', 'bottom'],
                      },
                      lineSpacingPct: { type: Type.INTEGER },
                      paragraphSpacingPt: { type: Type.INTEGER },
                      optionSpacingPt: { type: Type.INTEGER },
                      marginLeftPt: { type: Type.INTEGER },
                      marginRightPt: { type: Type.INTEGER },
                      marginTopPt: { type: Type.INTEGER },
                      marginBottomPt: { type: Type.INTEGER },
                      questionPrefix: { type: Type.STRING },
                      questionHeading: { type: Type.STRING },
                      maintainOriginalNumbering: { type: Type.BOOLEAN },
                      preserveTemplateElements: { type: Type.BOOLEAN },
                      optionStyle: {
                        type: Type.STRING,
                        enum: [
                          'paren-upper',
                          'paren-lower',
                          'dot-upper',
                          'dot-lower',
                        ],
                      },
                      customBox: {
                        type: Type.OBJECT,
                        required: ['xPct', 'yPct', 'wPct', 'hPct'],
                        properties: {
                          xPct: { type: Type.NUMBER },
                          yPct: { type: Type.NUMBER },
                          wPct: { type: Type.NUMBER },
                          hPct: { type: Type.NUMBER },
                        },
                      },
                    },
                  },
                },
              },
              modifyQuestions: {
                type: Type.BOOLEAN,
                description:
                  'True ONLY when the user explicitly asked to rewrite, translate, or modify actual question wording.',
              },
              updatedQuestions: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  required: ['number', 'stem', 'options'],
                  properties: {
                    id: { type: Type.STRING },
                    number: { type: Type.INTEGER },
                    stem: { type: Type.STRING },
                    options: {
                      type: Type.ARRAY,
                      items: { type: Type.STRING },
                    },
                  },
                },
              },
            },
          },
        },
      });

      const rawText = (response.text ?? '{}').trim();
      const parsed = JSON.parse(rawText);

      // Normalize targetScope into discriminated union format expected by client
      let normalizedScope:
        | { type: 'all' }
        | { type: 'current-slide'; slideIndex: number }
        | { type: 'slide-range'; fromSlide: number; toSlide: number }
        | { type: 'questions'; questionNumbers: number[] } = { type: 'all' };

      if (parsed.targetScope?.scopeType === 'current-slide') {
        normalizedScope = {
          type: 'current-slide',
          slideIndex:
            Number(parsed.targetScope.slideIndex) ||
            Number(currentSettings?.currentSlideIndex) ||
            1,
        };
      } else if (parsed.targetScope?.scopeType === 'slide-range') {
        const f = Math.max(1, Number(parsed.targetScope.fromSlide) || 1);
        const t = Math.max(f, Number(parsed.targetScope.toSlide) || f);
        normalizedScope = { type: 'slide-range', fromSlide: f, toSlide: t };
      } else if (
        parsed.targetScope?.scopeType === 'questions' &&
        Array.isArray(parsed.targetScope.questionNumbers) &&
        parsed.targetScope.questionNumbers.length > 0
      ) {
        normalizedScope = {
          type: 'questions',
          questionNumbers: parsed.targetScope.questionNumbers
            .map((n: unknown) => Math.max(1, Math.round(Number(n))))
            .filter((n: number) => !Number.isNaN(n)),
        };
      }

      res.json({
        ...parsed,
        targetScope: normalizedScope,
        sourceEngine: 'gemini',
        preservesTemplateElements: parsed.preservesTemplateElements ?? true,
        preservesQuestionWording: !parsed.modifyQuestions,
      });
    } catch (err) {
      console.error('Error in /api/ppt-command:', err);
      const isMissingKey =
        err instanceof Error && err.message.includes('GEMINI_API_KEY');
      res.status(500).json({
        error: isMissingKey
          ? 'GEMINI_API_KEY is not configured on the server.'
          : 'Failed to process prompt command. Please try again.',
      });
    }
  });

  app.post('/api/ocr-page', async (req, res) => {
    try {
      const {
        imageDataUrl,
        pageNumber,
        excludeHindi = true,
        ignoreHandwritten = true,
        preserveMath = true,
      } = req.body ?? {};

      if (
        typeof imageDataUrl !== 'string' ||
        !imageDataUrl.startsWith('data:image/')
      ) {
        res.status(400).json({ error: 'A valid page image data URL is required.' });
        return;
      }

      const match = imageDataUrl.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,([A-Za-z0-9+/=\s]+)$/);
      if (!match) {
        res.status(400).json({ error: 'Invalid base64 image format.' });
        return;
      }

      const mimeType = match[1].toLowerCase();
      if (!ALLOWED_IMAGE_MIME_TYPES.has(mimeType)) {
        res.status(400).json({
          error: 'Unsupported image format. Only PNG, JPEG, and WebP are accepted.',
        });
        return;
      }

      const base64Data = match[2].replace(/\s+/g, '');
      if (!base64Data || base64Data.length > MAX_OCR_BASE64_LENGTH) {
        res.status(400).json({
          error: 'Page image exceeds the maximum supported size.',
        });
        return;
      }

      const safePageNumber = Math.max(
        1,
        Math.min(2000, Math.round(Number(pageNumber) || 1)),
      );
      const ai = getGeminiClient();

      const rules: string[] = [
        'EXACT EXTRACTION ONLY: Transcribe the exact printed wording verbatim. Never paraphrase, silently fix grammar, or invent missing options or content.',
        'Keep original question numbering (e.g., 1., 2., Q.12) and option labels ((A), (B), (C), (D)) exactly as printed.',
        'If any word, number, or option is genuinely smudged, blurred, or cut off on the page, write [unreadable] at that exact position instead of guessing.',
        'If a question includes a figure, circuit, graph, or diagram, insert [Diagram: concise factual label] on a line inside that question.',
      ];

      if (excludeHindi) {
        rules.push(
          'Exclude Hindi / Devanagari translations while keeping all English text and equations intact.',
        );
      }
      if (ignoreHandwritten) {
        rules.push(
          'Ignore handwritten annotations, rough calculations, ticks, and margin scribbles.',
        );
      }
      if (preserveMath) {
        rules.push(
          'Preserve all mathematical expressions accurately using Unicode symbols: superscripts (⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻ⁿ), subscripts (₀₁₂₃₄₅₆₇₈₉), roots (√, ∛), fractions (a/b or (a+b)/(c+d)), calculus (∫, d/dx, ∂, ∑, lim), Greek letters (α, β, γ, θ, λ, π, Ω, Δ), geometry (∠, △, ⊥, ∥), matrices ([a, b; c, d]), determinants (|...|), and tables formatted as pipe rows (| Col 1 | Col 2 |).',
        );
      }

      const response = await ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: [
          {
            role: 'user',
            parts: [
              {
                text: `Transcribe page ${safePageNumber} of this exam question paper following every rule strictly. Output plain text only (no markdown code fences).`,
              },
              {
                inlineData: {
                  mimeType,
                  data: base64Data,
                },
              },
            ],
          },
        ],
        config: {
          systemInstruction: rules.join('\n'),
          thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
        },
      });

      const text = (response.text ?? '').trim();
      res.json({ text, pageNumber: safePageNumber });
    } catch (err) {
      console.error('Error in /api/ocr-page:', err);
      const isMissingKey =
        err instanceof Error && err.message.includes('GEMINI_API_KEY');
      res.status(500).json({
        error: isMissingKey
          ? 'GEMINI_API_KEY is not configured on the server.'
          : 'Failed to run Vision OCR on page. Please try again.',
      });
    }
  });

  if (!IS_PROD) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Alexandria server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start Alexandria server:', err);
  process.exit(1);
});

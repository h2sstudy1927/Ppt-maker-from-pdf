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

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '5mb' }));

  app.post('/api/ppt-command', async (req, res) => {
    try {
      const { prompt, currentSettings, questions } = req.body ?? {};

      if (typeof prompt !== 'string' || !prompt.trim()) {
        res.status(400).json({ error: 'Please enter a prompt instruction.' });
        return;
      }

      const safeQuestions = Array.isArray(questions) ? questions.slice(0, 60) : [];
      const ai = getGeminiClient();

      const systemInstruction = `You are the slide-automation command interpreter inside Alexandria Studio's PPT Inserter.
The user uploads a Word (.docx) question paper and a master PowerPoint (.pptx) template, and types natural-language instructions telling the app HOW to format, position, style, filter, or edit the questions on the PowerPoint slides.

Your job is to translate the user's instruction into exact structured JSON changes that the app immediately applies to the 16:9 live preview and generated .pptx deck.

Rules:
1. Only include fields in settingsPatch / customStyle that the user wants to change or that clearly follow from their instruction. Leave untouched settings omitted.
2. Placement guide:
   - "right half", "right side", "leave left empty for teaching/writing" -> placementMode: "right-half"
   - "left half", "left side" -> placementMode: "left-half"
   - "full width", "center wide", "across slide" -> placementMode: "full-width"
   - "original box", "template box", "default box" -> placementMode: "template"
   - If the user asks for fine position adjustments (e.g., "move lower", "push down below top banner", "top right corner", "narrower column", "leave 55% on left"), populate customStyle.customBox with percentages (xPct, yPct, wPct, hPct between 0 and 100). Default right-half box is { xPct: 50, yPct: 11, wPct: 47, hPct: 76 }.
3. Colors: Always return valid 6-digit hex codes with leading '#', e.g. "#FFFFFF", "#FACC15" (yellow), "#38BDF8" (cyan), "#4ADE80" (green), "#000000". Use textColorHex for the question stem (and default text), and optionColorHex when the user wants options in a distinct color (e.g. yellow options with white question).
4. Question prefix: Use "{n}" as placeholder for question number, e.g. "{n}. ", "Q{n}. ", "Q.{n}) ", "Question {n}: ".
5. Option label style:
   - "paren-upper" -> (A) (B) (C) (D)
   - "paren-lower" -> (a) (b) (c) (d)
   - "dot-upper" -> A. B. C. D.
   - "dot-lower" -> a. b. c. d.
6. Set autoDownload: true ONLY if the user explicitly asks to download, export, or generate the PPTX immediately in the same prompt.
7. Content edits (updatedQuestions): ONLY set modifyQuestions: true and populate updatedQuestions if the user explicitly asks to edit, translate, rewrite, shorten, fix grammar, remove Hindi/extra text, add explanations/answers, renumber, or filter/keep specific questions. Preserve superscripts (⁰¹²³⁴⁵⁶⁷⁸⁹) and math symbols accurately. If the user only asks for visual/layout/formatting changes, set modifyQuestions: false and omit updatedQuestions.
8. Keep summary crisp and plain-language (1–2 short sentences) stating exactly what you applied.`;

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
            required: ['summary', 'modifyQuestions'],
            properties: {
              summary: {
                type: Type.STRING,
                description:
                  'Short 1-2 sentence confirmation of the changes applied.',
              },
              autoDownload: {
                type: Type.BOOLEAN,
                description:
                  'True only if the user explicitly asked to generate/download the PPTX immediately.',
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
                  fontSizePt: {
                    type: Type.INTEGER,
                  },
                  autoFit: {
                    type: Type.BOOLEAN,
                  },
                  includePassages: {
                    type: Type.BOOLEAN,
                  },
                  fromNum: {
                    type: Type.INTEGER,
                  },
                  toNum: {
                    type: Type.INTEGER,
                  },
                  selectedSlideIdx: {
                    type: Type.INTEGER,
                  },
                  customStyle: {
                    type: Type.OBJECT,
                    properties: {
                      textColorHex: { type: Type.STRING },
                      optionColorHex: { type: Type.STRING },
                      fontFamily: { type: Type.STRING },
                      boldStem: { type: Type.BOOLEAN },
                      boldOptions: { type: Type.BOOLEAN },
                      align: {
                        type: Type.STRING,
                        enum: ['left', 'center', 'right'],
                      },
                      lineSpacingPct: { type: Type.INTEGER },
                      questionPrefix: { type: Type.STRING },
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
                  'True only when the user asked to transform, translate, rewrite, or filter the actual questions.',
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
      res.json(parsed);
    } catch (err) {
      console.error('Error in /api/ppt-command:', err);
      const message =
        err instanceof Error
          ? err.message
          : 'Failed to process prompt command.';
      res.status(500).json({ error: message });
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

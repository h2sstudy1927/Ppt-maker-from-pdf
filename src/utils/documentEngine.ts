import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import type {
  ExtractedQuestion,
  ExtractionOptions,
  OptionLayoutMode,
  PptxTemplate,
  SlideCustomStyle,
  TextBoxPlacementMode,
} from '../types';
import {
  formatOptionTag,
  formatQuestionPrefix,
  generatePptxFromUploadedTemplate,
  inspectUploadedPptxTemplate,
} from './pptxTemplateEngine';

const TO_SUPERSCRIPT: Record<string, string> = {
  '0': '⁰',
  '1': '¹',
  '2': '²',
  '3': '³',
  '4': '⁴',
  '5': '⁵',
  '6': '⁶',
  '7': '⁷',
  '8': '⁸',
  '9': '⁹',
  '+': '⁺',
  '-': '⁻',
  '=': '⁼',
  '(': '⁽',
  ')': '⁾',
  n: 'ⁿ',
  i: 'ⁱ',
};

const TO_SUBSCRIPT: Record<string, string> = {
  '0': '₀',
  '1': '₁',
  '2': '₂',
  '3': '₃',
  '4': '₄',
  '5': '₅',
  '6': '₆',
  '7': '₇',
  '8': '₈',
  '9': '₉',
  '+': '₊',
  '-': '₋',
  '=': '₌',
  '(': '₍',
  ')': '₎',
};

function toSuperscriptUnicode(text: string): string {
  return Array.from(text)
    .map((ch) => TO_SUPERSCRIPT[ch] ?? ch)
    .join('');
}

function toSubscriptUnicode(text: string): string {
  return Array.from(text)
    .map((ch) => TO_SUBSCRIPT[ch] ?? ch)
    .join('');
}

function triggerDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function cleanText(raw: string, options: ExtractionOptions): string {
  let out = raw;
  if (options.excludeHindi) {
    out = out.replace(/[\u0900-\u097F]+/g, ' ');
  }
  return out.replace(/\s+/g, ' ').trim();
}

/**
 * Recursively extracts text from Word OMML (<m:oMath>) nodes, preserving
 * superscripts (<m:sSup>), subscripts (<m:sSub>), fractions (<m:f>), and roots (<m:rad>).
 */
function extractOmmlNode(node: Element): string {
  const local = node.localName;

  if (local === 't') {
    return node.textContent ?? '';
  }

  if (local === 'sSup') {
    let base = '';
    let sup = '';
    for (const child of Array.from(node.children)) {
      if (child.localName === 'e') base += extractOmmlNode(child);
      else if (child.localName === 'sup') sup += extractOmmlNode(child);
    }
    return `${base}${toSuperscriptUnicode(sup.trim())}`;
  }

  if (local === 'sSub') {
    let base = '';
    let sub = '';
    for (const child of Array.from(node.children)) {
      if (child.localName === 'e') base += extractOmmlNode(child);
      else if (child.localName === 'sub') sub += extractOmmlNode(child);
    }
    return `${base}${toSubscriptUnicode(sub.trim())}`;
  }

  if (local === 'sSubSup') {
    let base = '';
    let sub = '';
    let sup = '';
    for (const child of Array.from(node.children)) {
      if (child.localName === 'e') base += extractOmmlNode(child);
      else if (child.localName === 'sub') sub += extractOmmlNode(child);
      else if (child.localName === 'sup') sup += extractOmmlNode(child);
    }
    return `${base}${toSubscriptUnicode(sub.trim())}${toSuperscriptUnicode(sup.trim())}`;
  }

  if (local === 'f') {
    let num = '';
    let den = '';
    for (const child of Array.from(node.children)) {
      if (child.localName === 'num') num += extractOmmlNode(child);
      else if (child.localName === 'den') den += extractOmmlNode(child);
    }
    return `${num.trim()}/${den.trim()}`;
  }

  if (local === 'rad') {
    let expr = '';
    for (const child of Array.from(node.children)) {
      if (child.localName === 'e') expr += extractOmmlNode(child);
    }
    return `√(${expr.trim()})`;
  }

  let out = '';
  for (const child of Array.from(node.children)) {
    out += extractOmmlNode(child);
  }
  return out;
}

/**
 * Extracts a single Word <w:p> paragraph with superscripts, subscripts,
 * OMML math equations, tabs, and line breaks preserved.
 */
function extractDocxParagraphText(p: Element): string {
  let out = '';

  const walk = (el: Element) => {
    for (const child of Array.from(el.children)) {
      const local = child.localName;
      if (local === 'pPr') continue;

      if (local === 'r') {
        const rPr = Array.from(child.children).find((c) => c.localName === 'rPr');
        const vertAlign = rPr
          ? Array.from(rPr.children).find((c) => c.localName === 'vertAlign')
          : null;
        const alignVal =
          vertAlign?.getAttribute('w:val') ?? vertAlign?.getAttribute('val');

        let runText = '';
        for (const rChild of Array.from(child.children)) {
          const rLocal = rChild.localName;
          if (rLocal === 't') {
            runText += rChild.textContent ?? '';
          } else if (rLocal === 'tab') {
            runText += ' ';
          } else if (rLocal === 'br' || rLocal === 'cr') {
            runText += '\n';
          }
        }

        if (alignVal === 'superscript') {
          out += toSuperscriptUnicode(runText);
        } else if (alignVal === 'subscript') {
          out += toSubscriptUnicode(runText);
        } else {
          out += runText;
        }
      } else if (local === 'oMath' || local === 'oMathPara') {
        out += extractOmmlNode(child);
      } else if (
        local === 'hyperlink' ||
        local === 'ins' ||
        local === 'sdt' ||
        local === 'sdtContent'
      ) {
        walk(child);
      }
    }
  };

  walk(p);
  return out;
}

/**
 * Splits lines that contain multiple inline options like:
 * "(A) 44/625   (B) 216/625" -> ["(A) 44/625", "(B) 216/625"]
 */
function expandInlineOptions(rawLines: string[]): string[] {
  const expanded: string[] = [];
  for (const rawLine of rawLines) {
    const line = rawLine.trim();
    if (!line) continue;

    // Split before (B), (C), (D) when multiple options appear on one line
    const parts = line
      .split(/(?=\s+\([B-D]\)\s+)/i)
      .map((s) => s.trim())
      .filter(Boolean);
    expanded.push(...parts);
  }
  return expanded;
}

function parseQuestionsFromRawText(
  rawText: string,
  sourceName: string,
  options: ExtractionOptions,
): ExtractedQuestion[] {
  const cleaned = options.excludeHindi
    ? rawText.replace(/[\u0900-\u097F]+/g, ' ')
    : rawText;

  const lines = expandInlineOptions(cleaned.split(/\r?\n/));

  const questions: ExtractedQuestion[] = [];
  let current: {
    number: number;
    stemLines: string[];
    options: string[];
  } | null = null;

  const qStartRegex = /^(?:Q\.?\s*)?(\d{1,3})[\.\)]\s+(.+)$/i;
  const optRegex = /^(?:\(([A-D])\)|([A-D])[\.\)])\s*(.*)$/i;

  for (const line of lines) {
    const qMatch = line.match(qStartRegex);
    if (qMatch) {
      if (current) {
        questions.push(
          finalizeParsedQuestion(current, sourceName, questions.length + 1),
        );
      }
      current = {
        number: parseInt(qMatch[1], 10),
        stemLines: [qMatch[2].trim()],
        options: [],
      };
      continue;
    }

    const optMatch = line.match(optRegex);
    if (optMatch && current) {
      const optLetter = (optMatch[1] || optMatch[2]).toUpperCase();
      const optIdx = ['A', 'B', 'C', 'D'].indexOf(optLetter);
      const val = (optMatch[3] ?? '').trim();
      if (optIdx >= 0) {
        current.options[optIdx] = val;
      } else {
        current.options.push(val);
      }
      continue;
    }

    if (current) {
      if (current.options.length === 0) {
        current.stemLines.push(line);
      } else {
        const lastIdx = current.options.length - 1;
        current.options[lastIdx] = `${current.options[lastIdx] ?? ''} ${line}`.trim();
      }
    }
  }

  if (current) {
    questions.push(
      finalizeParsedQuestion(current, sourceName, questions.length + 1),
    );
  }

  if (questions.length > 0) {
    return questions;
  }

  const blocks = lines.filter((l) => l.length > 18).slice(0, 12);
  if (blocks.length === 0) {
    return [
      {
        id: `parsed-${Date.now()}-1`,
        number: 1,
        stem: `Extracted content from ${sourceName} (scanned or image-only layout — click here to enter or refine question stem).`,
        options: ['Option A', 'Option B', 'Option C', ''],
        confidence: 82,
        missingOptionIndex: 3,
        ocrCheckNote: `Check OCR: Verify extracted text from ${sourceName}.`,
        sourceSetName: sourceName.replace(/\.[^.]+$/, ''),
        sourceQuestionLabel: `${sourceName} · Q.01`,
      },
    ];
  }

  return blocks.map((block, idx) => ({
    id: `parsed-${Date.now()}-${idx + 1}`,
    number: idx + 1,
    stem: cleanText(block, options),
    options: ['Option A', 'Option B', 'Option C', 'Option D'],
    confidence: 92,
    sourceSetName: sourceName.replace(/\.[^.]+$/, ''),
    sourceQuestionLabel: `${sourceName} · Q.${String(idx + 1).padStart(2, '0')}`,
  }));
}

function finalizeParsedQuestion(
  raw: { number: number; stemLines: string[]; options: string[] },
  sourceName: string,
  seq: number,
): ExtractedQuestion {
  const opts: [string, string, string, string] = [
    raw.options[0] ?? '',
    raw.options[1] ?? '',
    raw.options[2] ?? '',
    raw.options[3] ?? '',
  ];
  const missingIdx = opts.findIndex((o) => !o);
  return {
    id: `parsed-${Date.now()}-${seq}`,
    number: raw.number || seq,
    stem: raw.stemLines.join(' ').replace(/\s+/g, ' ').trim(),
    options: opts,
    confidence: missingIdx >= 0 ? 86 : 98,
    missingOptionIndex: missingIdx >= 0 ? missingIdx : undefined,
    sourceSetName: sourceName.replace(/\.[^.]+$/, ''),
    sourceQuestionLabel: `${sourceName.replace(/\.[^.]+$/, '')} · Q.${String(raw.number || seq).padStart(2, '0')}`,
  };
}

export async function parseUploadedQuestionFile(
  file: File,
  options: ExtractionOptions,
): Promise<{
  questions: ExtractedQuestion[];
  pageCount: number;
  fileType: 'PDF' | 'DOCX' | 'TXT';
  rawTextPreview: string;
}> {
  const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
  let rawText = '';
  let pageCount = Math.max(1, Math.round(file.size / 45000));
  let fileType: 'PDF' | 'DOCX' | 'TXT' = 'PDF';

  if (ext === 'docx') {
    fileType = 'DOCX';
    try {
      const zip = await JSZip.loadAsync(await file.arrayBuffer());
      const docXml = await zip.file('word/document.xml')?.async('string');
      if (docXml) {
        const parser = new DOMParser();
        const xmlDoc = parser.parseFromString(docXml, 'application/xml');
        const body = xmlDoc.getElementsByTagNameNS('*', 'body')[0] ?? xmlDoc;
        const paragraphs = Array.from(body.getElementsByTagNameNS('*', 'p'));

        // Track Word auto-numbered list counters per numId + level
        const listCounters = new Map<string, number>();
        const extractedLines: string[] = [];

        for (const p of paragraphs) {
          let text = extractDocxParagraphText(p).trim();
          if (!text) continue;

          // Detect Word auto-numbering (<w:pPr><w:numPr>)
          const pPr = Array.from(p.children).find((c) => c.localName === 'pPr');
          const numPr = pPr
            ? Array.from(pPr.children).find((c) => c.localName === 'numPr')
            : null;

          if (numPr) {
            const ilvlEl = Array.from(numPr.children).find(
              (c) => c.localName === 'ilvl',
            );
            const numIdEl = Array.from(numPr.children).find(
              (c) => c.localName === 'numId',
            );
            const ilvl =
              ilvlEl?.getAttribute('w:val') ?? ilvlEl?.getAttribute('val') ?? '0';
            const numId =
              numIdEl?.getAttribute('w:val') ??
              numIdEl?.getAttribute('val') ??
              '1';

            if (numId !== '0') {
              const key = `${numId}:${ilvl}`;
              const nextVal = (listCounters.get(key) ?? 0) + 1;
              listCounters.set(key, nextVal);

              if (ilvl === '0') {
                // Reset nested option counter whenever a new top-level question starts
                listCounters.set(`${numId}:1`, 0);
                if (!/^(?:Q\.?\s*)?\d+[\.\)]/.test(text) && !/^\([A-D]\)/i.test(text)) {
                  text = `${nextVal}. ${text}`;
                }
              } else if (ilvl === '1' && nextVal >= 1 && nextVal <= 4) {
                const letter = ['A', 'B', 'C', 'D'][nextVal - 1];
                if (!/^(?:\([A-D]\)|[A-D][\.\)])/i.test(text)) {
                  text = `(${letter}) ${text}`;
                }
              }
            }
          }

          extractedLines.push(text);
        }

        rawText = extractedLines.join('\n');
        pageCount = Math.max(1, Math.ceil(paragraphs.length / 22));
      }
    } catch {
      rawText = '';
    }
  } else if (ext === 'txt' || ext === 'md') {
    fileType = 'TXT';
    rawText = await file.text();
    pageCount = Math.max(1, Math.ceil(rawText.split('\n').length / 35));
  } else {
    fileType = 'PDF';
    const buf = await file.arrayBuffer();
    const decoder = new TextDecoder('latin1');
    const pdfRaw = decoder.decode(buf.slice(0, Math.min(buf.byteLength, 250000)));
    const pageMatches = pdfRaw.match(/\/Type\s*\/Page\b/g);
    if (pageMatches && pageMatches.length > 0) {
      pageCount = pageMatches.length;
    }
    const textChunks: string[] = [];
    const parensRegex = /\(([^()\\]{4,180})\)/g;
    let m: RegExpExecArray | null;
    while ((m = parensRegex.exec(pdfRaw)) !== null) {
      const candidate = m[1].replace(/[^\x20-\x7E]/g, ' ').trim();
      if (/[a-zA-Z]{3,}/.test(candidate)) {
        textChunks.push(candidate);
      }
    }
    rawText = textChunks.join('\n');
  }

  const questions = parseQuestionsFromRawText(rawText, file.name, options);
  return {
    questions,
    pageCount,
    fileType,
    rawTextPreview: rawText.slice(0, 1200),
  };
}

export async function parseUploadedPptxTemplate(
  file: File,
): Promise<PptxTemplate> {
  return inspectUploadedPptxTemplate(file);
}

const SUP_TO_PLAIN: Record<string, string> = {
  '⁰': '0',
  '¹': '1',
  '²': '2',
  '³': '3',
  '⁴': '4',
  '⁵': '5',
  '⁶': '6',
  '⁷': '7',
  '⁸': '8',
  '⁹': '9',
  '⁺': '+',
  '⁻': '-',
  '⁼': '=',
  '⁽': '(',
  '⁾': ')',
  'ⁿ': 'n',
  'ⁱ': 'i',
};

const SUB_TO_PLAIN: Record<string, string> = {
  '₀': '0',
  '₁': '1',
  '₂': '2',
  '₃': '3',
  '₄': '4',
  '₅': '5',
  '₆': '6',
  '₇': '7',
  '₈': '8',
  '₉': '9',
};

function toPptxTextRuns(
  text: string,
  baseOpts: PptxGenJS.TextPropsOptions,
): PptxGenJS.TextProps[] {
  const runs: PptxGenJS.TextProps[] = [];
  let buf = '';
  let mode: 'normal' | 'sup' | 'sub' = 'normal';

  const flush = () => {
    if (!buf) return;
    runs.push({
      text: buf,
      options: {
        ...baseOpts,
        superscript: mode === 'sup' ? true : undefined,
        subscript: mode === 'sub' ? true : undefined,
      },
    });
    buf = '';
  };

  for (const ch of text) {
    if (SUP_TO_PLAIN[ch]) {
      if (mode !== 'sup') {
        flush();
        mode = 'sup';
      }
      buf += SUP_TO_PLAIN[ch];
    } else if (SUB_TO_PLAIN[ch]) {
      if (mode !== 'sub') {
        flush();
        mode = 'sub';
      }
      buf += SUB_TO_PLAIN[ch];
    } else {
      if (mode !== 'normal') {
        flush();
        mode = 'normal';
      }
      buf += ch;
    }
  }
  flush();
  return runs;
}

export async function buildPptxBlob(params: {
  deckName: string;
  templateName: string;
  template?: PptxTemplate;
  slideLayoutIndex: number;
  targetTextBoxIndex?: number;
  placementMode?: TextBoxPlacementMode;
  optionLayout?: OptionLayoutMode;
  customStyle?: SlideCustomStyle;
  subjectLabel: string;
  questions: ExtractedQuestion[];
  fontSizePt: number;
  autoFit: boolean;
  includePassages: boolean;
  darkTheme: boolean;
}): Promise<Blob> {
  // 1) TRUE XML-LEVEL TEMPLATE CLONING whenever the user uploaded a real .pptx master!
  if (params.template?.rawBuffer) {
    return generatePptxFromUploadedTemplate({
      template: params.template,
      selectedSlideIndex: params.slideLayoutIndex,
      targetTextBoxIndex: params.targetTextBoxIndex,
      placementMode: params.placementMode ?? 'template',
      optionLayout: params.optionLayout ?? 'stacked',
      customStyle: params.customStyle,
      questions: params.questions,
      fontSizePt: params.fontSizePt,
      autoFit: params.autoFit,
      includePassages: params.includePassages,
    });
  }

  // 2) Fallback generator (PptxGenJS) when no custom .pptx template is uploaded yet
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_16x9';
  pptx.author = 'Alexandria Studio';
  pptx.title = params.deckName;

  const cs = params.customStyle;
  const isRightHalf = params.placementMode === 'right-half';
  const isLeftHalf = params.placementMode === 'left-half';
  const isStacked = (params.optionLayout ?? 'stacked') === 'stacked';
  const bgHex =
    isRightHalf || isLeftHalf ? '000000' : params.darkTheme ? '10131F' : 'FFFFFF';
  const cardHex = params.darkTheme ? '181B27' : 'F5F3F4';
  const defaultTextHex =
    isRightHalf || isLeftHalf
      ? 'FFFFFF'
      : params.darkTheme
        ? 'E0E1F3'
        : '1B1C1D';
  const textHex = (cs?.textColorHex ?? defaultTextHex)
    .replace('#', '')
    .toUpperCase();
  const optTextHex = (cs?.optionColorHex ?? cs?.textColorHex ?? defaultTextHex)
    .replace('#', '')
    .toUpperCase();
  const fontFace = cs?.fontFamily || 'Arial';
  const mutedHex = params.darkTheme ? 'C6C5D5' : '434653';
  const accentHex = params.darkTheme ? '818CF8' : '094CB2';
  const badgeBg = params.darkTheme ? '262936' : 'D9E2FF';
  const badgeText = params.darkTheme ? 'BDC2FF' : '001946';

  const effectiveSize = params.autoFit
    ? Math.min(params.fontSizePt, 22)
    : params.fontSizePt;

  params.questions.forEach((q, idx) => {
    const slide = pptx.addSlide();
    slide.background = { color: bgHex };

    if (isRightHalf || isLeftHalf || isStacked || cs?.customBox) {
      const boxX = cs?.customBox
        ? (cs.customBox.xPct / 100) * 10
        : isRightHalf
          ? 5.0
          : isLeftHalf
            ? 0.45
            : 0.6;
      const boxY = cs?.customBox ? (cs.customBox.yPct / 100) * 5.625 : 0.65;
      const boxW = cs?.customBox
        ? (cs.customBox.wPct / 100) * 10
        : isRightHalf || isLeftHalf
          ? 4.7
          : 8.8;
      const boxH = cs?.customBox ? (cs.customBox.hPct / 100) * 5.625 : 4.35;

      const textItems: PptxGenJS.TextProps[] = [];
      if (params.includePassages && q.passageText) {
        textItems.push({
          text: `${q.passageTitle ?? 'Passage'}: ${q.passageText}`,
          options: {
            fontSize: Math.max(11, effectiveSize - 3),
            color: mutedHex,
            fontFace,
            breakLine: true,
          },
        });
      }

      const stemRuns = toPptxTextRuns(
        `${formatQuestionPrefix(q.number, cs?.questionPrefix)}${q.stem}`,
        {
          fontSize: effectiveSize,
          color: textHex,
          fontFace,
          bold: cs?.boldStem,
        },
      );
      if (stemRuns.length > 0) {
        stemRuns[stemRuns.length - 1].options = {
          ...stemRuns[stemRuns.length - 1].options,
          breakLine: true,
        };
      }
      textItems.push(...stemRuns);

      if (params.optionLayout === 'grid') {
        const row1 = toPptxTextRuns(
          `${formatOptionTag(0, cs?.optionStyle)} ${q.options[0] || ''}      ${formatOptionTag(1, cs?.optionStyle)} ${q.options[1] || ''}`,
          {
            fontSize: effectiveSize,
            color: optTextHex,
            fontFace,
            bold: cs?.boldOptions,
          },
        );
        if (row1.length > 0) {
          row1[row1.length - 1].options = {
            ...row1[row1.length - 1].options,
            breakLine: true,
          };
        }
        const row2 = toPptxTextRuns(
          `${formatOptionTag(2, cs?.optionStyle)} ${q.options[2] || ''}      ${formatOptionTag(3, cs?.optionStyle)} ${q.options[3] || ''}`,
          {
            fontSize: effectiveSize,
            color: optTextHex,
            fontFace,
            bold: cs?.boldOptions,
          },
        );
        textItems.push(...row1, ...row2);
      } else {
        q.options.forEach((opt, optIdx) => {
          const optRuns = toPptxTextRuns(
            `${formatOptionTag(optIdx, cs?.optionStyle)} ${opt || ''}`,
            {
              fontSize: effectiveSize,
              color: optTextHex,
              fontFace,
              bold: cs?.boldOptions,
            },
          );
          if (optRuns.length > 0 && optIdx < 3) {
            optRuns[optRuns.length - 1].options = {
              ...optRuns[optRuns.length - 1].options,
              breakLine: true,
            };
          }
          textItems.push(...optRuns);
        });
      }

      slide.addText(textItems, {
        x: boxX,
        y: boxY,
        w: boxW,
        h: boxH,
        valign: 'top',
        align: cs?.align ?? 'left',
        lineSpacingMultiple: cs?.lineSpacingPct
          ? cs.lineSpacingPct / 100
          : 1.15,
        margin: 4,
      });
      return;
    }

    // Standard 2-column card layout
    slide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: 10,
      h: 0.08,
      fill: { color: accentHex },
    });

    slide.addText(params.subjectLabel.toUpperCase(), {
      x: 0.6,
      y: 0.35,
      w: 5.5,
      h: 0.3,
      fontSize: 10,
      bold: true,
      color: accentHex,
      fontFace: 'Public Sans',
    });

    slide.addText(
      `Question ${idx + 1} of ${params.questions.length} · Layout ${params.slideLayoutIndex}`,
      {
        x: 6.2,
        y: 0.35,
        w: 3.2,
        h: 0.3,
        fontSize: 10,
        align: 'right',
        color: mutedHex,
        fontFace: 'Public Sans',
      },
    );

    let stemY = 0.85;
    if (params.includePassages && q.passageText) {
      slide.addShape(pptx.ShapeType.roundRect, {
        x: 0.6,
        y: 0.78,
        w: 8.8,
        h: 0.75,
        fill: { color: cardHex },
        rectRadius: 0.08,
      });
      slide.addText(`${q.passageTitle ?? 'Shared Passage'}: ${q.passageText}`, {
        x: 0.75,
        y: 0.84,
        w: 8.5,
        h: 0.65,
        fontSize: 10.5,
        color: mutedHex,
        fontFace: 'DM Sans',
      });
      stemY = 1.68;
    }

    slide.addText(
      toPptxTextRuns(`${q.number}. ${q.stem}`, {
        fontSize: effectiveSize,
        bold: true,
        color: textHex,
        fontFace: 'Noto Serif',
      }),
      {
        x: 0.6,
        y: stemY,
        w: 8.8,
        h: 1.45,
        valign: 'top',
      },
    );

    const letters = ['A', 'B', 'C', 'D'];
    const optStartY = stemY + 1.65;
    q.options.forEach((opt, optIdx) => {
      const col = optIdx % 2;
      const row = Math.floor(optIdx / 2);
      const x = 0.6 + col * 4.5;
      const y = optStartY + row * 0.78;

      slide.addShape(pptx.ShapeType.roundRect, {
        x,
        y,
        w: 4.3,
        h: 0.62,
        fill: { color: cardHex },
        rectRadius: 0.08,
      });

      slide.addShape(pptx.ShapeType.ellipse, {
        x: x + 0.14,
        y: y + 0.15,
        w: 0.32,
        h: 0.32,
        fill: { color: badgeBg },
      });

      slide.addText(letters[optIdx], {
        x: x + 0.14,
        y: y + 0.15,
        w: 0.32,
        h: 0.32,
        fontSize: 10,
        bold: true,
        align: 'center',
        valign: 'middle',
        color: badgeText,
      });

      slide.addText(
        toPptxTextRuns(opt || '[Missing Option]', {
          fontSize: 12.5,
          color: textHex,
          fontFace: 'DM Sans',
        }),
        {
          x: x + 0.56,
          y: y + 0.1,
          w: 3.6,
          h: 0.42,
          valign: 'middle',
        },
      );
    });

    slide.addText(params.templateName, {
      x: 0.6,
      y: 5.15,
      w: 4.5,
      h: 0.25,
      fontSize: 9,
      color: mutedHex,
    });
    slide.addText('Alexandria Editorial Suite', {
      x: 5.5,
      y: 5.15,
      w: 3.9,
      h: 0.25,
      fontSize: 9,
      align: 'right',
      color: mutedHex,
    });
  });

  return (await pptx.write({ outputType: 'blob' })) as Blob;
}

export async function exportToPptx(params: {
  deckName: string;
  templateName: string;
  template?: PptxTemplate;
  slideLayoutIndex: number;
  targetTextBoxIndex?: number;
  placementMode?: TextBoxPlacementMode;
  optionLayout?: OptionLayoutMode;
  customStyle?: SlideCustomStyle;
  subjectLabel: string;
  questions: ExtractedQuestion[];
  fontSizePt: number;
  autoFit: boolean;
  includePassages: boolean;
  darkTheme: boolean;
}) {
  const outBlob = await buildPptxBlob(params);
  const safeName = params.deckName.endsWith('.pptx')
    ? params.deckName
    : `${params.deckName}.pptx`;
  triggerDownload(outBlob, safeName);
}

export async function buildDocxBlob(params: {
  title: string;
  questions: ExtractedQuestion[];
  includeOptionE: boolean;
  includeExplanations: boolean;
  maintainOriginalNumbering: boolean;
  removeHindi: boolean;
}): Promise<Blob> {
  const children: Paragraph[] = [
    new Paragraph({
      text: params.title,
      heading: HeadingLevel.HEADING_1,
    }),
    new Paragraph({
      children: [
        new TextRun({
          text: `Compiled by Alexandria Studio · ${params.questions.length} Questions`,
          italics: true,
          size: 20,
        }),
      ],
      spacing: { after: 300 },
    }),
  ];

  params.questions.forEach((q, idx) => {
    const num = params.maintainOriginalNumbering ? q.number : idx + 1;
    const stem = params.removeHindi
      ? q.stem.replace(/[\u0900-\u097F]+/g, '')
      : q.stem;

    children.push(
      new Paragraph({
        children: [
          new TextRun({ text: `${num}. `, bold: true, size: 24 }),
          new TextRun({ text: stem, size: 24 }),
        ],
        spacing: { before: 200, after: 120 },
      }),
    );

    const letters = ['A', 'B', 'C', 'D'];
    q.options.forEach((opt, oIdx) => {
      children.push(
        new Paragraph({
          children: [
            new TextRun({ text: `   (${letters[oIdx]}) `, bold: true, size: 22 }),
            new TextRun({ text: opt || '[Empty]', size: 22 }),
          ],
          spacing: { after: 60 },
        }),
      );
    });

    if (params.includeOptionE && q.optionE) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({ text: '   (E) ', bold: true, size: 22 }),
            new TextRun({ text: q.optionE, size: 22 }),
          ],
          spacing: { after: 60 },
        }),
      );
    }

    if (params.includeExplanations && q.explanation) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: 'Answer Explanation: ',
              bold: true,
              italics: true,
              size: 20,
            }),
            new TextRun({ text: q.explanation, italics: true, size: 20 }),
          ],
          spacing: { after: 160 },
        }),
      );
    }
  });

  const doc = new Document({
    sections: [{ children }],
  });

  return Packer.toBlob(doc);
}

export async function exportToDocx(params: {
  title: string;
  questions: ExtractedQuestion[];
  includeOptionE: boolean;
  includeExplanations: boolean;
  maintainOriginalNumbering: boolean;
  removeHindi: boolean;
}) {
  const blob = await buildDocxBlob(params);
  triggerDownload(blob, 'Combined_Science_Bank_2024.docx');
}

export function buildTxtBlob(params: {
  title: string;
  questions: ExtractedQuestion[];
  includeOptionE: boolean;
  includeExplanations: boolean;
  maintainOriginalNumbering: boolean;
  removeHindi: boolean;
}): Blob {
  const lines: string[] = [
    params.title,
    `Generated by Alexandria Studio · ${params.questions.length} Questions`,
    '='.repeat(64),
    '',
  ];

  params.questions.forEach((q, idx) => {
    const num = params.maintainOriginalNumbering ? q.number : idx + 1;
    const stem = params.removeHindi
      ? q.stem.replace(/[\u0900-\u097F]+/g, '')
      : q.stem;
    lines.push(`${num}. ${stem}`);
    const letters = ['A', 'B', 'C', 'D'];
    q.options.forEach((opt, oIdx) => {
      lines.push(`   (${letters[oIdx]}) ${opt || '[Missing]'}`);
    });
    if (params.includeOptionE && q.optionE) {
      lines.push(`   (E) ${q.optionE}`);
    }
    if (params.includeExplanations && q.explanation) {
      lines.push(`   Explanation: ${q.explanation}`);
    }
    lines.push('');
  });

  return new Blob([lines.join('\n')], { type: 'text/plain;charset=utf-8' });
}

export function exportToTxt(params: {
  title: string;
  questions: ExtractedQuestion[];
  includeOptionE: boolean;
  includeExplanations: boolean;
  maintainOriginalNumbering: boolean;
  removeHindi: boolean;
  filename?: string;
}) {
  const blob = buildTxtBlob(params);
  triggerDownload(blob, params.filename ?? 'Compiled_Question_Bank.txt');
}

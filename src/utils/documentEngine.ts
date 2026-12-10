import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import type {
  BulkGenerationConfig,
  ExtractedQuestion,
  ExtractionOptions,
  ExtractionProgressInfo,
  OptionLayoutMode,
  PptxTemplate,
  SlideCustomStyle,
  SlideOverridePatch,
  SlidePlaceholderMapping,
  TextBoxPlacementMode,
} from '../types';
import {
  splitScriptSegments,
  toSubscriptUnicode,
  toSuperscriptUnicode,
} from './mathText';
import {
  analyzeQuestionQuality,
  parseQuestionsFromPages,
  parseQuestionsFromRawText,
} from './questionParser';
import {
  generatePptxFromUploadedTemplate,
  inspectUploadedPptxTemplate,
} from './pptxTemplateEngine';
import {
  buildQuestionSlideLines,
  buildSlideDeckPlan,
  computeIntelligentTextFit,
  DEFAULT_BULK_CONFIG,
  DEFAULT_FONT_FAMILY,
  DEFAULT_LINE_SPACING_PCT,
  DEFAULT_OPTION_FONT_PT,
  DEFAULT_PARAGRAPH_SPACING_PT,
  DEFAULT_QUESTION_FONT_PT,
  getPresetPlacementBox,
  type SlideLineSpec,
} from './slideDeckEngine';
import { resolveEffectiveSlideConfig } from './slideCommandEngine';

// Re-export parser & QC utilities for consumers
export {
  analyzeQuestionQuality,
  parseQuestionsFromPages,
  parseQuestionsFromRawText,
};

// Configure PDF.js worker using Vite's bundled asset URL (relative-path safe for GitHub Pages)
pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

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

function sanitizeFilename(base: string, ext: string): string {
  const clean = base
    .replace(/\.[^.]+$/, '')
    .replace(/[^a-zA-Z0-9_\- ]+/g, '')
    .trim()
    .replace(/\s+/g, '_');
  return `${clean || 'Alexandria_Export'}.${ext}`;
}

function wrapIfCompound(expr: string): string {
  const t = expr.trim();
  if (!t) return '';
  if (/^[A-Za-z0-9α-ωΑ-Ω⁰¹²³⁴⁵⁶⁷⁸⁹₀-₉.]+$/.test(t)) return t;
  if (t.startsWith('(') && t.endsWith(')')) return t;
  return `(${t})`;
}

/**
 * Recursively extracts text from Word OMML (<m:oMath>) nodes, preserving:
 * - superscripts (<m:sSup>), subscripts (<m:sSub>), sub-superscripts (<m:sSubSup>)
 * - fractions (<m:f>)
 * - square, cube, and nth roots (<m:rad> with <m:deg>)
 * - integrals, summations, and products (<m:nary>)
 * - matrices (<m:m>) and determinants / delimiters (<m:d>)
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
    return `${wrapIfCompound(num)}/${wrapIfCompound(den)}`;
  }

  if (local === 'rad') {
    let deg = '';
    let expr = '';
    for (const child of Array.from(node.children)) {
      if (child.localName === 'deg') deg += extractOmmlNode(child);
      else if (child.localName === 'e') expr += extractOmmlNode(child);
    }
    const cleanDeg = deg.trim();
    const cleanExpr = expr.trim();
    if (cleanDeg === '3') return `∛(${cleanExpr})`;
    if (cleanDeg === '4') return `∜(${cleanExpr})`;
    if (cleanDeg && cleanDeg !== '2') {
      return `${toSuperscriptUnicode(cleanDeg)}√(${cleanExpr})`;
    }
    return `√(${cleanExpr})`;
  }

  if (local === 'nary') {
    let op = '∫';
    let sub = '';
    let sup = '';
    let expr = '';
    for (const child of Array.from(node.children)) {
      if (child.localName === 'naryPr') {
        const chrEl = Array.from(child.children).find(
          (c) => c.localName === 'chr',
        );
        const val = chrEl?.getAttribute('m:val') ?? chrEl?.getAttribute('val');
        if (val) op = val;
      } else if (child.localName === 'sub') {
        sub += extractOmmlNode(child);
      } else if (child.localName === 'sup') {
        sup += extractOmmlNode(child);
      } else if (child.localName === 'e') {
        expr += extractOmmlNode(child);
      }
    }
    const subStr = sub.trim() ? toSubscriptUnicode(sub.trim()) : '';
    const supStr = sup.trim() ? toSuperscriptUnicode(sup.trim()) : '';
    return `${op}${subStr}${supStr} ${expr.trim()}`.trim();
  }

  if (local === 'm') {
    const rows: string[] = [];
    for (const child of Array.from(node.children)) {
      if (child.localName === 'mr') {
        const cells: string[] = [];
        for (const cell of Array.from(child.children)) {
          if (cell.localName === 'e') {
            cells.push(extractOmmlNode(cell).trim());
          }
        }
        rows.push(cells.join(', '));
      }
    }
    return `[${rows.join('; ')}]`;
  }

  if (local === 'd') {
    let beg = '(';
    let end = ')';
    const items: string[] = [];
    for (const child of Array.from(node.children)) {
      if (child.localName === 'dPr') {
        const begEl = Array.from(child.children).find(
          (c) => c.localName === 'begChr',
        );
        const endEl = Array.from(child.children).find(
          (c) => c.localName === 'endChr',
        );
        beg =
          begEl?.getAttribute('m:val') ?? begEl?.getAttribute('val') ?? beg;
        end =
          endEl?.getAttribute('m:val') ?? endEl?.getAttribute('val') ?? end;
      } else if (child.localName === 'e') {
        items.push(extractOmmlNode(child).trim());
      }
    }
    return `${beg}${items.join(', ')}${end}`;
  }

  if (local === 'bar' || local === 'acc') {
    let expr = '';
    for (const child of Array.from(node.children)) {
      if (child.localName === 'e') expr += extractOmmlNode(child);
    }
    return expr;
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
          } else if (rLocal === 'sym') {
            const ch =
              rChild.getAttribute('w:char') ?? rChild.getAttribute('char');
            if (ch) {
              const code = parseInt(ch, 16);
              if (!Number.isNaN(code)) {
                runText += String.fromCharCode(code);
              }
            }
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

const DOCX_OPT_CELL_REGEX =
  /^(?:\([A-E]\)|\[[A-E]\]|[A-E][\.\)]|Option\s*\(?[A-E]\)?)\s*[:\-]?\s*\S*/i;
const DOCX_QNUM_CELL_REGEX =
  /^(?:(?:Question\s*(?:No\.?)?|Ques\.?|Q\.?)\s*[-:]?\s*\d{1,3}\s*[\.\):\-]?|\(\d{1,3}\)|\d{1,3}[\.\):])$/i;

/**
 * Extracts a Word <w:tbl> table.
 * - If a row is a layout table holding options (e.g. "(A) 12" | "(B) 24") or a
 *   2-column question-number layout ("1." | "Stem text"), emit normal lines so
 *   options stay attached to their question instead of being buried in stem tables.
 * - Otherwise preserve real data/match tables as pipe-delimited rows ("| col1 | col2 |").
 */
function extractDocxTableLines(tbl: Element): string[] {
  const lines: string[] = [];
  const rows = Array.from(tbl.children).filter((c) => c.localName === 'tr');
  for (const row of rows) {
    const cells = Array.from(row.children).filter((c) => c.localName === 'tc');
    const cellValues = cells.map((tc) => {
      const paras = Array.from(tc.getElementsByTagNameNS('*', 'p'));
      return paras
        .map((p) => extractDocxParagraphText(p).trim())
        .filter(Boolean)
        .join(' ')
        .replace(/\|/g, '/')
        .trim();
    });
    const nonEmpty = cellValues.filter(Boolean);
    if (nonEmpty.length === 0) continue;

    // Layout table row containing options like "(A) ..." | "(B) ..."
    if (nonEmpty.every((v) => DOCX_OPT_CELL_REGEX.test(v))) {
      for (const optCell of nonEmpty) {
        lines.push(optCell);
      }
      continue;
    }

    // 2-column layout table row with question number in col 1 and stem in col 2
    if (
      nonEmpty.length === 2 &&
      DOCX_QNUM_CELL_REGEX.test(nonEmpty[0]) &&
      !DOCX_OPT_CELL_REGEX.test(nonEmpty[1])
    ) {
      lines.push(`${nonEmpty[0]} ${nonEmpty[1]}`);
      continue;
    }

    lines.push(`| ${cellValues.join(' | ')} |`);
  }
  return lines;
}

interface DocxNumLevelInfo {
  numFmt: string;
  lvlText: string;
  start: number;
}

/**
 * Reads word/numbering.xml inside a .docx archive so Word auto-numbered lists
 * distinguish numeric questions (decimal) from lettered options (upperLetter/lowerLetter)
 * and bullets — preventing Word options from being misnumbered as "1.", "2.", "3.", "4."!
 */
async function parseDocxNumberingLookup(
  zip: JSZip,
  parser: DOMParser,
): Promise<(numId: string, ilvl: string) => DocxNumLevelInfo | null> {
  const numXml = await zip.file('word/numbering.xml')?.async('string');
  if (!numXml) return () => null;

  const numDoc = parser.parseFromString(numXml, 'application/xml');
  const abstractMap = new Map<string, Map<string, DocxNumLevelInfo>>();

  for (const abs of Array.from(numDoc.getElementsByTagNameNS('*', 'abstractNum'))) {
    const absId =
      abs.getAttribute('w:abstractNumId') ?? abs.getAttribute('abstractNumId');
    if (!absId) continue;
    const lvlMap = new Map<string, DocxNumLevelInfo>();
    for (const lvl of Array.from(abs.children).filter((c) => c.localName === 'lvl')) {
      const ilvl = lvl.getAttribute('w:ilvl') ?? lvl.getAttribute('ilvl') ?? '0';
      const fmtEl = Array.from(lvl.children).find((c) => c.localName === 'numFmt');
      const txtEl = Array.from(lvl.children).find((c) => c.localName === 'lvlText');
      const startEl = Array.from(lvl.children).find((c) => c.localName === 'start');
      const numFmt = fmtEl?.getAttribute('w:val') ?? fmtEl?.getAttribute('val') ?? '';
      const lvlText = txtEl?.getAttribute('w:val') ?? txtEl?.getAttribute('val') ?? '';
      const startRaw = Number(
        startEl?.getAttribute('w:val') ?? startEl?.getAttribute('val') ?? '1',
      );
      lvlMap.set(ilvl, {
        numFmt,
        lvlText,
        start: Number.isFinite(startRaw) && startRaw >= 1 ? startRaw : 1,
      });
    }
    abstractMap.set(absId, lvlMap);
  }

  const numToAbstract = new Map<
    string,
    { absId: string; startOverrides: Map<string, number> }
  >();
  for (const numEl of Array.from(numDoc.getElementsByTagNameNS('*', 'num'))) {
    const numId = numEl.getAttribute('w:numId') ?? numEl.getAttribute('numId');
    if (!numId) continue;
    const absRef = Array.from(numEl.children).find(
      (c) => c.localName === 'abstractNumId',
    );
    const absId =
      absRef?.getAttribute('w:val') ?? absRef?.getAttribute('val') ?? '';
    const startOverrides = new Map<string, number>();
    for (const ov of Array.from(numEl.children).filter(
      (c) => c.localName === 'lvlOverride',
    )) {
      const ilvl = ov.getAttribute('w:ilvl') ?? ov.getAttribute('ilvl') ?? '0';
      const so = Array.from(ov.children).find(
        (c) => c.localName === 'startOverride',
      );
      const val = Number(so?.getAttribute('w:val') ?? so?.getAttribute('val'));
      if (Number.isFinite(val) && val >= 1) {
        startOverrides.set(ilvl, val);
      }
    }
    numToAbstract.set(numId, { absId, startOverrides });
  }

  return (numId: string, ilvl: string): DocxNumLevelInfo | null => {
    const entry = numToAbstract.get(numId);
    if (!entry) return null;
    const base = abstractMap.get(entry.absId)?.get(ilvl);
    if (!base) return null;
    const startOverride = entry.startOverrides.get(ilvl);
    return {
      ...base,
      start: startOverride ?? base.start,
    };
  };
}

const QUICK_Q_DETECT_REGEX =
  /^(?:(?:Question\s*(?:No\.?)?|Ques\.?|Q\.?)\s*[-:]?\s*\d{1,3}\s*[\.\):\-]?\s+|(?:\(\d{1,3}\)|\d{1,3}[\.\):])\s+).+/i;

function estimateQuestionsInLines(lines: string[]): number {
  let count = 0;
  for (const l of lines) {
    if (QUICK_Q_DETECT_REGEX.test(l.trim())) count += 1;
  }
  return count;
}

async function renderPdfPageToDataUrl(
  page: pdfjsLib.PDFPageProxy,
): Promise<string | undefined> {
  if (typeof document === 'undefined') return undefined;
  try {
    const viewport = page.getViewport({ scale: 1.2 });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(viewport.width));
    canvas.height = Math.max(1, Math.floor(viewport.height));
    const ctx = canvas.getContext('2d');
    if (!ctx) return undefined;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport, canvas }).promise;
    const dataUrl = canvas.toDataURL('image/jpeg', 0.78);
    // Release canvas bitmap memory immediately
    canvas.width = 0;
    canvas.height = 0;
    return dataUrl;
  } catch {
    return undefined;
  }
}

/**
 * Extracts multi-page text and visual page previews from real PDF documents via PDF.js,
 * capturing per-page failures without aborting and reporting exact per-page progress.
 */
async function extractPdfPageTexts(
  file: File,
  onProgress?: (info: ExtractionProgressInfo) => void,
): Promise<{
  pageTexts: string[];
  pageImages: string[];
  pageCount: number;
  failedPages: number[];
}> {
  const data = new Uint8Array(await file.arrayBuffer());
  const loadingTask = pdfjsLib.getDocument({ data });
  const pdf = await loadingTask.promise;
  const pageCount = pdf.numPages;
  const pageTexts: string[] = [];
  const pageImages: string[] = [];
  const failedPages: number[] = [];
  let runningQuestionsEstimate = 0;
  const maxVisualPreviewPages = 40;

  for (let p = 1; p <= pageCount; p++) {
    try {
      const page = await pdf.getPage(p);
      const content = await page.getTextContent();

      interface PositionedItem {
        str: string;
        x: number;
        y: number;
        h: number;
        w: number;
      }

      const items: PositionedItem[] = [];
      for (const rawItem of content.items) {
        if (!('str' in rawItem) || !rawItem.str) continue;
        const tr = rawItem.transform;
        const x = tr[4] ?? 0;
        const y = tr[5] ?? 0;
        const h = Math.abs(rawItem.height || tr[3] || 10);
        const w = Math.abs(rawItem.width || 0);
        items.push({ str: rawItem.str, x, y, h, w });
      }

      // Group items into visual lines by Y-coordinate (PDF origin is bottom-left)
      items.sort((a, b) => {
        if (Math.abs(b.y - a.y) > 4.5) return b.y - a.y;
        return a.x - b.x;
      });

      const lines: PositionedItem[][] = [];
      for (const item of items) {
        const lastLine = lines[lines.length - 1];
        if (!lastLine) {
          lines.push([item]);
          continue;
        }
        const refY = lastLine[0].y;
        const refH = Math.max(8, lastLine[0].h);
        if (Math.abs(item.y - refY) <= refH * 0.55) {
          lastLine.push(item);
        } else {
          lines.push([item]);
        }
      }

      const renderedLines: string[] = [];
      for (const line of lines) {
        line.sort((a, b) => a.x - b.x);
        const baselineY = line[0].y;
        const baselineH = Math.max(8, line[0].h);
        let lineStr = '';

        for (let idx = 0; idx < line.length; idx++) {
          const cur = line[idx];
          const prev = idx > 0 ? line[idx - 1] : null;
          const text = cur.str;
          const trimmedTok = text.trim();

          const isSmallElevated =
            idx > 0 &&
            cur.y > baselineY + baselineH * 0.22 &&
            cur.h < baselineH * 0.86 &&
            /^[0-9+\-=()a-z]+$/.test(trimmedTok) &&
            trimmedTok.length <= 6;

          const isSmallLowered =
            idx > 0 &&
            cur.y < baselineY - baselineH * 0.2 &&
            cur.h < baselineH * 0.86 &&
            /^[0-9+\-=()aehijklmnoprstuvx]+$/.test(trimmedTok) &&
            trimmedTok.length <= 6;

          if (prev && !isSmallElevated && !isSmallLowered) {
            const gap = cur.x - (prev.x + prev.w);
            if (
              gap > baselineH * 0.22 &&
              !lineStr.endsWith(' ') &&
              !text.startsWith(' ')
            ) {
              lineStr += ' ';
            }
          }

          if (isSmallElevated) {
            lineStr += toSuperscriptUnicode(trimmedTok);
          } else if (isSmallLowered) {
            lineStr += toSubscriptUnicode(trimmedTok);
          } else {
            lineStr += text;
          }
        }

        const trimmed = lineStr.replace(/\s+/g, ' ').trim();
        if (trimmed) renderedLines.push(trimmed);
      }

      pageTexts.push(renderedLines.join('\n'));
      runningQuestionsEstimate += estimateQuestionsInLines(renderedLines);

      if (p <= maxVisualPreviewPages) {
        const imgUrl = await renderPdfPageToDataUrl(page);
        pageImages.push(imgUrl ?? '');
      } else {
        pageImages.push('');
      }
    } catch (pageErr) {
      console.warn(`Failed to extract PDF page ${p}:`, pageErr);
      failedPages.push(p);
      pageTexts.push('');
      pageImages.push('');
    }

    const pagePct = Math.round(10 + (p / Math.max(1, pageCount)) * 58);
    onProgress?.({
      stage: 'extracting-pages',
      stageLabel: `Extracting page ${p} of ${pageCount}`,
      pagesProcessed: p,
      totalPages: pageCount,
      questionsDetected: runningQuestionsEstimate,
      failedPages: [...failedPages],
      percent: Math.min(68, pagePct),
    });
  }

  return { pageTexts, pageImages, pageCount, failedPages };
}

export function reparseQuestionText(
  rawText: string,
  sourceName: string,
  options: ExtractionOptions,
): ExtractedQuestion[] {
  return parseQuestionsFromRawText(rawText, sourceName, options);
}

export function reparseQuestionPages(
  pageTexts: string[],
  sourceName: string,
  options: ExtractionOptions,
): ExtractedQuestion[] {
  return parseQuestionsFromPages(pageTexts, sourceName, options);
}

export interface ParsedQuestionFileResult {
  questions: ExtractedQuestion[];
  pageCount: number;
  fileType: 'PDF' | 'DOCX' | 'TXT';
  rawTextPreview: string;
  rawFullText: string;
  pageTexts: string[];
  pageImages: string[];
  failedPages: number[];
  extractionStats: ExtractionProgressInfo;
}

export async function parseUploadedQuestionFile(
  file: File,
  options: ExtractionOptions,
  onProgress?: (info: ExtractionProgressInfo) => void,
): Promise<ParsedQuestionFileResult> {
  const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
  let rawText = '';
  let pageTexts: string[] = [];
  let pageImages: string[] = [];
  let failedPages: number[] = [];
  let pageCount = 1;
  let fileType: 'PDF' | 'DOCX' | 'TXT' = 'PDF';

  onProgress?.({
    stage: 'reading-file',
    stageLabel: `Reading ${file.name}`,
    pagesProcessed: 0,
    totalPages: 1,
    questionsDetected: 0,
    failedPages: [],
    percent: 5,
  });

  if (ext === 'docx') {
    fileType = 'DOCX';
    try {
      const zip = await JSZip.loadAsync(await file.arrayBuffer());
      const docXml = await zip.file('word/document.xml')?.async('string');
      if (docXml) {
        const parser = new DOMParser();
        const xmlDoc = parser.parseFromString(docXml, 'application/xml');
        const body = xmlDoc.getElementsByTagNameNS('*', 'body')[0] ?? xmlDoc;
        const lookupNumLevel = await parseDocxNumberingLookup(zip, parser);

        const listCounters = new Map<string, number>();
        const activeLetterKeys = new Set<string>();
        const extractedLines: string[] = [];

        const hasExistingQuestionPrefix = (s: string) =>
          /^(?:(?:Question\s*(?:No\.?)?|Ques\.?|Q\.?)\s*[-:]?\s*\d{1,3}\b|\(\d{1,3}\)\s|\d{1,3}\s*[\.\):]\s)/i.test(
            s,
          );
        const hasExistingOptionPrefix = (s: string) =>
          /^(?:\([A-E]\)|\[[A-E]\]|[A-E][\.\):]\s|Option\s*\(?[A-E]\)?\b)/i.test(
            s,
          );

        // Walk direct body children in exact document order so paragraphs AND tables stay interleaved
        const bodyChildren = Array.from(body.children);
        const totalNodes = Math.max(1, bodyChildren.length);

        for (let idx = 0; idx < bodyChildren.length; idx++) {
          const node = bodyChildren[idx];
          const local = node.localName;

          if (local === 'p') {
            let text = extractDocxParagraphText(node).trim();
            if (!text) continue;

            const pPr = Array.from(node.children).find((c) => c.localName === 'pPr');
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
                const levelInfo = lookupNumLevel(numId, ilvl);
                const numFmt = (levelInfo?.numFmt ?? '').toLowerCase();
                const key = `${numId}:${ilvl}`;

                // Never overwrite an explicit question or option prefix already present in text
                if (
                  !hasExistingQuestionPrefix(text) &&
                  !hasExistingOptionPrefix(text)
                ) {
                  if (
                    numFmt === 'upperletter' ||
                    numFmt === 'lowerletter' ||
                    (!numFmt && ilvl === '1')
                  ) {
                    // Word lettered option list -> ALWAYS emit (A)-(E), NEVER "1.", "2.", "3.", "4."!
                    const prev = listCounters.get(key) ?? 0;
                    const nextVal = prev + 1;
                    listCounters.set(key, nextVal);
                    activeLetterKeys.add(key);
                    if (nextVal >= 1 && nextVal <= 5) {
                      const letter = ['A', 'B', 'C', 'D', 'E'][nextVal - 1];
                      text = `(${letter}) ${text}`;
                    }
                  } else if (numFmt === 'bullet' || numFmt === 'none') {
                    // Bulleted continuation/note inside a question — do NOT turn into a numbered question
                  } else if (
                    (numFmt === 'lowerroman' || numFmt === 'upperroman') &&
                    ilvl !== '0'
                  ) {
                    const prev = listCounters.get(key) ?? 0;
                    const nextVal = prev + 1;
                    listCounters.set(key, nextVal);
                    const romans = ['i', 'ii', 'iii', 'iv', 'v', 'vi'];
                    const sym = romans[nextVal - 1] ?? String(nextVal);
                    text = `(${sym}) ${text}`;
                  } else if (ilvl === '0' || numFmt === 'decimal') {
                    const prev = listCounters.get(key);
                    const nextVal =
                      prev === undefined ? (levelInfo?.start ?? 1) : prev + 1;
                    listCounters.set(key, nextVal);
                    // Reset ALL lettered option counters (including separate Word numIds) when a new question starts!
                    listCounters.set(`${numId}:1`, 0);
                    for (const lKey of activeLetterKeys) {
                      listCounters.set(lKey, 0);
                    }
                    text = `${nextVal}. ${text}`;
                  }
                } else if (hasExistingQuestionPrefix(text)) {
                  // Explicit question text in paragraph -> reset lettered option counters too
                  for (const lKey of activeLetterKeys) {
                    listCounters.set(lKey, 0);
                  }
                }
              }
            } else if (hasExistingQuestionPrefix(text)) {
              for (const lKey of activeLetterKeys) {
                listCounters.set(lKey, 0);
              }
            }

            extractedLines.push(text);
          } else if (local === 'tbl') {
            const tableLines = extractDocxTableLines(node);
            extractedLines.push(...tableLines);
          }

          if (idx % 20 === 0 || idx === bodyChildren.length - 1) {
            const estPages = Math.max(1, Math.ceil(extractedLines.length / 28));
            const pct = Math.round(12 + ((idx + 1) / totalNodes) * 56);
            onProgress?.({
              stage: 'extracting-pages',
              stageLabel: `Parsing Word XML structure (${idx + 1}/${totalNodes} blocks)`,
              pagesProcessed: estPages,
              totalPages: estPages,
              questionsDetected: estimateQuestionsInLines(extractedLines),
              failedPages: [],
              percent: Math.min(68, pct),
            });
          }
        }

        rawText = extractedLines.join('\n');
        const linesPerPage = 28;
        pageCount = Math.max(1, Math.ceil(extractedLines.length / linesPerPage));
        pageTexts = [];
        for (let i = 0; i < extractedLines.length; i += linesPerPage) {
          pageTexts.push(extractedLines.slice(i, i + linesPerPage).join('\n'));
        }
        if (pageTexts.length === 0) pageTexts = [''];
      }
    } catch {
      rawText = '';
      pageTexts = [''];
      failedPages = [1];
    }
  } else if (ext === 'txt' || ext === 'md') {
    fileType = 'TXT';
    rawText = await file.text();
    const splitLines = rawText.split(/\r?\n/);
    const linesPerPage = 36;
    pageCount = Math.max(1, Math.ceil(splitLines.length / linesPerPage));
    for (let i = 0; i < splitLines.length; i += linesPerPage) {
      pageTexts.push(splitLines.slice(i, i + linesPerPage).join('\n'));
    }
    if (pageTexts.length === 0) pageTexts = [''];
    onProgress?.({
      stage: 'extracting-pages',
      stageLabel: `Segmented ${pageCount} text page${pageCount === 1 ? '' : 's'}`,
      pagesProcessed: pageCount,
      totalPages: pageCount,
      questionsDetected: estimateQuestionsInLines(splitLines),
      failedPages: [],
      percent: 68,
    });
  } else {
    fileType = 'PDF';
    try {
      const pdfResult = await extractPdfPageTexts(file, onProgress);
      pageTexts = pdfResult.pageTexts;
      pageImages = pdfResult.pageImages;
      failedPages = pdfResult.failedPages;
      pageCount = Math.max(1, pdfResult.pageCount);
      rawText = pageTexts.join('\n');
    } catch (err) {
      console.warn('PDF.js extraction failed:', err);
      rawText = '';
      pageTexts = [''];
      pageImages = [];
      failedPages = [1];
      pageCount = 1;
    }
  }

  // Stage 3: Question boundary detection & shared passage binding
  onProgress?.({
    stage: 'detecting-boundaries',
    stageLabel: 'Detecting question boundaries & shared passages',
    pagesProcessed: pageCount,
    totalPages: pageCount,
    questionsDetected: estimateQuestionsInLines(rawText.split(/\r?\n/)),
    failedPages,
    percent: 78,
  });

  // Yield a macro-frame so the UI renders the real stage progress before parsing
  await new Promise((resolve) => setTimeout(resolve, 16));

  const questions = parseQuestionsFromPages(pageTexts, file.name, options);

  // Stage 4: Math & table verification pass
  onProgress?.({
    stage: 'analyzing-math',
    stageLabel: `Verified math & structures across ${questions.length} question${questions.length === 1 ? '' : 's'}`,
    pagesProcessed: pageCount,
    totalPages: pageCount,
    questionsDetected: questions.length,
    failedPages,
    percent: 90,
  });

  await new Promise((resolve) => setTimeout(resolve, 16));

  // Stage 5: Quality Control summary complete -> ONLY NOW emit 100%
  const finalStats: ExtractionProgressInfo = {
    stage: 'completed',
    stageLabel:
      failedPages.length > 0
        ? `Completed with ${failedPages.length} failed page${failedPages.length === 1 ? '' : 's'}`
        : 'Extraction & Quality Control complete',
    pagesProcessed: pageCount - failedPages.length,
    totalPages: pageCount,
    questionsDetected: questions.length,
    failedPages,
    percent: 100,
  };
  onProgress?.(finalStats);

  return {
    questions,
    pageCount,
    fileType,
    rawTextPreview: rawText.slice(0, 2400),
    rawFullText: rawText,
    pageTexts,
    pageImages,
    failedPages,
    extractionStats: finalStats,
  };
}

export async function parseUploadedPptxTemplate(
  file: File,
): Promise<PptxTemplate> {
  return inspectUploadedPptxTemplate(file);
}

function toPptxTextRuns(
  text: string,
  baseOpts: PptxGenJS.TextPropsOptions,
): PptxGenJS.TextProps[] {
  return splitScriptSegments(text).map((seg) => ({
    text: seg.text,
    options: {
      ...baseOpts,
      superscript: seg.mode === 'sup' ? true : undefined,
      subscript: seg.mode === 'sub' ? true : undefined,
    },
  }));
}

function toDocxTextRuns(
  text: string,
  opts: { bold?: boolean; italics?: boolean; size?: number },
): TextRun[] {
  return splitScriptSegments(text).map(
    (seg) =>
      new TextRun({
        text: seg.text,
        bold: opts.bold,
        italics: opts.italics,
        size: opts.size,
        superScript: seg.mode === 'sup' ? true : undefined,
        subScript: seg.mode === 'sub' ? true : undefined,
      }),
  );
}

export async function buildPptxBlob(params: {
  deckName: string;
  templateName: string;
  template?: PptxTemplate;
  slideLayoutIndex: number;
  targetTextBoxIndex?: number;
  placeholderMapping?: SlidePlaceholderMapping;
  placementMode?: TextBoxPlacementMode;
  optionLayout?: OptionLayoutMode;
  customStyle?: SlideCustomStyle;
  slideOverrides?: Record<number, SlideOverridePatch>;
  questionOverrides?: Record<number, SlideOverridePatch>;
  subjectLabel: string;
  questions: ExtractedQuestion[];
  fontSizePt: number;
  optionFontSizePt?: number;
  autoFit: boolean;
  includePassages: boolean;
  includeAnswerKeySlide?: boolean;
  bulkConfig?: BulkGenerationConfig;
  darkTheme: boolean;
  onProgress?: (current: number, total: number) => void;
}): Promise<Blob> {
  // 1) TRUE XML-LEVEL TEMPLATE CLONING whenever the user uploaded a real .pptx master!
  if (params.template?.rawBuffer) {
    return generatePptxFromUploadedTemplate({
      template: params.template,
      selectedSlideIndex: params.slideLayoutIndex,
      targetTextBoxIndex: params.targetTextBoxIndex,
      placeholderMapping: params.placeholderMapping,
      placementMode: params.placementMode ?? 'template',
      optionLayout: params.optionLayout ?? 'stacked',
      customStyle: params.customStyle,
      slideOverrides: params.slideOverrides,
      questionOverrides: params.questionOverrides,
      questions: params.questions,
      subjectLabel: params.subjectLabel,
      fontSizePt: params.fontSizePt,
      optionFontSizePt: params.optionFontSizePt,
      autoFit: params.autoFit,
      includePassages: params.includePassages,
      includeAnswerKeySlide: params.includeAnswerKeySlide,
      bulkConfig: params.bulkConfig,
      onProgress: params.onProgress,
    });
  }

  // 2) Editable PptxGenJS generator when no custom .pptx template is uploaded yet
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_16x9';
  pptx.author = 'Alexandria Studio';
  pptx.title = params.deckName;

  const basePlacement: TextBoxPlacementMode = params.placementMode ?? 'right-half';
  const baseOptLayout: OptionLayoutMode = params.optionLayout ?? 'stacked';

  const effectiveBulk: BulkGenerationConfig = {
    ...DEFAULT_BULK_CONFIG,
    ...(params.bulkConfig ?? {}),
    includeAnswerSlides:
      params.bulkConfig?.includeAnswerSlides ??
      Boolean(params.includeAnswerKeySlide),
  };

  const deckPlan = buildSlideDeckPlan({
    questions: params.questions,
    subjectLabel: params.subjectLabel,
    bulkConfig: effectiveBulk,
    questionPrefix: params.customStyle?.questionPrefix,
  });

  const totalCount = Math.max(1, deckPlan.length);

  const addSpecTextBox = (
    slide: PptxGenJS.Slide,
    lines: SlideLineSpec[],
    targetBox: { xPct: number; yPct: number; wPct: number; hPct: number },
    slideStyle: SlideCustomStyle,
    defaultTextHex: string,
    mutedHex: string,
    allowExpand = true,
  ) => {
    const baseQuestionPt =
      slideStyle.questionFontSizePt ?? params.fontSizePt ?? DEFAULT_QUESTION_FONT_PT;
    const baseOptionPt =
      slideStyle.optionFontSizePt ??
      params.optionFontSizePt ??
      DEFAULT_OPTION_FONT_PT;
    const baseLineSpacingPct =
      slideStyle.lineSpacingPct ?? DEFAULT_LINE_SPACING_PCT;
    const baseParagraphSpacingPt =
      slideStyle.paragraphSpacingPt ?? DEFAULT_PARAGRAPH_SPACING_PT;
    const marginLeftPt = slideStyle.marginLeftPt ?? 8;
    const marginRightPt = slideStyle.marginRightPt ?? 8;
    const marginTopPt = slideStyle.marginTopPt ?? 6;
    const marginBottomPt = slideStyle.marginBottomPt ?? 6;
    const valign = slideStyle.verticalAlign ?? 'top';
    const fontFace = slideStyle.fontFamily || DEFAULT_FONT_FAMILY;
    const textHex = (slideStyle.textColorHex ?? defaultTextHex)
      .replace('#', '')
      .toUpperCase();
    const optTextHex = (
      slideStyle.optionColorHex ??
      slideStyle.textColorHex ??
      defaultTextHex
    )
      .replace('#', '')
      .toUpperCase();

    const fit = computeIntelligentTextFit({
      lines,
      baseQuestionPt,
      baseOptionPt,
      baseLineSpacingPct,
      baseParagraphSpacingPt,
      baseOptionSpacingPt: slideStyle.optionSpacingPt,
      marginLeftPt,
      marginRightPt,
      marginTopPt,
      marginBottomPt,
      box: targetBox,
      autoFit: params.autoFit,
      allowBoxExpansion: allowExpand,
      boldStem: slideStyle.boldStem,
      boldOptions: slideStyle.boldOptions,
    });

    const textItems: PptxGenJS.TextProps[] = [];
    lines.forEach((spec, idx) => {
      const isOpt = spec.kind === 'option' || spec.kind === 'body';
      const isMeta =
        spec.kind === 'passage' ||
        spec.kind === 'diagram' ||
        spec.kind === 'table';
      const pt =
        spec.kind === 'title'
          ? Math.min(36, fit.fittedQuestionPt + 4)
          : spec.kind === 'heading'
            ? Math.max(12, Math.round(fit.fittedQuestionPt * 0.78))
            : isOpt
              ? fit.fittedOptionPt
              : isMeta
                ? Math.max(12, Math.round(fit.fittedOptionPt * 0.88))
                : fit.fittedQuestionPt;
      const color =
        spec.kind === 'option'
          ? optTextHex
          : spec.kind === 'passage' || spec.kind === 'diagram'
            ? mutedHex
            : textHex;
      const bold =
        spec.kind === 'title' || spec.kind === 'heading'
          ? true
          : spec.kind === 'stem'
            ? slideStyle.boldStem
            : spec.kind === 'option'
              ? slideStyle.boldOptions
              : undefined;
      const italic =
        spec.kind === 'stem'
          ? slideStyle.italicStem
          : spec.kind === 'option'
            ? slideStyle.italicOptions
            : spec.kind === 'passage' || spec.kind === 'diagram'
              ? true
              : undefined;

      const paraAfter =
        idx < lines.length - 1
          ? spec.kind === 'option' && slideStyle.optionSpacingPt !== undefined
            ? slideStyle.optionSpacingPt
            : fit.fittedParagraphSpacingPt
          : 0;

      const lineAlign =
        slideStyle.align === 'justify' &&
        spec.kind !== 'stem' &&
        spec.kind !== 'passage' &&
        spec.kind !== 'body'
          ? 'left'
          : slideStyle.align ?? 'left';

      const runs = toPptxTextRuns(spec.text, {
        fontSize: pt,
        color,
        fontFace,
        bold,
        italic,
        align: lineAlign,
        paraSpaceAfter: paraAfter,
      });
      if (runs.length > 0 && idx < lines.length - 1) {
        runs[runs.length - 1].options = {
          ...runs[runs.length - 1].options,
          breakLine: true,
        };
      }
      textItems.push(...runs);
    });

    slide.addText(textItems, {
      x: (fit.fittedBox.xPct / 100) * 10,
      y: (fit.fittedBox.yPct / 100) * 5.625,
      w: (fit.fittedBox.wPct / 100) * 10,
      h: (fit.fittedBox.hPct / 100) * 5.625,
      valign,
      align: slideStyle.align ?? 'left',
      lineSpacingMultiple: fit.fittedLineSpacingPct / 100,
      margin: [marginTopPt, marginRightPt, marginBottomPt, marginLeftPt],
    });
  };

  deckPlan.forEach((planItem, idx) => {
    const resolved = resolveEffectiveSlideConfig({
      slideIndex: planItem.slideIndex,
      questions: planItem.questions,
      basePlacementMode: basePlacement,
      baseOptionLayout: baseOptLayout,
      baseCustomStyle: params.customStyle,
      slideOverrides: params.slideOverrides,
      questionOverrides: params.questionOverrides,
    });
    const slideStyle = resolved.customStyle;
    const placement = resolved.placementMode;
    const isRightHalf = placement === 'right-half';
    const isLeftHalf = placement === 'left-half';
    const bgHex =
      isRightHalf || isLeftHalf ? '000000' : params.darkTheme ? '10131F' : 'FFFFFF';
    const defaultTextHex =
      isRightHalf || isLeftHalf || params.darkTheme ? 'FFFFFF' : '1B1C1D';
    const mutedHex =
      params.darkTheme || isRightHalf || isLeftHalf ? 'C6C5D5' : '434653';
    const accentHex =
      params.darkTheme || isRightHalf || isLeftHalf ? '818CF8' : '094CB2';

    const slide = pptx.addSlide();
    slide.background = { color: bgHex };

    // Top accent bar on non-blackboard slides
    if (!isRightHalf && !isLeftHalf) {
      slide.addShape(pptx.ShapeType.rect, {
        x: 0,
        y: 0,
        w: 10,
        h: 0.08,
        fill: { color: accentHex },
      });
    }

    if (planItem.kind === 'section') {
      const sectionLines: SlideLineSpec[] = [
        { text: planItem.title, kind: 'title' },
        ...(planItem.subtitle
          ? [{ text: planItem.subtitle, kind: 'body' as const }]
          : []),
      ];
      addSpecTextBox(
        slide,
        sectionLines,
        { xPct: 10, yPct: 30, wPct: 80, hPct: 40 },
        slideStyle,
        defaultTextHex,
        mutedHex,
        false,
      );
    } else if (planItem.kind === 'answer' || planItem.kind === 'explanation') {
      const auxLines: SlideLineSpec[] = [
        { text: planItem.title, kind: 'title' },
        ...(planItem.lines ?? []).map((line) => ({
          text: line,
          kind: 'body' as const,
        })),
      ];
      addSpecTextBox(
        slide,
        auxLines,
        { xPct: 6, yPct: 10, wPct: 88, hPct: 80 },
        slideStyle,
        defaultTextHex,
        mutedHex,
        true,
      );
    } else {
      const { combined } = buildQuestionSlideLines({
        questions: planItem.questions,
        optionLayout: resolved.optionLayout,
        includePassages: params.includePassages,
        customStyle: slideStyle,
      });
      const baseBox = slideStyle.customBox
        ? { ...slideStyle.customBox }
        : getPresetPlacementBox(placement);
      addSpecTextBox(
        slide,
        combined,
        baseBox,
        slideStyle,
        defaultTextHex,
        mutedHex,
        !slideStyle.customBox,
      );
    }

    if (effectiveBulk.customSlideNumbering && planItem.displaySlideNumber) {
      slide.addText(planItem.displaySlideNumber, {
        x: 8.1,
        y: 5.18,
        w: 1.6,
        h: 0.3,
        fontSize: 11,
        align: 'right',
        color: mutedHex,
        fontFace: slideStyle.fontFamily || DEFAULT_FONT_FAMILY,
      });
    }

    params.onProgress?.(idx + 1, totalCount);
  });

  return (await pptx.write({ outputType: 'blob' })) as Blob;
}

export async function exportToPptx(params: {
  deckName: string;
  templateName: string;
  template?: PptxTemplate;
  slideLayoutIndex: number;
  targetTextBoxIndex?: number;
  placeholderMapping?: SlidePlaceholderMapping;
  placementMode?: TextBoxPlacementMode;
  optionLayout?: OptionLayoutMode;
  customStyle?: SlideCustomStyle;
  slideOverrides?: Record<number, SlideOverridePatch>;
  questionOverrides?: Record<number, SlideOverridePatch>;
  subjectLabel: string;
  questions: ExtractedQuestion[];
  fontSizePt: number;
  optionFontSizePt?: number;
  autoFit: boolean;
  includePassages: boolean;
  includeAnswerKeySlide?: boolean;
  bulkConfig?: BulkGenerationConfig;
  darkTheme: boolean;
  onProgress?: (current: number, total: number) => void;
}): Promise<Blob> {
  const outBlob = await buildPptxBlob(params);
  const safeName = params.deckName.endsWith('.pptx')
    ? params.deckName
    : `${params.deckName}.pptx`;
  triggerDownload(outBlob, safeName);
  return outBlob;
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
          ...toDocxTextRuns(stem, { size: 24 }),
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
            ...toDocxTextRuns(opt || '[Empty]', { size: 22 }),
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
            ...toDocxTextRuns(q.optionE, { size: 22 }),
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
            ...toDocxTextRuns(q.explanation, { italics: true, size: 20 }),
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
  filename?: string;
}): Promise<Blob> {
  const blob = await buildDocxBlob(params);
  const name = params.filename
    ? params.filename.endsWith('.docx')
      ? params.filename
      : `${params.filename}.docx`
    : sanitizeFilename(params.title, 'docx');
  triggerDownload(blob, name);
  return blob;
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
}): Blob {
  const blob = buildTxtBlob(params);
  const name = params.filename ?? sanitizeFilename(params.title, 'txt');
  triggerDownload(blob, name);
  return blob;
}

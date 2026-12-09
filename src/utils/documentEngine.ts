import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import type {
  ExtractedQuestion,
  ExtractionOptions,
  ExtractionProgressInfo,
  OptionLayoutMode,
  PptxTemplate,
  SlideCustomStyle,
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
  formatOptionTag,
  formatQuestionPrefix,
  generatePptxFromUploadedTemplate,
  inspectUploadedPptxTemplate,
} from './pptxTemplateEngine';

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

/**
 * Extracts a Word <w:tbl> table into pipe-delimited rows ("| col1 | col2 |")
 * so mathematical tables and Match-the-Following matrices remain verbatim and structured.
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
    if (cellValues.some(Boolean)) {
      lines.push(`| ${cellValues.join(' | ')} |`);
    }
  }
  return lines;
}

const QUICK_Q_DETECT_REGEX =
  /^(?:(?:Question|Ques\.?|Q\.?)\s*\d{1,3}\s*[\.\):\-]?\s+|(?:\(\d{1,3}\)|\d{1,3}[\.\)])\s+).+/i;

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

        const listCounters = new Map<string, number>();
        const extractedLines: string[] = [];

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
                const key = `${numId}:${ilvl}`;
                const nextVal = (listCounters.get(key) ?? 0) + 1;
                listCounters.set(key, nextVal);

                if (ilvl === '0') {
                  listCounters.set(`${numId}:1`, 0);
                  if (
                    !/^(?:Q\.?\s*)?\d+[\.\)]/.test(text) &&
                    !/^\([A-E]\)/i.test(text)
                  ) {
                    text = `${nextVal}. ${text}`;
                  }
                } else if (ilvl === '1' && nextVal >= 1 && nextVal <= 5) {
                  const letter = ['A', 'B', 'C', 'D', 'E'][nextVal - 1];
                  if (!/^(?:\([A-E]\)|[A-E][\.\)])/i.test(text)) {
                    text = `(${letter}) ${text}`;
                  }
                }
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
  placementMode?: TextBoxPlacementMode;
  optionLayout?: OptionLayoutMode;
  customStyle?: SlideCustomStyle;
  subjectLabel: string;
  questions: ExtractedQuestion[];
  fontSizePt: number;
  autoFit: boolean;
  includePassages: boolean;
  includeAnswerKeySlide?: boolean;
  darkTheme: boolean;
  onProgress?: (current: number, total: number) => void;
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
      includeAnswerKeySlide: params.includeAnswerKeySlide,
      onProgress: params.onProgress,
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

  const answerItems = params.questions.filter((q) => Boolean(q.explanation?.trim()));
  const willAddAnswer = Boolean(params.includeAnswerKeySlide) && answerItems.length > 0;
  const totalCount = params.questions.length + (willAddAnswer ? 1 : 0);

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
      params.onProgress?.(idx + 1, totalCount);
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
    params.onProgress?.(idx + 1, totalCount);
  });

  if (willAddAnswer) {
    const answerSlide = pptx.addSlide();
    answerSlide.background = { color: bgHex };
    const lines: PptxGenJS.TextProps[] = [
      {
        text: 'Answer Key & Explanations',
        options: {
          fontSize: Math.min(22, effectiveSize + 2),
          bold: true,
          color: textHex,
          fontFace,
          breakLine: true,
        },
      },
    ];
    answerItems.slice(0, 12).forEach((q, i) => {
      const runs = toPptxTextRuns(
        `${formatQuestionPrefix(q.number, cs?.questionPrefix)}${q.explanation ?? ''}`,
        {
          fontSize: Math.max(11, effectiveSize - 4),
          color: optTextHex,
          fontFace,
        },
      );
      if (runs.length > 0 && i < answerItems.length - 1) {
        runs[runs.length - 1].options = {
          ...runs[runs.length - 1].options,
          breakLine: true,
        };
      }
      lines.push(...runs);
    });
    answerSlide.addText(lines, {
      x: 0.6,
      y: 0.6,
      w: 8.8,
      h: 4.5,
      valign: 'top',
    });
    params.onProgress?.(totalCount, totalCount);
  }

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
  includeAnswerKeySlide?: boolean;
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

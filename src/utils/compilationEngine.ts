import JSZip from 'jszip';
import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Header,
  HeadingLevel,
  ImageRun,
  Packer,
  PageBreak,
  PageNumber,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import type {
  CompilationHeaderFooterConfig,
  CompilationNumberingMode,
  CompilationOptionLayout,
  CompilationTitlePageConfig,
  ExtractedQuestion,
  QuestionSet,
} from '../types';
import { splitScriptSegments } from './mathText';

export interface CompiledQuestionItem {
  compositeKey: string;
  setId: string;
  setName: string;
  sourceFileName: string;
  subject: string;
  topic: string;
  year: string;
  sectionHeading: string;
  originalNumber: number;
  compiledNumber: number;
  displayNumberLabel: string;
  question: ExtractedQuestion;
}

export interface CompiledSectionGroup {
  setId: string;
  setName: string;
  sourceFileName: string;
  sectionHeading: string;
  subject: string;
  topic: string;
  year: string;
  items: CompiledQuestionItem[];
}

export interface DuplicateMatchPair {
  id: string;
  kind: 'exact' | 'similar';
  similarityPct: number;
  reason: string;
  leftKey: string;
  rightKey: string;
  left: CompiledQuestionItem;
  right: CompiledQuestionItem;
}

export interface DuplicateDetectionReport {
  exactMatches: DuplicateMatchPair[];
  similarMatches: DuplicateMatchPair[];
  exactKeySet: Set<string>;
  similarKeySet: Set<string>;
}

export interface CompilationExportConfig {
  title: string;
  includeSectionHeadings: boolean;
  pageBreaksBetweenSets: boolean;
  includeSourceReferences: boolean;
  numberingMode: CompilationNumberingMode;
  customStartNumber: number;
  customNumberPrefix: string;
  optionFormat: 'ABCD' | 'AE';
  optionLayout: CompilationOptionLayout;
  paragraphSpacingPt: number;
  removeHindi: boolean;
  includeExplanations: boolean;
  includePassages: boolean;
  titlePage: CompilationTitlePageConfig;
  headerFooter: CompilationHeaderFooterConfig;
}

export function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

export function inferSetSubject(set: QuestionSet): string {
  const raw = (set.subject || '').trim();
  const known = [
    'Physics',
    'Chemistry',
    'Mathematics',
    'Biology',
    'General Science',
    'Reasoning',
    'English',
    'Economics',
    'History',
    'Geography',
    'Computer Science',
  ];
  const combined = `${raw} ${set.name} ${set.sourceFileName}`;
  for (const subj of known) {
    if (new RegExp(`\\b${subj}\\b`, 'i').test(combined)) return subj;
  }
  if (/\bmath(s)?\b|calculus|algebra|probability|geometry|trigonometry/i.test(combined)) {
    return 'Mathematics';
  }
  if (/\bchem\b|thermo|organic|inorganic/i.test(combined)) {
    return 'Chemistry';
  }
  if (/\bphys\b|kinematics|mechanics|optics|electro/i.test(combined)) {
    return 'Physics';
  }
  if (raw.includes('·')) return raw.split('·')[0].trim() || 'General';
  if (raw.includes('—')) return raw.split('—')[0].trim() || 'General';
  return raw || 'General';
}

export function inferSetTopic(set: QuestionSet): string {
  if (set.topic && set.topic.trim()) return set.topic.trim();
  const raw = (set.subject || '').trim();
  if (raw.includes('·')) {
    const after = raw.split('·').slice(1).join('·').trim();
    if (after && !/^extracted set$/i.test(after)) return after;
  }
  if (set.name.includes('—')) {
    const after = set.name
      .split('—')
      .slice(1)
      .join('—')
      .replace(/\(\d+\s*Qs?\)$/i, '')
      .trim();
    if (after) return after;
  }
  return 'General Topics';
}

export function inferSetYear(set: QuestionSet): string {
  if (set.year && /^\d{4}$/.test(set.year.trim())) return set.year.trim();
  const sources = [
    set.sourceFileName,
    set.name,
    set.subject,
    set.createdAt,
    set.createdAtIso ?? '',
  ];
  for (const text of sources) {
    const m = text.match(/\b(19\d{2}|20\d{2})\b/);
    if (m) return m[1];
  }
  return 'Undated';
}

export function stripHindiText(text: string): string {
  return text.replace(/[\u0900-\u097F]+/g, ' ').replace(/\s{2,}/g, ' ').trim();
}

export function formatCompiledNumberLabel(
  num: number,
  prefix: string,
): string {
  const cleanPrefix = prefix.trim();
  if (!cleanPrefix) return `${num}.`;
  if (cleanPrefix.endsWith('.') || cleanPrefix.endsWith('-') || cleanPrefix.endsWith('#')) {
    return `${cleanPrefix}${num}`;
  }
  return `${cleanPrefix} ${num}.`;
}

export function getQuestionCompositeKey(
  setId: string,
  q: ExtractedQuestion,
  idxInSet: number,
): string {
  return `${setId}::${q.id || `q-${idxInSet}`}`;
}

function normalizeForExact(text: string): string {
  return text
    .toLowerCase()
    .replace(/[\u0900-\u097F]+/g, ' ')
    .replace(/[^a-z0-9²³⁴⁵⁶⁷⁸⁹⁰₀-₉π√∫α-ω]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function tokenizeWords(text: string): Set<string> {
  const stop = new Set([
    'the',
    'of',
    'a',
    'an',
    'is',
    'are',
    'in',
    'to',
    'for',
    'on',
    'at',
    'by',
    'with',
    'from',
    'that',
    'this',
    'be',
    'as',
    'it',
    'its',
    'if',
    'then',
    'what',
    'find',
    'which',
    'and',
    'or',
  ]);
  const tokens = normalizeForExact(text)
    .split(' ')
    .filter((w) => w.length >= 2 && !stop.has(w));
  return new Set(tokens);
}

function buildTrigrams(text: string): Set<string> {
  const s = normalizeForExact(text);
  const out = new Set<string>();
  if (s.length < 3) {
    if (s) out.add(s);
    return out;
  }
  for (let i = 0; i <= s.length - 3; i += 1) {
    out.add(s.slice(i, i + 3));
  }
  return out;
}

function jaccardSimilarity(a: Set<string>, b: Set<string>): number {
  if (a.size === 0 || b.size === 0) return 0;
  let inter = 0;
  for (const x of a) {
    if (b.has(x)) inter += 1;
  }
  const union = a.size + b.size - inter;
  return union === 0 ? 0 : inter / union;
}

function diceSimilarity(a: Set<string>, b: Set<string>): number {
  if (a.size === 0 || b.size === 0) return 0;
  let inter = 0;
  for (const x of a) {
    if (b.has(x)) inter += 1;
  }
  return (2 * inter) / (a.size + b.size);
}

/**
 * Detects EXACT duplicate questions separately from SIMILAR questions across all selected sets.
 */
export function detectDuplicatesAndSimilarities(
  items: CompiledQuestionItem[],
): DuplicateDetectionReport {
  const exactMatches: DuplicateMatchPair[] = [];
  const similarMatches: DuplicateMatchPair[] = [];
  const exactKeySet = new Set<string>();
  const similarKeySet = new Set<string>();

  const prepared = items.map((item) => {
    const normStem = normalizeForExact(item.question.stem);
    const normOpts = item.question.options.map(normalizeForExact).join('|');
    const tokens = tokenizeWords(item.question.stem);
    const trigrams = buildTrigrams(item.question.stem);
    return { item, normStem, normOpts, tokens, trigrams };
  });

  for (let i = 0; i < prepared.length; i += 1) {
    const a = prepared[i];
    if (!a.normStem) continue;
    for (let j = i + 1; j < prepared.length; j += 1) {
      const b = prepared[j];
      if (!b.normStem) continue;

      const sameStem = a.normStem === b.normStem;
      const sameOpts = a.normOpts === b.normOpts && a.normOpts.replace(/\|/g, '').length > 0;

      if (sameStem) {
        exactKeySet.add(a.item.compositeKey);
        exactKeySet.add(b.item.compositeKey);
        exactMatches.push({
          id: `exact::${a.item.compositeKey}::${b.item.compositeKey}`,
          kind: 'exact',
          similarityPct: 100,
          reason: sameOpts
            ? 'Exact match on question stem and all options'
            : 'Exact match on question stem (options differ slightly)',
          leftKey: a.item.compositeKey,
          rightKey: b.item.compositeKey,
          left: a.item,
          right: b.item,
        });
        continue;
      }

      // Compute similarity only for non-exact pairs
      const tokSim = jaccardSimilarity(a.tokens, b.tokens);
      const triSim = diceSimilarity(a.trigrams, b.trigrams);
      const combined = tokSim * 0.58 + triSim * 0.42;

      if (combined >= 0.48) {
        const pct = Math.min(99, Math.max(48, Math.round(combined * 100)));
        similarKeySet.add(a.item.compositeKey);
        similarKeySet.add(b.item.compositeKey);
        similarMatches.push({
          id: `sim::${a.item.compositeKey}::${b.item.compositeKey}`,
          kind: 'similar',
          similarityPct: pct,
          reason:
            sameOpts
              ? `${pct}% wording overlap with identical answer choices`
              : `${pct}% lexical & structural similarity`,
          leftKey: a.item.compositeKey,
          rightKey: b.item.compositeKey,
          left: a.item,
          right: b.item,
        });
      }
    }
  }

  similarMatches.sort((x, y) => y.similarityPct - x.similarityPct);
  return { exactMatches, similarMatches, exactKeySet, similarKeySet };
}

export function mergeQuestionFields(
  primary: ExtractedQuestion,
  secondary: ExtractedQuestion,
): ExtractedQuestion {
  const mergedOptions: [string, string, string, string] = [
    primary.options[0]?.trim() || secondary.options[0] || '',
    primary.options[1]?.trim() || secondary.options[1] || '',
    primary.options[2]?.trim() || secondary.options[2] || '',
    primary.options[3]?.trim() || secondary.options[3] || '',
  ];
  const mergedLabel =
    primary.sourceQuestionLabel && secondary.sourceQuestionLabel
      ? `${primary.sourceQuestionLabel} + ${secondary.sourceQuestionLabel}`
      : primary.sourceQuestionLabel ?? secondary.sourceQuestionLabel;

  return {
    ...primary,
    stem:
      primary.stem.trim().length >= secondary.stem.trim().length
        ? primary.stem
        : secondary.stem,
    options: mergedOptions,
    optionE: primary.optionE || secondary.optionE,
    explanation:
      (primary.explanation?.length ?? 0) >= (secondary.explanation?.length ?? 0)
        ? primary.explanation
        : secondary.explanation,
    passageId: primary.passageId || secondary.passageId,
    passageTitle: primary.passageTitle || secondary.passageTitle,
    passageText: primary.passageText || secondary.passageText,
    tableData: primary.tableData ?? secondary.tableData,
    diagramNote: primary.diagramNote || secondary.diagramNote,
    diagramImageDataUrl:
      primary.diagramImageDataUrl || secondary.diagramImageDataUrl,
    hasDiagram: Boolean(primary.hasDiagram || secondary.hasDiagram),
    marks: primary.marks || secondary.marks,
    confidence: Math.max(primary.confidence, secondary.confidence),
    sourceQuestionLabel: mergedLabel,
  };
}

export function buildCompiledSections(params: {
  activeSets: QuestionSet[];
  deselectedKeys: Set<string>;
  customSectionHeadings: Record<string, string>;
  mergedQuestionOverrides: Record<string, ExtractedQuestion>;
  numberingMode: CompilationNumberingMode;
  customStartNumber: number;
  customNumberPrefix: string;
  removeHindi: boolean;
}): {
  allCandidateItems: CompiledQuestionItem[];
  sections: CompiledSectionGroup[];
  selectedItems: CompiledQuestionItem[];
} {
  const startNum = Math.max(1, Math.floor(params.customStartNumber || 1));
  const allCandidateItems: CompiledQuestionItem[] = [];
  const sections: CompiledSectionGroup[] = [];
  const selectedItems: CompiledQuestionItem[] = [];
  let globalRunningNum = startNum;

  for (const set of params.activeSets) {
    const subject = inferSetSubject(set);
    const topic = inferSetTopic(set);
    const year = inferSetYear(set);
    const sectionHeading =
      params.customSectionHeadings[set.id]?.trim() ||
      `${subject} — ${topic} (${set.sourceFileName})`;

    const sectionItems: CompiledQuestionItem[] = [];
    let perSetRunningNum = startNum;

    set.questions.forEach((rawQ, idxInSet) => {
      const compositeKey = getQuestionCompositeKey(set.id, rawQ, idxInSet);
      const overridden = params.mergedQuestionOverrides[compositeKey] ?? rawQ;
      const cleanedQuestion: ExtractedQuestion = params.removeHindi
        ? {
            ...overridden,
            stem: stripHindiText(overridden.stem),
            options: [
              stripHindiText(overridden.options[0] || ''),
              stripHindiText(overridden.options[1] || ''),
              stripHindiText(overridden.options[2] || ''),
              stripHindiText(overridden.options[3] || ''),
            ],
            optionE: overridden.optionE
              ? stripHindiText(overridden.optionE)
              : undefined,
            passageText: overridden.passageText
              ? stripHindiText(overridden.passageText)
              : undefined,
            explanation: overridden.explanation
              ? stripHindiText(overridden.explanation)
              : undefined,
            sourceFileName: overridden.sourceFileName || set.sourceFileName,
          }
        : {
            ...overridden,
            sourceFileName: overridden.sourceFileName || set.sourceFileName,
          };

      const isSelected = !params.deselectedKeys.has(compositeKey);
      const originalNumber = overridden.number;

      let compiledNumber = originalNumber;
      if (isSelected) {
        if (params.numberingMode === 'sequential') {
          compiledNumber = globalRunningNum;
          globalRunningNum += 1;
        } else if (params.numberingMode === 'per-set') {
          compiledNumber = perSetRunningNum;
          perSetRunningNum += 1;
        }
      }

      const item: CompiledQuestionItem = {
        compositeKey,
        setId: set.id,
        setName: set.name,
        sourceFileName: set.sourceFileName,
        subject,
        topic,
        year,
        sectionHeading,
        originalNumber,
        compiledNumber,
        displayNumberLabel: formatCompiledNumberLabel(
          compiledNumber,
          params.customNumberPrefix,
        ),
        question: cleanedQuestion,
      };

      allCandidateItems.push(item);
      if (isSelected) {
        sectionItems.push(item);
        selectedItems.push(item);
      }
    });

    if (sectionItems.length > 0) {
      sections.push({
        setId: set.id,
        setName: set.name,
        sourceFileName: set.sourceFileName,
        sectionHeading,
        subject,
        topic,
        year,
        items: sectionItems,
      });
    }
  }

  return { allCandidateItems, sections, selectedItems };
}

/* ============================================================================
 * 1. DOCX EXPORTER (Title page, Header/Footer, Sections, Page Breaks, Tables, Images, Math, Options, Spacing)
 * ========================================================================== */

function toDocxMathRuns(
  text: string,
  opts: { bold?: boolean; italics?: boolean; size?: number; color?: string },
): TextRun[] {
  return splitScriptSegments(text).map(
    (seg) =>
      new TextRun({
        text: seg.text,
        bold: opts.bold,
        italics: opts.italics,
        size: opts.size,
        color: opts.color,
        superScript: seg.mode === 'sup' ? true : undefined,
        subScript: seg.mode === 'sub' ? true : undefined,
      }),
  );
}

function dataUrlToUint8Array(dataUrl: string): {
  bytes: Uint8Array;
  type: 'png' | 'jpg';
} | null {
  try {
    const match = dataUrl.match(/^data:image\/(png|jpeg|jpg);base64,(.+)$/i);
    if (!match) return null;
    const binary = atob(match[2]);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i += 1) {
      bytes[i] = binary.charCodeAt(i);
    }
    return {
      bytes,
      type: match[1].toLowerCase() === 'png' ? 'png' : 'jpg',
    };
  } catch {
    return null;
  }
}

export async function buildCompiledDocxBlob(
  sections: CompiledSectionGroup[],
  config: CompilationExportConfig,
): Promise<Blob> {
  const totalQuestions = sections.reduce((sum, s) => sum + s.items.length, 0);
  const paraAfterTwips = Math.max(40, Math.round(config.paragraphSpacingPt * 20));
  const children: Array<Paragraph | Table> = [];

  // Optional Title Page
  if (config.titlePage.enabled) {
    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: (config.titlePage.institution || 'ALEXANDRIA STUDIO').toUpperCase(),
            bold: true,
            size: 22,
            color: '3366CC',
          }),
        ],
        alignment: AlignmentType.CENTER,
        spacing: { before: 1600, after: 280 },
      }),
      new Paragraph({
        children: [
          new TextRun({
            text: config.title,
            bold: true,
            size: 52,
            color: '1B1C1D',
          }),
        ],
        alignment: AlignmentType.CENTER,
        spacing: { after: 240 },
      }),
    );

    const tpSubtitle = (config.titlePage.subtitle ?? '').trim();
    const tpDateLabel = (config.titlePage.dateLabel ?? '').trim();
    const tpInstructions = (config.titlePage.instructions ?? '').trim();

    if (tpSubtitle) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: tpSubtitle,
              italics: true,
              size: 28,
              color: '434653',
            }),
          ],
          alignment: AlignmentType.CENTER,
          spacing: { after: 360 },
        }),
      );
    }

    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: `${sections.length} Question Set${sections.length === 1 ? '' : 's'} · ${totalQuestions} Questions${tpDateLabel ? ` · ${tpDateLabel}` : ''}`,
            size: 22,
            color: '5A5F63',
          }),
        ],
        alignment: AlignmentType.CENTER,
        spacing: { after: 480 },
      }),
    );

    if (tpInstructions) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: 'Instructions: ',
              bold: true,
              size: 22,
            }),
            ...toDocxMathRuns(tpInstructions, { size: 22 }),
          ],
          spacing: { before: 200, after: 240 },
          shading: { type: ShadingType.CLEAR, fill: 'F5F3F4' },
        }),
      );
    }

    // Source Papers manifest on title page
    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: 'Included Source Papers:',
            bold: true,
            size: 22,
            color: '1B1C1D',
          }),
        ],
        spacing: { before: 320, after: 120 },
      }),
    );
    sections.forEach((sec, idx) => {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: `${idx + 1}. ${sec.sectionHeading} — ${sec.sourceFileName} (${sec.items.length} Qs)`,
              size: 20,
              color: '434653',
            }),
          ],
          spacing: { after: 60 },
        }),
      );
    });

    children.push(new Paragraph({ children: [new PageBreak()] }));
  } else {
    // Standard compact title block
    children.push(
      new Paragraph({
        text: config.title,
        heading: HeadingLevel.HEADING_1,
        spacing: { after: 120 },
      }),
      new Paragraph({
        children: [
          new TextRun({
            text: `Compiled by Alexandria Studio · ${sections.length} Source Set${sections.length === 1 ? '' : 's'} · ${totalQuestions} Questions`,
            italics: true,
            size: 20,
            color: '5A5F63',
          }),
        ],
        spacing: { after: 260 },
      }),
    );
  }

  const letters = ['A', 'B', 'C', 'D'] as const;

  sections.forEach((sec, secIdx) => {
    const needsPageBreak = config.pageBreaksBetweenSets && secIdx > 0;

    if (config.includeSectionHeadings) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: sec.sectionHeading,
              bold: true,
              size: 30,
              color: '094CB2',
            }),
          ],
          heading: HeadingLevel.HEADING_2,
          pageBreakBefore: needsPageBreak,
          spacing: { before: needsPageBreak ? 0 : 280, after: 80 },
        }),
      );
      if (config.includeSourceReferences) {
        children.push(
          new Paragraph({
            children: [
              new TextRun({
                text: `Source File: ${sec.sourceFileName} · Subject: ${sec.subject} · Topic: ${sec.topic} · Year: ${sec.year}`,
                italics: true,
                size: 18,
                color: '737784',
              }),
            ],
            spacing: { after: 160 },
          }),
        );
      }
    } else if (needsPageBreak) {
      children.push(new Paragraph({ children: [new PageBreak()] }));
    }

    let lastPassageId: string | undefined;

    sec.items.forEach((item) => {
      const q = item.question;

      // Shared Passage
      if (
        config.includePassages &&
        q.passageText &&
        q.passageId !== lastPassageId
      ) {
        lastPassageId = q.passageId;
        children.push(
          new Paragraph({
            children: [
              new TextRun({
                text: `${q.passageTitle || 'Shared Passage'}: `,
                bold: true,
                size: 21,
                color: '094CB2',
              }),
              ...toDocxMathRuns(q.passageText, { italics: true, size: 21 }),
            ],
            shading: { type: ShadingType.CLEAR, fill: 'F0F4FF' },
            spacing: { before: 140, after: paraAfterTwips },
          }),
        );
      }

      // Optional per-question source reference
      if (config.includeSourceReferences) {
        children.push(
          new Paragraph({
            children: [
              new TextRun({
                text: `[Source: ${item.sourceFileName} · Original Q.${String(item.originalNumber).padStart(2, '0')}${q.marks ? ` · ${q.marks}` : ''}]`,
                size: 17,
                color: '737784',
              }),
            ],
            spacing: { before: Math.max(120, paraAfterTwips), after: 40 },
          }),
        );
      }

      // Question Stem
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: `${item.displayNumberLabel} `,
              bold: true,
              size: 24,
            }),
            ...toDocxMathRuns(q.stem, { size: 24 }),
          ],
          spacing: {
            before: config.includeSourceReferences ? 20 : Math.max(140, paraAfterTwips),
            after: Math.max(80, Math.round(paraAfterTwips * 0.7)),
          },
        }),
      );

      // Embedded Image if present
      if (q.diagramImageDataUrl) {
        const img = dataUrlToUint8Array(q.diagramImageDataUrl);
        if (img) {
          children.push(
            new Paragraph({
              children: [
                new ImageRun({
                  data: img.bytes,
                  type: img.type,
                  transformation: { width: 320, height: 190 },
                }),
              ],
              spacing: { after: 100 },
            }),
          );
        }
      } else if (q.hasDiagram || q.diagramNote) {
        children.push(
          new Paragraph({
            children: [
              new TextRun({
                text: `[Diagram Reference: ${q.diagramNote || 'Figure attached in source paper'}]`,
                italics: true,
                size: 20,
                color: '5A5F63',
              }),
            ],
            spacing: { after: 100 },
          }),
        );
      }

      // Embedded Table if present
      if (q.tableData && q.tableData.length > 0) {
        const rows = q.tableData.map(
          (row, rIdx) =>
            new TableRow({
              children: row.map(
                (cell) =>
                  new TableCell({
                    children: [
                      new Paragraph({
                        children: toDocxMathRuns(cell || '', {
                          bold: rIdx === 0,
                          size: 20,
                        }),
                        spacing: { before: 40, after: 40 },
                      }),
                    ],
                    shading:
                      rIdx === 0
                        ? { type: ShadingType.CLEAR, fill: 'EAECEF' }
                        : undefined,
                  }),
              ),
            }),
        );
        children.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows,
          }),
          new Paragraph({ spacing: { after: 80 } }),
        );
      }

      // Options Formatting (stacked vs two-column)
      const optList: Array<{ label: string; text: string }> = letters.map(
        (letter, oIdx) => ({
          label: `(${letter}) `,
          text: q.options[oIdx] || '[Missing]',
        }),
      );
      if (config.optionFormat === 'AE') {
        optList.push({
          label: '(E) ',
          text: q.optionE || 'None of the above',
        });
      }

      if (config.optionLayout === 'two-column') {
        const optRows: TableRow[] = [];
        for (let i = 0; i < optList.length; i += 2) {
          const leftOpt = optList[i];
          const rightOpt = optList[i + 1];
          const noBorder = {
            style: BorderStyle.NONE,
            size: 0,
            color: 'FFFFFF',
          };
          optRows.push(
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 50, type: WidthType.PERCENTAGE },
                  borders: {
                    top: noBorder,
                    bottom: noBorder,
                    left: noBorder,
                    right: noBorder,
                  },
                  children: [
                    new Paragraph({
                      children: [
                        new TextRun({ text: leftOpt.label, bold: true, size: 22 }),
                        ...toDocxMathRuns(leftOpt.text, { size: 22 }),
                      ],
                      spacing: { after: Math.max(40, Math.round(paraAfterTwips * 0.45)) },
                    }),
                  ],
                }),
                new TableCell({
                  width: { size: 50, type: WidthType.PERCENTAGE },
                  borders: {
                    top: noBorder,
                    bottom: noBorder,
                    left: noBorder,
                    right: noBorder,
                  },
                  children: rightOpt
                    ? [
                        new Paragraph({
                          children: [
                            new TextRun({
                              text: rightOpt.label,
                              bold: true,
                              size: 22,
                            }),
                            ...toDocxMathRuns(rightOpt.text, { size: 22 }),
                          ],
                          spacing: {
                            after: Math.max(40, Math.round(paraAfterTwips * 0.45)),
                          },
                        }),
                      ]
                    : [new Paragraph({ text: '' })],
                }),
              ],
            }),
          );
        }
        children.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: optRows,
          }),
        );
      } else {
        optList.forEach((opt) => {
          children.push(
            new Paragraph({
              children: [
                new TextRun({ text: `   ${opt.label}`, bold: true, size: 22 }),
                ...toDocxMathRuns(opt.text, { size: 22 }),
              ],
              spacing: { after: Math.max(40, Math.round(paraAfterTwips * 0.45)) },
            }),
          );
        });
      }

      if (config.includeExplanations && q.explanation) {
        children.push(
          new Paragraph({
            children: [
              new TextRun({
                text: 'Answer Explanation: ',
                bold: true,
                italics: true,
                size: 20,
                color: '094CB2',
              }),
              ...toDocxMathRuns(q.explanation, {
                italics: true,
                size: 20,
                color: '434653',
              }),
            ],
            spacing: { before: 60, after: paraAfterTwips },
          }),
        );
      } else {
        children.push(new Paragraph({ spacing: { after: Math.max(60, Math.round(paraAfterTwips * 0.6)) } }));
      }
    });
  });

  const headers = config.headerFooter.includeHeader
    ? {
        default: new Header({
          children: [
            new Paragraph({
              children: [
                new TextRun({
                  text: config.headerFooter.headerText || config.title,
                  size: 18,
                  color: '737784',
                }),
              ],
              alignment: AlignmentType.RIGHT,
            }),
          ],
        }),
      }
    : undefined;

  const footers =
    config.headerFooter.includeFooter || config.headerFooter.includePageNumbers
      ? {
          default: new Footer({
            children: [
              new Paragraph({
                children: [
                  ...(config.headerFooter.includeFooter &&
                  config.headerFooter.footerText
                    ? [
                        new TextRun({
                          text: `${config.headerFooter.footerText}${config.headerFooter.includePageNumbers ? '   ·   ' : ''}`,
                          size: 18,
                          color: '737784',
                        }),
                      ]
                    : []),
                  ...(config.headerFooter.includePageNumbers
                    ? [
                        new TextRun({ text: 'Page ', size: 18, color: '737784' }),
                        new TextRun({
                          children: [PageNumber.CURRENT],
                          size: 18,
                          color: '737784',
                        }),
                        new TextRun({ text: ' of ', size: 18, color: '737784' }),
                        new TextRun({
                          children: [PageNumber.TOTAL_PAGES],
                          size: 18,
                          color: '737784',
                        }),
                      ]
                    : []),
                ],
                alignment: AlignmentType.CENTER,
              }),
            ],
          }),
        }
      : undefined;

  const doc = new Document({
    sections: [
      {
        headers,
        footers,
        children,
      },
    ],
  });

  return Packer.toBlob(doc);
}

/* ============================================================================
 * 2. TXT EXPORTER (Preserves Math, Tables, Diagram Notes, Options, Spacing, Sections, Page Breaks)
 * ========================================================================== */

export function buildCompiledTxtBlob(
  sections: CompiledSectionGroup[],
  config: CompilationExportConfig,
): Blob {
  const totalQuestions = sections.reduce((sum, s) => sum + s.items.length, 0);
  const lines: string[] = [];

  if (config.headerFooter.includeHeader && config.headerFooter.headerText) {
    lines.push(`[HEADER: ${config.headerFooter.headerText}]`);
    lines.push('');
  }

  if (config.titlePage.enabled) {
    const tpInstitution = (config.titlePage.institution ?? '').trim();
    const tpSubtitle = (config.titlePage.subtitle ?? '').trim();
    const tpDateLabel = (config.titlePage.dateLabel ?? '').trim();
    const tpInstructions = (config.titlePage.instructions ?? '').trim();
    lines.push('='.repeat(72));
    if (tpInstitution) {
      lines.push(tpInstitution.toUpperCase());
    }
    lines.push(config.title);
    if (tpSubtitle) {
      lines.push(tpSubtitle);
    }
    lines.push(
      `${sections.length} Question Sets · ${totalQuestions} Questions${tpDateLabel ? ` · ${tpDateLabel}` : ''}`,
    );
    if (tpInstructions) {
      lines.push('');
      lines.push(`Instructions: ${tpInstructions}`);
    }
    lines.push('='.repeat(72));
    lines.push('\f');
  } else {
    lines.push(config.title);
    lines.push(
      `Compiled by Alexandria Studio · ${sections.length} Source Sets · ${totalQuestions} Questions`,
    );
    lines.push('='.repeat(72));
    lines.push('');
  }

  const letters = ['A', 'B', 'C', 'D'] as const;
  const extraBlankLines = config.paragraphSpacingPt >= 14 ? 2 : 1;

  sections.forEach((sec, secIdx) => {
    if (config.pageBreaksBetweenSets && secIdx > 0) {
      lines.push('\f--- PAGE BREAK ---');
      lines.push('');
    }
    if (config.includeSectionHeadings) {
      lines.push(`## ${sec.sectionHeading}`);
      if (config.includeSourceReferences) {
        lines.push(
          `   Source: ${sec.sourceFileName} | Subject: ${sec.subject} | Topic: ${sec.topic} | Year: ${sec.year}`,
        );
      }
      lines.push('-'.repeat(64));
      lines.push('');
    }

    let lastPassageId: string | undefined;

    sec.items.forEach((item) => {
      const q = item.question;
      if (
        config.includePassages &&
        q.passageText &&
        q.passageId !== lastPassageId
      ) {
        lastPassageId = q.passageId;
        lines.push(`[${q.passageTitle || 'Shared Passage'}]`);
        lines.push(q.passageText);
        lines.push('');
      }

      if (config.includeSourceReferences) {
        lines.push(
          `[Source: ${item.sourceFileName} · Original Q.${String(item.originalNumber).padStart(2, '0')}${q.marks ? ` · ${q.marks}` : ''}]`,
        );
      }

      lines.push(`${item.displayNumberLabel} ${q.stem}`);

      if (q.hasDiagram || q.diagramNote || q.diagramImageDataUrl) {
        lines.push(
          `   [Figure / Diagram: ${q.diagramNote || 'Embedded image in source paper'}]`,
        );
      }

      if (q.tableData && q.tableData.length > 0) {
        lines.push('   [Table]');
        q.tableData.forEach((row) => {
          lines.push(`   | ${row.join(' | ')} |`);
        });
      }

      const opts = letters.map((l, idx) => `(${l}) ${q.options[idx] || '[Missing]'}`);
      if (config.optionFormat === 'AE') {
        opts.push(`(E) ${q.optionE || 'None of the above'}`);
      }

      if (config.optionLayout === 'two-column') {
        for (let i = 0; i < opts.length; i += 2) {
          const right = opts[i + 1] ? `     ${opts[i + 1]}` : '';
          lines.push(`   ${opts[i].padEnd(32)}${right}`);
        }
      } else {
        opts.forEach((opt) => lines.push(`   ${opt}`));
      }

      if (config.includeExplanations && q.explanation) {
        lines.push(`   Explanation: ${q.explanation}`);
      }

      for (let b = 0; b < extraBlankLines; b += 1) {
        lines.push('');
      }
    });
  });

  if (config.headerFooter.includeFooter && config.headerFooter.footerText) {
    lines.push('-'.repeat(72));
    lines.push(`[FOOTER: ${config.headerFooter.footerText}]`);
  }

  return new Blob([lines.join('\n')], { type: 'text/plain;charset=utf-8' });
}

/* ============================================================================
 * 3. REAL OPENXML XLSX EXPORTER (Built natively via JSZip, 2 sheets, UTF-8 math)
 * ========================================================================== */

function xmlEscape(val: string): string {
  return val
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function colIndexToLetter(col: number): string {
  let letter = '';
  let n = col + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    n = Math.floor((n - 1) / 26);
  }
  return letter;
}

function buildWorksheetXml(
  rows: Array<Array<string | number>>,
  colWidths: number[],
): string {
  const colsXml = colWidths
    .map(
      (w, idx) =>
        `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`,
    )
    .join('');

  const sheetData = rows
    .map((row, rIdx) => {
      const styleId = rIdx === 0 ? 1 : 2;
      const cells = row
        .map((cellVal, cIdx) => {
          const ref = `${colIndexToLetter(cIdx)}${rIdx + 1}`;
          if (typeof cellVal === 'number' && Number.isFinite(cellVal)) {
            return `<c r="${ref}" s="${styleId}"><v>${cellVal}</v></c>`;
          }
          const str = String(cellVal ?? '');
          return `<c r="${ref}" t="inlineStr" s="${styleId}"><is><t xml:space="preserve">${xmlEscape(str)}</t></is></c>`;
        })
        .join('');
      return `<row r="${rIdx + 1}">${cells}</row>`;
    })
    .join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews>
    <sheetView workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <cols>${colsXml}</cols>
  <sheetData>${sheetData}</sheetData>
</worksheet>`;
}

export async function buildCompiledXlsxBlob(
  sections: CompiledSectionGroup[],
  config: CompilationExportConfig,
): Promise<Blob> {
  const zip = new JSZip();
  const questionRows: Array<Array<string | number>> = [
    [
      'Compiled #',
      'Original #',
      'Section Heading',
      'Subject',
      'Topic',
      'Year',
      'Source Filename',
      'Question Type',
      'Shared Passage',
      'Question Stem',
      'Option (A)',
      'Option (B)',
      'Option (C)',
      'Option (D)',
      ...(config.optionFormat === 'AE' ? ['Option (E)'] : []),
      'Table Data',
      'Diagram / Image',
      'Answer Explanation',
      'Marks',
      'OCR Confidence %',
    ],
  ];

  sections.forEach((sec) => {
    sec.items.forEach((item) => {
      const q = item.question;
      const tableText =
        q.tableData && q.tableData.length > 0
          ? q.tableData.map((r) => r.join(' | ')).join('\n')
          : '';
      const diagramText = q.diagramImageDataUrl
        ? `Embedded Image${q.diagramNote ? `: ${q.diagramNote}` : ''}`
        : q.diagramNote || (q.hasDiagram ? 'Diagram detected in source' : '');

      questionRows.push([
        item.displayNumberLabel,
        item.originalNumber,
        config.includeSectionHeadings ? sec.sectionHeading : sec.setName,
        sec.subject,
        sec.topic,
        sec.year,
        item.sourceFileName,
        q.questionType ?? 'mcq',
        config.includePassages && q.passageText
          ? `${q.passageTitle ? `${q.passageTitle}: ` : ''}${q.passageText}`
          : '',
        q.stem,
        q.options[0] || '',
        q.options[1] || '',
        q.options[2] || '',
        q.options[3] || '',
        ...(config.optionFormat === 'AE'
          ? [q.optionE || 'None of the above']
          : []),
        tableText,
        diagramText,
        config.includeExplanations ? q.explanation || '' : '',
        q.marks || '',
        q.confidence,
      ]);
    });
  });

  const summaryRows: Array<Array<string | number>> = [
    ['Property', 'Value'],
    ['Compilation Title', config.title],
    ['Subtitle', config.titlePage.subtitle || '—'],
    ['Institution', config.titlePage.institution || '—'],
    ['Header Text', config.headerFooter.includeHeader ? config.headerFooter.headerText : 'Disabled'],
    ['Footer Text', config.headerFooter.includeFooter ? config.headerFooter.footerText : 'Disabled'],
    ['Numbering Mode', config.numberingMode],
    ['Option Format', config.optionFormat],
    ['Paragraph Spacing (pt)', config.paragraphSpacingPt],
    ['Page Breaks Between Sets', config.pageBreaksBetweenSets ? 'Yes' : 'No'],
    ['Total Source Sets', sections.length],
    [
      'Total Compiled Questions',
      sections.reduce((acc, s) => acc + s.items.length, 0),
    ],
    ['Exported At', new Date().toLocaleString()],
    ['', ''],
    ['Order', 'Section Heading / Source Set'],
    ...sections.map((sec, idx) => [
      idx + 1,
      `${sec.sectionHeading} — ${sec.sourceFileName} (${sec.items.length} Qs · ${sec.subject} · ${sec.year})`,
    ]),
  ];

  const qWidths = [
    12, 11, 28, 16, 20, 9, 26, 15, 34, 52, 22, 22, 22, 22,
    ...(config.optionFormat === 'AE' ? [22] : []),
    28, 24, 38, 12, 16,
  ];

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`,
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
  );

  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Compiled Questions" sheetId="1" r:id="rId1"/>
    <sheet name="Compilation Summary" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>`,
  );

  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
  );

  zip.file(
    'xl/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Arial"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Arial"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF181B27"/></patternFill></fill>
  </fills>
  <borders count="1">
    <border><left/><right/><top/><bottom/><diagonal/></border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>`,
  );

  zip.file('xl/worksheets/sheet1.xml', buildWorksheetXml(questionRows, qWidths));
  zip.file('xl/worksheets/sheet2.xml', buildWorksheetXml(summaryRows, [28, 64]));

  return zip.generateAsync({
    type: 'blob',
    mimeType:
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

/* ============================================================================
 * 4. REAL HIGH-FIDELITY A4 PDF EXPORTER (Unicode Math, Tables, Images, Headers/Footers)
 * ========================================================================== */

function loadHtmlImage(src: string): Promise<HTMLImageElement | null> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

function wrapCanvasText(
  ctx: CanvasRenderingContext2D,
  text: string,
  maxWidth: number,
): string[] {
  const paragraphs = text.split(/\r?\n/);
  const result: string[] = [];
  for (const para of paragraphs) {
    const words = para.split(/\s+/).filter(Boolean);
    if (words.length === 0) {
      result.push('');
      continue;
    }
    let line = words[0];
    for (let i = 1; i < words.length; i += 1) {
      const test = `${line} ${words[i]}`;
      if (ctx.measureText(test).width <= maxWidth) {
        line = test;
      } else {
        result.push(line);
        line = words[i];
      }
    }
    result.push(line);
  }
  return result;
}

function encodeJpegPagesToPdfBlob(
  jpegPages: Array<{ bytes: Uint8Array; widthPx: number; heightPx: number }>,
): Blob {
  const encoder = new TextEncoder();
  const chunks: Uint8Array[] = [];
  const offsets: number[] = [];
  let currentOffset = 0;

  const pushStr = (s: string) => {
    const b = encoder.encode(s);
    chunks.push(b);
    currentOffset += b.length;
  };
  const pushBytes = (b: Uint8Array) => {
    chunks.push(b);
    currentOffset += b.length;
  };

  pushStr('%PDF-1.4\n%\xFF\xFF\xFF\xFF\n');

  const pageCount = jpegPages.length;
  // Object IDs:
  // 1: Catalog
  // 2: Pages
  // For each page i (0..N-1):
  //   pageObj = 3 + i*3
  //   imgObj  = 4 + i*3
  //   cntObj  = 5 + i*3
  const pageObjIds = jpegPages.map((_, i) => 3 + i * 3);

  const startObj = (id: number) => {
    offsets[id] = currentOffset;
    pushStr(`${id} 0 obj\n`);
  };

  startObj(1);
  pushStr('<< /Type /Catalog /Pages 2 0 R >>\nendobj\n');

  startObj(2);
  pushStr(
    `<< /Type /Pages /Count ${pageCount} /Kids [${pageObjIds.map((id) => `${id} 0 R`).join(' ')}] >>\nendobj\n`,
  );

  const ptW = 595.28;
  const ptH = 841.89;

  jpegPages.forEach((page, i) => {
    const pageId = 3 + i * 3;
    const imgId = 4 + i * 3;
    const cntId = 5 + i * 3;

    startObj(pageId);
    pushStr(
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${ptW} ${ptH}] /Resources << /XObject << /Im0 ${imgId} 0 R >> >> /Contents ${cntId} 0 R >>\nendobj\n`,
    );

    startObj(imgId);
    pushStr(
      `<< /Type /XObject /Subtype /Image /Width ${page.widthPx} /Height ${page.heightPx} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${page.bytes.length} >>\nstream\n`,
    );
    pushBytes(page.bytes);
    pushStr('\nendstream\nendobj\n');

    const contentStream = `q\n${ptW} 0 0 ${ptH} 0 0 cm\n/Im0 Do\nQ\n`;
    const contentBytes = encoder.encode(contentStream);
    startObj(cntId);
    pushStr(`<< /Length ${contentBytes.length} >>\nstream\n`);
    pushBytes(contentBytes);
    pushStr('endstream\nendobj\n');
  });

  const totalObjs = 2 + pageCount * 3;
  const xrefOffset = currentOffset;
  pushStr(`xref\n0 ${totalObjs + 1}\n`);
  pushStr('0000000000 65535 f \n');
  for (let id = 1; id <= totalObjs; id += 1) {
    pushStr(`${String(offsets[id]).padStart(10, '0')} 00000 n \n`);
  }
  pushStr(
    `trailer\n<< /Size ${totalObjs + 1} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`,
  );

  return new Blob(chunks as BlobPart[], { type: 'application/pdf' });
}

export async function buildCompiledPdfBlob(
  sections: CompiledSectionGroup[],
  config: CompilationExportConfig,
): Promise<Blob> {
  // Crisp A4 canvas at ~144 DPI (1190 x 1684 px)
  const pageW = 1190;
  const pageH = 1684;
  const marginX = 92;
  const topY = 122;
  const bottomLimit = pageH - 118;
  const contentW = pageW - marginX * 2;
  const spacingPx = Math.max(10, Math.round(config.paragraphSpacingPt * 2.1));

  const canvases: HTMLCanvasElement[] = [];

  const createNewPage = (): {
    canvas: HTMLCanvasElement;
    ctx: CanvasRenderingContext2D;
  } => {
    const canvas = document.createElement('canvas');
    canvas.width = pageW;
    canvas.height = pageH;
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, pageW, pageH);
    canvases.push(canvas);
    return { canvas, ctx };
  };

  // Preload any diagram images
  const imageCache = new Map<string, HTMLImageElement>();
  for (const sec of sections) {
    for (const item of sec.items) {
      const url = item.question.diagramImageDataUrl;
      if (url && !imageCache.has(url)) {
        const img = await loadHtmlImage(url);
        if (img) imageCache.set(url, img);
      }
    }
  }

  let { ctx } = createNewPage();
  let y = topY;

  const ensureSpace = (neededHeight: number) => {
    if (y + neededHeight > bottomLimit) {
      const next = createNewPage();
      ctx = next.ctx;
      y = topY;
    }
  };

  const totalQuestions = sections.reduce((sum, s) => sum + s.items.length, 0);

  // Title Page
  if (config.titlePage.enabled) {
    ctx.fillStyle = '#094CB2';
    ctx.fillRect(marginX, 170, contentW, 6);

    ctx.textAlign = 'center';
    ctx.fillStyle = '#094CB2';
    ctx.font = '700 24px "Public Sans", Arial, sans-serif';
    ctx.fillText(
      (config.titlePage.institution || 'ALEXANDRIA STUDIO').toUpperCase(),
      pageW / 2,
      300,
    );

    ctx.fillStyle = '#1B1C1D';
    ctx.font = '700 54px "Noto Serif", Georgia, serif';
    const titleLines = wrapCanvasText(ctx, config.title, contentW - 40);
    let ty = 410;
    for (const line of titleLines) {
      ctx.fillText(line, pageW / 2, ty);
      ty += 68;
    }

    const tpSubtitle = (config.titlePage.subtitle ?? '').trim();
    const tpDateLabel = (config.titlePage.dateLabel ?? '').trim();
    const tpInstructions = (config.titlePage.instructions ?? '').trim();

    if (tpSubtitle) {
      ctx.fillStyle = '#434653';
      ctx.font = 'italic 30px "Noto Serif", Georgia, serif';
      ctx.fillText(tpSubtitle, pageW / 2, ty + 24);
      ty += 70;
    }

    ctx.fillStyle = '#5A5F63';
    ctx.font = '600 22px "DM Sans", Arial, sans-serif';
    ctx.fillText(
      `${sections.length} Source Set${sections.length === 1 ? '' : 's'}  ·  ${totalQuestions} Questions${tpDateLabel ? `  ·  ${tpDateLabel}` : ''}`,
      pageW / 2,
      ty + 34,
    );
    ty += 100;

    ctx.textAlign = 'left';
    if (tpInstructions) {
      ctx.font = '400 22px "DM Sans", Arial, sans-serif';
      const instrLines = wrapCanvasText(
        ctx,
        `Instructions: ${tpInstructions}`,
        contentW - 48,
      );
      const boxH = instrLines.length * 34 + 44;
      ctx.fillStyle = '#F5F3F4';
      ctx.fillRect(marginX, ty, contentW, boxH);
      ctx.fillStyle = '#1B1C1D';
      let iy = ty + 40;
      for (const l of instrLines) {
        ctx.fillText(l, marginX + 24, iy);
        iy += 34;
      }
      ty += boxH + 46;
    }

    ctx.fillStyle = '#1B1C1D';
    ctx.font = '700 22px "Public Sans", Arial, sans-serif';
    ctx.fillText('Included Question Sets', marginX, ty);
    ty += 38;
    ctx.font = '400 20px "DM Sans", Arial, sans-serif';
    ctx.fillStyle = '#434653';
    sections.forEach((sec, idx) => {
      if (ty < bottomLimit - 30) {
        ctx.fillText(
          `${idx + 1}. ${sec.sectionHeading} — ${sec.sourceFileName} (${sec.items.length} Qs)`,
          marginX + 12,
          ty,
        );
        ty += 32;
      }
    });

    // Start content on fresh page
    const next = createNewPage();
    ctx = next.ctx;
    y = topY;
  } else {
    ctx.textAlign = 'left';
    ctx.fillStyle = '#1B1C1D';
    ctx.font = '700 38px "Noto Serif", Georgia, serif';
    const hLines = wrapCanvasText(ctx, config.title, contentW);
    for (const line of hLines) {
      ctx.fillText(line, marginX, y);
      y += 48;
    }
    ctx.fillStyle = '#5A5F63';
    ctx.font = '500 20px "Public Sans", Arial, sans-serif';
    ctx.fillText(
      `Compiled by Alexandria Studio · ${sections.length} Source Set${sections.length === 1 ? '' : 's'} · ${totalQuestions} Questions`,
      marginX,
      y + 6,
    );
    y += 30;
    ctx.strokeStyle = '#D5D8E2';
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(marginX, y);
    ctx.lineTo(pageW - marginX, y);
    ctx.stroke();
    y += 34;
  }

  const letters = ['A', 'B', 'C', 'D'] as const;

  sections.forEach((sec, secIdx) => {
    if (config.pageBreaksBetweenSets && secIdx > 0) {
      const next = createNewPage();
      ctx = next.ctx;
      y = topY;
    }

    if (config.includeSectionHeadings) {
      ensureSpace(92);
      ctx.fillStyle = '#F0F4FF';
      ctx.fillRect(marginX, y - 8, contentW, config.includeSourceReferences ? 76 : 52);
      ctx.fillStyle = '#094CB2';
      ctx.fillRect(marginX, y - 8, 6, config.includeSourceReferences ? 76 : 52);
      ctx.font = '700 26px "Noto Serif", Georgia, serif';
      ctx.fillText(sec.sectionHeading, marginX + 20, y + 26);
      if (config.includeSourceReferences) {
        ctx.fillStyle = '#434653';
        ctx.font = '500 18px "Public Sans", Arial, sans-serif';
        ctx.fillText(
          `Source: ${sec.sourceFileName}  ·  ${sec.subject}  ·  ${sec.topic}  ·  ${sec.year}`,
          marginX + 20,
          y + 54,
        );
      }
      y += config.includeSourceReferences ? 94 : 70;
    }

    let lastPassageId: string | undefined;

    sec.items.forEach((item) => {
      const q = item.question;

      // Shared Passage
      if (
        config.includePassages &&
        q.passageText &&
        q.passageId !== lastPassageId
      ) {
        lastPassageId = q.passageId;
        ctx.font = 'italic 20px "DM Sans", Arial, sans-serif';
        const pLines = wrapCanvasText(
          ctx,
          `${q.passageTitle ? `${q.passageTitle}: ` : ''}${q.passageText}`,
          contentW - 36,
        );
        const boxH = pLines.length * 29 + 28;
        ensureSpace(boxH + 14);
        ctx.fillStyle = '#F7F8FC';
        ctx.fillRect(marginX, y, contentW, boxH);
        ctx.strokeStyle = '#C3C6D5';
        ctx.lineWidth = 1.5;
        ctx.strokeRect(marginX, y, contentW, boxH);
        ctx.fillStyle = '#2B2E3B';
        let py = y + 30;
        for (const l of pLines) {
          ctx.fillText(l, marginX + 18, py);
          py += 29;
        }
        y += boxH + spacingPx;
      }

      // Source reference badge
      if (config.includeSourceReferences) {
        ensureSpace(34);
        ctx.fillStyle = '#737784';
        ctx.font = '600 17px "Public Sans", Arial, sans-serif';
        ctx.fillText(
          `[Source: ${item.sourceFileName} · Original Q.${String(item.originalNumber).padStart(2, '0')}${q.marks ? ` · ${q.marks}` : ''}]`,
          marginX,
          y + 18,
        );
        y += 28;
      }

      // Question stem
      ctx.font = '600 23px "Noto Serif", Georgia, serif';
      const stemText = `${item.displayNumberLabel} ${q.stem}`;
      const stemLines = wrapCanvasText(ctx, stemText, contentW);
      ensureSpace(stemLines.length * 34 + 14);
      ctx.fillStyle = '#1B1C1D';
      for (const line of stemLines) {
        ctx.fillText(line, marginX, y + 24);
        y += 34;
      }
      y += 8;

      // Embedded image
      if (q.diagramImageDataUrl && imageCache.has(q.diagramImageDataUrl)) {
        const img = imageCache.get(q.diagramImageDataUrl)!;
        const maxImgW = Math.min(540, contentW - 40);
        const ratio = img.width > 0 ? Math.min(1, maxImgW / img.width) : 1;
        const drawW = Math.round(img.width * ratio);
        const drawH = Math.min(340, Math.round(img.height * ratio));
        ensureSpace(drawH + 22);
        ctx.drawImage(img, marginX + 24, y, drawW, drawH);
        y += drawH + 18;
      } else if (q.hasDiagram || q.diagramNote) {
        ensureSpace(46);
        ctx.fillStyle = '#F5F3F4';
        ctx.fillRect(marginX + 20, y, contentW - 40, 38);
        ctx.fillStyle = '#5A5F63';
        ctx.font = 'italic 19px "DM Sans", Arial, sans-serif';
        ctx.fillText(
          `[Diagram: ${q.diagramNote || 'Figure referenced in original paper'}]`,
          marginX + 34,
          y + 25,
        );
        y += 48;
      }

      // Embedded Table
      if (q.tableData && q.tableData.length > 0) {
        const colCount = Math.max(
          1,
          ...q.tableData.map((r) => r.length),
        );
        const colW = (contentW - 24) / colCount;
        const rowH = 38;
        const tableH = q.tableData.length * rowH;
        ensureSpace(tableH + 20);
        q.tableData.forEach((row, rIdx) => {
          const ry = y + rIdx * rowH;
          if (rIdx === 0) {
            ctx.fillStyle = '#ECEEF4';
            ctx.fillRect(marginX + 12, ry, contentW - 24, rowH);
          }
          ctx.strokeStyle = '#B8BCC8';
          ctx.lineWidth = 1;
          for (let c = 0; c < colCount; c += 1) {
            const cx = marginX + 12 + c * colW;
            ctx.strokeRect(cx, ry, colW, rowH);
            ctx.fillStyle = '#1B1C1D';
            ctx.font =
              rIdx === 0
                ? '700 18px "DM Sans", Arial, sans-serif'
                : '400 18px "DM Sans", Arial, sans-serif';
            const cellStr = (row[c] ?? '').slice(0, 36);
            ctx.fillText(cellStr, cx + 10, ry + 25);
          }
        });
        y += tableH + 16;
      }

      // Options
      const opts = letters.map(
        (l, idx) => `(${l}) ${q.options[idx] || '[Missing]'}`,
      );
      if (config.optionFormat === 'AE') {
        opts.push(`(E) ${q.optionE || 'None of the above'}`);
      }
      ctx.font = '400 21px "DM Sans", Arial, sans-serif';
      ctx.fillStyle = '#232530';

      if (config.optionLayout === 'two-column') {
        const halfW = (contentW - 44) / 2;
        for (let i = 0; i < opts.length; i += 2) {
          const leftLines = wrapCanvasText(ctx, opts[i], halfW);
          const rightLines = opts[i + 1]
            ? wrapCanvasText(ctx, opts[i + 1], halfW)
            : [];
          const maxLines = Math.max(leftLines.length, rightLines.length);
          const rowHeight = maxLines * 30 + 6;
          ensureSpace(rowHeight);
          leftLines.forEach((l, li) => {
            ctx.fillText(l, marginX + 20, y + 22 + li * 30);
          });
          rightLines.forEach((l, li) => {
            ctx.fillText(l, marginX + 36 + halfW, y + 22 + li * 30);
          });
          y += rowHeight;
        }
      } else {
        for (const opt of opts) {
          const oLines = wrapCanvasText(ctx, opt, contentW - 30);
          ensureSpace(oLines.length * 30 + 6);
          for (const l of oLines) {
            ctx.fillText(l, marginX + 24, y + 22);
            y += 30;
          }
          y += 4;
        }
      }

      // Explanation
      if (config.includeExplanations && q.explanation) {
        ctx.font = 'italic 19px "DM Sans", Arial, sans-serif';
        const eLines = wrapCanvasText(
          ctx,
          `Explanation: ${q.explanation}`,
          contentW - 48,
        );
        const boxH = eLines.length * 28 + 24;
        ensureSpace(boxH + 10);
        ctx.fillStyle = '#EEF2FF';
        ctx.fillRect(marginX + 20, y + 4, contentW - 20, boxH);
        ctx.fillStyle = '#1E3A8A';
        let ey = y + 30;
        for (const l of eLines) {
          ctx.fillText(l, marginX + 34, ey);
          ey += 28;
        }
        y += boxH + 12;
      }

      y += spacingPx;
    });
  });

  // Stamp running header & footer + page numbers onto every page
  const totalPages = canvases.length;
  canvases.forEach((canvas, idx) => {
    const pCtx = canvas.getContext('2d')!;
    const pageNum = idx + 1;
    const isTitleCover = config.titlePage.enabled && idx === 0;

    if (!isTitleCover && config.headerFooter.includeHeader) {
      pCtx.textAlign = 'right';
      pCtx.fillStyle = '#737784';
      pCtx.font = '500 17px "Public Sans", Arial, sans-serif';
      pCtx.fillText(
        config.headerFooter.headerText || config.title,
        pageW - marginX,
        66,
      );
      pCtx.strokeStyle = '#E5E7EB';
      pCtx.lineWidth = 1;
      pCtx.beginPath();
      pCtx.moveTo(marginX, 82);
      pCtx.lineTo(pageW - marginX, 82);
      pCtx.stroke();
    }

    if (
      !isTitleCover &&
      (config.headerFooter.includeFooter || config.headerFooter.includePageNumbers)
    ) {
      pCtx.strokeStyle = '#E5E7EB';
      pCtx.lineWidth = 1;
      pCtx.beginPath();
      pCtx.moveTo(marginX, pageH - 86);
      pCtx.lineTo(pageW - marginX, pageH - 86);
      pCtx.stroke();

      pCtx.fillStyle = '#737784';
      pCtx.font = '500 17px "Public Sans", Arial, sans-serif';
      if (config.headerFooter.includeFooter && config.headerFooter.footerText) {
        pCtx.textAlign = 'left';
        pCtx.fillText(config.headerFooter.footerText, marginX, pageH - 56);
      }
      if (config.headerFooter.includePageNumbers) {
        pCtx.textAlign = 'right';
        pCtx.fillText(
          `Page ${pageNum} of ${totalPages}`,
          pageW - marginX,
          pageH - 56,
        );
      }
    }
  });

  const jpegPages: Array<{
    bytes: Uint8Array;
    widthPx: number;
    heightPx: number;
  }> = [];

  for (const canvas of canvases) {
    const dataUrl = canvas.toDataURL('image/jpeg', 0.9);
    const b64 = dataUrl.split(',')[1] || '';
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i += 1) {
      bytes[i] = bin.charCodeAt(i);
    }
    jpegPages.push({ bytes, widthPx: canvas.width, heightPx: canvas.height });
  }

  return encodeJpegPagesToPdfBlob(jpegPages);
}

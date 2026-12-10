import type {
  ExtractedQuestion,
  ExtractionOptions,
  QualityFlagType,
  QuestionType,
} from '../types';
import { detectMathExpressions, detectUncertainMath } from './mathText';

export const ALL_QUESTION_TYPES: QuestionType[] = [
  'mcq',
  'multi-correct',
  'assertion-reason',
  'match-following',
  'true-false',
  'statement-based',
  'passage-based',
  'numerical',
  'diagram',
];

export const QUESTION_TYPE_LABELS: Record<QuestionType, string> = {
  mcq: 'Standard MCQ',
  'multi-correct': 'Multiple Correct',
  'assertion-reason': 'Assertion & Reason',
  'match-following': 'Match the Following',
  'true-false': 'True / False',
  'statement-based': 'Statement-Based',
  'passage-based': 'Passage-Based',
  numerical: 'Numerical',
  diagram: 'Diagram Question',
};

export const QUALITY_FLAG_LABELS: Record<QualityFlagType, string> = {
  'missing-option': 'Missing Option',
  'uncertain-math': 'Uncertain Math',
  'unreadable-text': 'Unreadable Text',
  duplicate: 'Duplicate',
  'unclear-numbering': 'Unclear Numbering',
  'diagram-detected': 'Contains Diagram',
  'multi-page-span': 'Cross-Page Question',
};

interface TaggedLine {
  text: string;
  pageNumber: number;
}

interface RawQuestionBuilder {
  number: number;
  hasExplicitNumber: boolean;
  stemLines: string[];
  options: string[];
  lastOptionIdx: number | null;
  inOptionE?: boolean;
  optionE?: string;
  explanation?: string;
  numericalAnswer?: string;
  passageId?: string;
  passageTitle?: string;
  passageText?: string;
  sourcePage: number;
  sourceEndPage: number;
  rawLines: string[];
  tableRows: string[][];
}

interface ActivePassage {
  id: string;
  title: string;
  lines: string[];
  collecting: boolean;
  targetNumbers: Set<number> | null;
}

const PASSAGE_HEADER_REGEX =
  /^(?:Directions?\s*(?:\([^)]+\)|for\s+Q[^:\n]*)|Paragraph\s+for\s+Q[^:\n]*|Passage\s*(?:\d+|[IVX]+)?|Comprehension\s*(?:\d+|[IVX]+)?|Read\s+the\s+following\s+(?:passage|paragraph|case)[^:\n]*)\s*[:.-]?\s*(.*)$/i;

const SECTION_BREAK_REGEX =
  /^(?:SECTION\s+[A-Z0-9]+|PART\s+[A-Z0-9]+|END\s+OF\s+PASSAGE|SUBJECT\s*:)/i;

const PAGE_ARTIFACT_REGEX =
  /^(?:page\s+\d+(?:\s*(?:of|\/)\s*\d+)?|-+\s*page\s+\d+\s*-+|\d{1,3})$/i;

// Matches: "1. Text", "1) Text", "(1) Text", "1: Text", "1 - Text",
// "Q.1 Text", "Q1. Text", "Q-1 Text", "Ques 1: Text", "Question No. 1 Text"
const QUESTION_START_REGEX =
  /^(?:(?:Question\s*(?:No\.?)?|Ques\.?|Q\.?)\s*[-:]?\s*(\d{1,3})\s*[\.\):\-]?\s+|(?:\((\d{1,3})\)|(\d{1,3})\s*(?:[\.\):]|-\s+))\s*)(.+)$/i;

// Matches standalone question number header line whose stem starts on the next line (e.g., "Q.1", "Question 12:", "1.")
const STANDALONE_QUESTION_NUMBER_REGEX =
  /^(?:(?:Question\s*(?:No\.?)?|Ques\.?|Q\.?)\s*[-:]?\s*(\d{1,3})\s*[\.\):\-]?|\((\d{1,3})\)|(\d{1,3})[\.\)])$/i;

// Matches: "(A) ...", "(a) ...", "[A] ...", "A. ...", "A) ...", "a) ...", "Option A: ..."
const OPTION_LINE_REGEX =
  /^(?:\(([A-E])\)|\[([A-E])\]|([A-E])[\.\)]|Option\s*\(?([A-E])\)?\s*[:.\-\)]?)\s*[:\-]?\s*(.*)$/i;

const EXPLANATION_REGEX =
  /^(?:Ans(?:wer)?|Explanation|Solution|Hint|Key)\s*[:.-]\s*(.+)$/i;

const UNREADABLE_PATTERNS: Array<{ regex: RegExp; label: string }> = [
  { regex: /\uFFFD+/g, label: 'Corrupted glyph ()' },
  {
    regex: /\[(?:smudged|cut\s*off|illegible|unreadable|blurred|obscured|missing)[^\]]*\]/gi,
    label: 'Marked unreadable region',
  },
  { regex: /\?{3,}/g, label: 'Uncertain placeholder (???)' },
  { regex: /#{3,}/g, label: 'Garbled characters (###)' },
];

const DIAGRAM_REGEX =
  /\b(?:figure|fig\.\s*\d*|diagram|graph|circuit|adjacent\s+fig|shown\s+(?:below|above|in\s+the\s+fig)|schematic|free\s*body\s*diagram|ray\s*diagram|venn\s*diagram|pie\s*chart|bar\s*graph|histogram)\b|\[diagram[^\]]*\]/i;

function parsePassageTargetNumbers(headerLine: string): Set<number> | null {
  const nums = new Set<number>();

  // Match ranges like "12-15", "12 – 15", "12 to 15"
  const rangeMatches = headerLine.matchAll(
    /(?:Q\.?\s*|Questions?\s*)?(\d{1,3})\s*(?:-|–|—|to)\s*(?:Q\.?\s*)?(\d{1,3})/gi,
  );
  for (const m of rangeMatches) {
    const start = parseInt(m[1], 10);
    const end = parseInt(m[2], 10);
    if (start > 0 && end >= start && end - start <= 25) {
      for (let n = start; n <= end; n++) nums.add(n);
    }
  }

  // Match pairs/lists like "Q.12 & Q.13" or "Q.4, 5 and 6"
  const listMatch = headerLine.match(
    /(?:Q\.?|Questions?)\s*(\d{1,3}(?:\s*(?:,|&|and)\s*(?:Q\.?\s*)?\d{1,3})+)/i,
  );
  if (listMatch) {
    const individual = listMatch[1].match(/\d{1,3}/g) ?? [];
    for (const tok of individual) {
      const n = parseInt(tok, 10);
      if (n > 0) nums.add(n);
    }
  }

  return nums.size > 0 ? nums : null;
}

function cleanLineByOptions(line: string, options: ExtractionOptions): string {
  let out = line;
  if (options.excludeHindi) {
    out = out.replace(/[\u0900-\u097F]+/g, ' ');
  }
  if (options.ignoreHandwritten) {
    out = out.replace(
      /\[(?:handwritten|rough work|margin note|scribble)[^\]]*\]/gi,
      ' ',
    );
  }
  return out.replace(/[ \t]+/g, ' ').trim();
}

/**
 * Splits lines containing multiple inline options like:
 * - "(A) 15 m   (B) 21 m   (C) 28 m   (D) 35 m"
 * - "1. Find the value of x: (A) 2 (B) 4 (C) 6 (D) 8"
 * while keeping math expressions (e.g., f(a) + g(b)) and pipe tables intact.
 */
function expandTaggedLines(
  pageTexts: string[],
  options: ExtractionOptions,
): TaggedLine[] {
  const expanded: TaggedLine[] = [];

  for (let pIdx = 0; pIdx < pageTexts.length; pIdx++) {
    const pageNumber = pIdx + 1;
    const rawLines = (pageTexts[pIdx] ?? '').split(/\r?\n/);

    for (const rawLine of rawLines) {
      const cleaned = cleanLineByOptions(rawLine, options);
      if (!cleaned) continue;

      // Preserve pipe-formatted tables untouched
      if (cleaned.startsWith('|') && cleaned.includes('|', 1)) {
        expanded.push({ text: cleaned, pageNumber });
        continue;
      }

      // Skip isolated page header/footer noise like "Page 2 of 8"
      if (PAGE_ARTIFACT_REGEX.test(cleaned)) {
        continue;
      }

      // Case 1: Line begins with an option label and contains additional inline options
      const hasOptionStart =
        /^(?:\([A-D]\)|\[[A-D]\]|[A-D][\.\)]|Option\s*\(?[A-D]\)?)\s+/i.test(
          cleaned,
        );
      const hasInlineMultiOpt =
        /\s+(?:\([B-E]\)|\[[B-E]\]|[B-E][\.\)])\s+/i.test(cleaned);

      if (hasOptionStart && hasInlineMultiOpt) {
        const parts = cleaned
          .split(/(?=\s+(?:\([B-E]\)|\[[B-E]\]|[B-E][\.\)])\s+)/i)
          .map((s) => s.trim())
          .filter(Boolean);
        for (const part of parts) {
          expanded.push({ text: part, pageNumber });
        }
        continue;
      }

      // Case 2: Stem + inline options on the exact same line (requires both (A) and (B) markers!)
      const hasInlineAB =
        /\s+(?:\([Aa]\)|\[[Aa]\]|[Aa][\.\)])\s+\S+.*\s+(?:\([Bb]\)|\[[Bb]\]|[Bb][\.\)])\s+\S+/.test(
          cleaned,
        );
      if (hasInlineAB) {
        const parts = cleaned
          .split(/(?=\s+(?:\([A-E]\)|\[[A-E]\]|[A-E][\.\)])\s+)/i)
          .map((s) => s.trim())
          .filter(Boolean);
        for (const part of parts) {
          expanded.push({ text: part, pageNumber });
        }
        continue;
      }

      expanded.push({ text: cleaned, pageNumber });
    }
  }

  return expanded;
}

/**
 * Prevents numbered sub-statements (e.g. "1. All metals...", "2. Some oxides...")
 * inside Statement-Based or Match-the-Following questions from splitting the question.
 */
function looksLikeSubStatement(
  current: RawQuestionBuilder,
  candidateNum: number,
  rawLine: string,
  hasExplicitQPrefix: boolean,
): boolean {
  if (hasExplicitQPrefix) return false;
  // Once options have started, a numbered line is a new question, not a sub-statement
  if (current.options.some((o) => Boolean(o?.trim()))) return false;

  const stemSoFar = current.stemLines.join(' ');
  const expectsSubItems =
    /\b(?:consider\s+the\s+following|following\s+statements|following\s+pairs|match\s+the|list[\s-]*i|column[\s-]*i|statements?\s+given\s+below|which\s+of\s+the\s+following\s+statements)\b/i.test(
      stemSoFar,
    );

  if (!expectsSubItems) return false;

  // If candidate number is small (1..6) and NOT sequential after current.number, treat as sub-statement
  if (candidateNum >= 1 && candidateNum <= 6 && candidateNum !== current.number + 1) {
    return true;
  }

  // If current stem ends with ":" right before "1. ...", treat 1 as sub-item
  if (
    candidateNum === 1 &&
    /:\s*$/.test(stemSoFar.trim()) &&
    !/^(?:Q\.?|Question)/i.test(rawLine)
  ) {
    return true;
  }

  return false;
}

function detectDiagramInfo(
  stem: string,
  options: string[],
  passageText?: string,
): { hasDiagram: boolean; diagramNote?: string } {
  const combined = `${stem} ${options.join(' ')} ${passageText ?? ''}`;
  const match = combined.match(DIAGRAM_REGEX);
  if (!match) return { hasDiagram: false };
  return {
    hasDiagram: true,
    diagramNote: `Referenced visual cue ("${match[0].trim()}") — verify diagram in original source.`,
  };
}

export function classifyQuestionType(params: {
  stem: string;
  options: [string, string, string, string];
  passageText?: string;
  hasDiagram?: boolean;
  numericalAnswer?: string;
  tableData?: string[][];
}): QuestionType {
  const { stem, options, passageText, hasDiagram, numericalAnswer, tableData } =
    params;
  const full = `${stem} ${options.join(' ')}`;
  const nonEmptyOpts = options.filter((o) => Boolean(o.trim()));

  // 1. Assertion & Reason
  if (
    /\bAssertion\s*(?:\(A\))?\s*[:.-]/i.test(full) &&
    /\bReason\s*(?:\(R\))?\s*[:.-]/i.test(full)
  ) {
    return 'assertion-reason';
  }

  // 2. Match the Following
  if (
    /\b(?:Match\s+(?:the\s+following|List|Column)|List[\s-]*I\b[\s\S]*List[\s-]*II|Column[\s-]*I\b[\s\S]*Column[\s-]*II)\b/i.test(
      full,
    ) ||
    (tableData && tableData.length >= 2 && /\bmatch\b/i.test(stem))
  ) {
    return 'match-following';
  }

  // 3. True & False
  const opt0 = options[0].trim().toLowerCase();
  const opt1 = options[1].trim().toLowerCase();
  if (
    /\b(?:true\s*(?:or|\/)\s*false|state\s+whether.*true)\b/i.test(stem) ||
    ((opt0 === 'true' && opt1 === 'false') || (opt0 === 'false' && opt1 === 'true'))
  ) {
    return 'true-false';
  }

  // 4. Statement-Based
  if (
    /\b(?:Statement\s*(?:I|1)\b[\s\S]*Statement\s*(?:II|2)\b|Consider\s+the\s+following\s+statements?|Which\s+of\s+the\s+(?:above\s+)?statements?\s+(?:is|are)\s+(?:correct|true|incorrect))\b/i.test(
      full,
    )
  ) {
    return 'statement-based';
  }

  // 5. Multiple Correct Answer
  if (
    /\b(?:more\s+than\s+one\s+(?:correct|option)|one\s+or\s+more\s+than\s+one|multiple\s+correct|select\s+all\s+that\s+apply|choose\s+all\s+correct)\b/i.test(
      full,
    )
  ) {
    return 'multi-correct';
  }

  // 6. Passage-Based
  if (
    Boolean(passageText?.trim()) ||
    /\b(?:based\s+on\s+the\s+(?:above\s+)?passage|according\s+to\s+the\s+(?:above\s+)?(?:passage|paragraph))\b/i.test(
      stem,
    )
  ) {
    return 'passage-based';
  }

  // 7. Numerical / Integer Type
  if (
    nonEmptyOpts.length === 0 &&
    (Boolean(numericalAnswer?.trim()) ||
      /\b(?:integer\s+type|numerical\s+(?:value|type)|nearest\s+integer|round(?:ed)?\s+off|fill\s+in\s+the\s+blank|find\s+the\s+value\s+of|calculate\s+the|compute\s+the)\b/i.test(
        stem,
      ))
  ) {
    return 'numerical';
  }

  // 8. Diagram Question
  if (hasDiagram) {
    return 'diagram';
  }

  // 9. Standard MCQ
  return 'mcq';
}

function finalizeBuilder(
  raw: RawQuestionBuilder,
  sourceName: string,
  seq: number,
  options: ExtractionOptions,
): ExtractedQuestion {
  const opts: [string, string, string, string] = [
    raw.options[0] ?? '',
    raw.options[1] ?? '',
    raw.options[2] ?? '',
    raw.options[3] ?? '',
  ];

  // Preserve exact verbatim wording (join wrapped lines with single spaces, keep table rows intact)
  const stem = raw.stemLines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
  const cleanBase = sourceName.replace(/\.[^.]+$/, '');
  const diagramInfo = detectDiagramInfo(stem, opts, raw.passageText);
  const tableData =
    options.preserveMath && raw.tableRows.length > 0 ? raw.tableRows : undefined;

  // Detect numerical answer from explanation if there are no options
  let numericalAnswer = raw.numericalAnswer;
  if (
    !numericalAnswer &&
    opts.every((o) => !o.trim()) &&
    raw.explanation &&
    /^[-+]?\d+(?:\.\d+)?(?:\s*[a-zA-Z/%²³°]+)?$/.test(raw.explanation.trim())
  ) {
    numericalAnswer = raw.explanation.trim();
  }

  const questionType = classifyQuestionType({
    stem,
    options: opts,
    passageText: options.detectPassages ? raw.passageText : undefined,
    hasDiagram: diagramInfo.hasDiagram,
    numericalAnswer,
    tableData,
  });

  const qNum = raw.number > 0 ? raw.number : seq;

  return {
    id: `parsed-${Date.now()}-${seq}-${Math.random().toString(36).slice(2, 6)}`,
    number: qNum,
    stem,
    options: opts,
    optionE: raw.optionE,
    questionType,
    passageId: options.detectPassages ? raw.passageId : undefined,
    passageTitle: options.detectPassages ? raw.passageTitle : undefined,
    passageText: options.detectPassages ? raw.passageText : undefined,
    confidence: 98,
    explanation: raw.explanation,
    numericalAnswer,
    sourceSetName: cleanBase,
    sourceQuestionLabel: `${cleanBase} · Q.${String(qNum).padStart(2, '0')}`,
    sourcePage: raw.sourcePage,
    sourceEndPage:
      raw.sourceEndPage > raw.sourcePage ? raw.sourceEndPage : undefined,
    sourceSnippet: raw.rawLines.join('\n').slice(0, 900),
    hasDiagram: diagramInfo.hasDiagram,
    diagramNote: diagramInfo.diagramNote,
    tableData,
    unclearNumbering: !raw.hasExplicitNumber,
  };
}

function normalizeStemForDupes(stem: string): string {
  return stem
    .toLowerCase()
    .replace(/[^a-z0-9α-ω]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function detectUnreadableFragments(text: string): string[] {
  const found: string[] = [];
  for (const { regex, label } of UNREADABLE_PATTERNS) {
    const matches = text.match(regex);
    if (matches && matches.length > 0) {
      found.push(`${label}: "${matches[0].slice(0, 32)}"`);
    }
  }
  return found;
}

/**
 * Runs deterministic Quality Control checks on all questions WITHOUT modifying
 * any original wording, options, or mathematical expressions.
 */
export function analyzeQuestionQuality(
  questions: ExtractedQuestion[],
): ExtractedQuestion[] {
  const seenStems = new Map<string, { id: string; number: number }>();
  const numberCounts = new Map<number, number>();

  for (const q of questions) {
    numberCounts.set(q.number, (numberCounts.get(q.number) ?? 0) + 1);
  }

  return questions.map((q) => {
    const flags: QualityFlagType[] = [];
    const qType: QuestionType =
      q.questionType ??
      classifyQuestionType({
        stem: q.stem,
        options: q.options,
        passageText: q.passageText,
        hasDiagram: q.hasDiagram,
        numericalAnswer: q.numericalAnswer,
        tableData: q.tableData,
      });

    // 1. Missing options check (type-aware)
    let missingIdx: number | undefined;
    if (qType === 'numerical') {
      missingIdx = undefined;
    } else if (qType === 'true-false') {
      const idx = [q.options[0], q.options[1]].findIndex((o) => !o?.trim());
      missingIdx = idx >= 0 ? idx : undefined;
    } else {
      const idx = q.options.findIndex((o) => !o?.trim());
      missingIdx = idx >= 0 ? idx : undefined;
    }
    if (missingIdx !== undefined) {
      flags.push('missing-option');
    }

    // 2. Math expressions & uncertain math detection
    const combinedText = [
      q.stem,
      ...q.options.filter(Boolean),
      q.optionE ?? '',
      q.passageText ?? '',
    ].join('\n');
    const mathExpressions = detectMathExpressions(combinedText);
    const uncertainMath = detectUncertainMath(combinedText);
    if (uncertainMath.length > 0) {
      flags.push('uncertain-math');
    }

    // 3. Unreadable text detection
    const unreadableFragments = detectUnreadableFragments(combinedText);
    if (unreadableFragments.length > 0) {
      flags.push('unreadable-text');
    }

    // 4. Duplicate question detection
    const normStem = normalizeStemForDupes(q.stem);
    let duplicateOfId: string | undefined;
    let duplicateOfNumber: number | undefined;
    if (normStem.length >= 18) {
      const existing = seenStems.get(normStem);
      if (existing && existing.id !== q.id) {
        duplicateOfId = existing.id;
        duplicateOfNumber = existing.number;
        flags.push('duplicate');
      } else if (!existing) {
        seenStems.set(normStem, { id: q.id, number: q.number });
      }
    }

    // 5. Unclear numbering check
    const hasDuplicateNum = (numberCounts.get(q.number) ?? 0) > 1;
    const isUnclearNum =
      Boolean(q.unclearNumbering) ||
      !Number.isFinite(q.number) ||
      q.number <= 0 ||
      hasDuplicateNum;
    if (isUnclearNum) {
      flags.push('unclear-numbering');
    }

    // 6. Diagram & cross-page markers
    const diagramInfo = q.hasDiagram
      ? { hasDiagram: true, diagramNote: q.diagramNote }
      : detectDiagramInfo(q.stem, q.options, q.passageText);
    if (diagramInfo.hasDiagram) {
      flags.push('diagram-detected');
    }
    if (q.sourcePage && q.sourceEndPage && q.sourceEndPage > q.sourcePage) {
      flags.push('multi-page-span');
    }

    // 7. Honest confidence calculation
    let confidence = 99;
    if (q.ocrVerified) {
      confidence = missingIdx !== undefined || unreadableFragments.length > 0 ? 94 : 99;
    } else {
      if (missingIdx !== undefined) confidence -= 15;
      if (unreadableFragments.length > 0) confidence -= 18;
      if (uncertainMath.length > 0) confidence -= 10;
      if (isUnclearNum) confidence -= 8;
      if (duplicateOfId) confidence -= 6;
      if (q.stem.trim().length < 12) confidence -= 12;
      confidence = Math.max(45, Math.min(99, confidence));
    }

    return {
      ...q,
      questionType: qType,
      missingOptionIndex: missingIdx,
      mathExpressions,
      uncertainMath,
      unreadableFragments,
      duplicateOfId,
      duplicateOfNumber,
      unclearNumbering: isUnclearNum,
      hasDiagram: diagramInfo.hasDiagram,
      diagramNote: diagramInfo.diagramNote,
      qualityFlags: flags,
      confidence,
    };
  });
}

/**
 * Parses multi-page text into structured ExtractedQuestion objects with
 * cross-page boundary stitching, shared passage range binding, 9-type classification,
 * table preservation, and live Quality Control analysis.
 * Strictly preserves original wording verbatim (Exact Extraction).
 */
export function parseQuestionsFromPages(
  pageTexts: string[],
  sourceName: string,
  options: ExtractionOptions,
): ExtractedQuestion[] {
  const safePages = pageTexts.length > 0 ? pageTexts : [''];
  const taggedLines = expandTaggedLines(safePages, options);

  const questions: ExtractedQuestion[] = [];
  let current: RawQuestionBuilder | null = null;
  let activePassage: ActivePassage | null = null;
  let passageCounter = 0;

  const commitCurrent = () => {
    if (!current) return;
    questions.push(
      finalizeBuilder(current, sourceName, questions.length + 1, options),
    );
    current = null;
  };

  for (let lineIdx = 0; lineIdx < taggedLines.length; lineIdx++) {
    const { text: line, pageNumber } = taggedLines[lineIdx];

    // Clear active passage on explicit section boundary
    if (SECTION_BREAK_REGEX.test(line)) {
      if (activePassage && !activePassage.collecting) {
        activePassage = null;
      }
      continue;
    }

    // Detect shared passage header
    if (options.detectPassages) {
      const passMatch = line.match(PASSAGE_HEADER_REGEX);
      if (passMatch) {
        commitCurrent();
        passageCounter += 1;
        const headerPart = line.split(/[:]/)[0].trim().slice(0, 72);
        const remainder = (passMatch[1] ?? '').trim();
        activePassage = {
          id: `passage-${passageCounter}`,
          title: headerPart || `Shared Passage #${passageCounter}`,
          lines: remainder ? [remainder] : [],
          collecting: true,
          targetNumbers: parsePassageTargetNumbers(line),
        };
        continue;
      }
    }

    // Detect potential question start (either inline "1. Stem..." or standalone "Q.1" / "1.")
    const qMatch = line.match(QUESTION_START_REGEX);
    const standaloneMatch = !qMatch
      ? line.match(STANDALONE_QUESTION_NUMBER_REGEX)
      : null;

    if (qMatch || standaloneMatch) {
      const hasExplicitQPrefix = Boolean(
        qMatch ? qMatch[1] : standaloneMatch?.[1],
      );
      const numStr = qMatch
        ? qMatch[1] || qMatch[2] || qMatch[3]
        : standaloneMatch![1] || standaloneMatch![2] || standaloneMatch![3];
      const qNum = parseInt(numStr, 10);
      const restText = qMatch ? (qMatch[4] ?? '').trim() : '';

      // Avoid misreading standalone years or huge numbers (e.g., "2024.") as question numbers
      const isValidQuestionNum = qNum >= 1 && qNum <= 500;
      if (isValidQuestionNum) {
        // Guard against splitting numbered sub-statements or match rows into fake questions
        if (
          current &&
          looksLikeSubStatement(current, qNum, line, hasExplicitQPrefix)
        ) {
          current.stemLines.push(line);
          current.rawLines.push(line);
          current.sourceEndPage = Math.max(current.sourceEndPage, pageNumber);
          continue;
        }

        commitCurrent();
        if (activePassage) {
          activePassage.collecting = false;
        }

        // Bind shared passage only when question falls within its range (or range is open)
        let boundPassage: Pick<
          RawQuestionBuilder,
          'passageId' | 'passageTitle' | 'passageText'
        > = {};
        if (
          options.detectPassages &&
          activePassage &&
          activePassage.lines.length > 0
        ) {
          const matchesRange =
            !activePassage.targetNumbers || activePassage.targetNumbers.has(qNum);
          if (matchesRange) {
            boundPassage = {
              passageId: activePassage.id,
              passageTitle: activePassage.title,
              passageText: activePassage.lines.join(' ').trim(),
            };
          } else {
            // Question is outside the passage's explicit range -> detach
            activePassage = null;
          }
        }

        current = {
          number: qNum,
          hasExplicitNumber: true,
          stemLines: restText ? [restText] : [],
          options: [],
          lastOptionIdx: null,
          inOptionE: false,
          sourcePage: pageNumber,
          sourceEndPage: pageNumber,
          rawLines: [line],
          tableRows: [],
          ...boundPassage,
        };
        continue;
      }
    }

    // Collecting shared passage body before its first question
    if (activePassage?.collecting && !current) {
      activePassage.lines.push(line);
      continue;
    }

    // Explanation / Answer line
    const expMatch = line.match(EXPLANATION_REGEX);
    if (expMatch && current) {
      const val = expMatch[1].trim();
      current.explanation = current.explanation
        ? `${current.explanation} ${val}`
        : val;
      current.rawLines.push(line);
      current.sourceEndPage = Math.max(current.sourceEndPage, pageNumber);
      continue;
    }

    // Option line (A)-(E)
    const optMatch = line.match(OPTION_LINE_REGEX);
    if (optMatch && current) {
      const optLetter = (
        optMatch[1] ||
        optMatch[2] ||
        optMatch[3] ||
        optMatch[4]
      ).toUpperCase();
      const val = (optMatch[5] ?? '').trim();

      if (optLetter === 'E') {
        current.optionE = val;
        current.inOptionE = true;
        current.lastOptionIdx = null;
      } else {
        const optIdx = ['A', 'B', 'C', 'D'].indexOf(optLetter);
        if (optIdx >= 0) {
          // Guard against stealing the next question's options when a question is missing (D)
          // and a new (A) arrives after options were already populated
          const alreadyHasOptionA = Boolean(current.options[0]?.trim());
          const filledOptCount = current.options.filter((o) =>
            Boolean(o?.trim()),
          ).length;
          if (optIdx === 0 && alreadyHasOptionA && filledOptCount >= 2) {
            commitCurrent();
            current = {
              number: questions.length + 1,
              hasExplicitNumber: false,
              stemLines: ['[Missing question stem — verify source]'],
              options: [],
              lastOptionIdx: null,
              inOptionE: false,
              sourcePage: pageNumber,
              sourceEndPage: pageNumber,
              rawLines: [line],
              tableRows: [],
            };
          }
          current.options[optIdx] = val;
          current.lastOptionIdx = optIdx;
          current.inOptionE = false;
        }
      }
      current.rawLines.push(line);
      current.sourceEndPage = Math.max(current.sourceEndPage, pageNumber);
      continue;
    }

    // Pipe-formatted table row inside a question
    if (line.startsWith('|') && line.includes('|', 1) && current) {
      const cells = line
        .split('|')
        .map((c) => c.trim())
        .filter(
          (_, idx, arr) =>
            !(idx === 0 && arr[idx] === '') &&
            !(idx === arr.length - 1 && arr[idx] === ''),
        );
      if (cells.length > 0 && !cells.every((c) => /^[-:]+$/.test(c))) {
        current.tableRows.push(cells);
      }
      current.stemLines.push(line);
      current.rawLines.push(line);
      current.sourceEndPage = Math.max(current.sourceEndPage, pageNumber);
      continue;
    }

    // Continuation line (handles multi-line stems, cross-page wrapping, and unnumbered next-question boundary)
    if (current) {
      const filledOptCount = current.options.filter((o) =>
        Boolean(o?.trim()),
      ).length;
      const nextLine = taggedLines[lineIdx + 1]?.text ?? '';
      const nextIsOptionA =
        /^(?:\([Aa]\)|\[[Aa]\]|[Aa][\.\)]|Option\s*\(?[Aa]\)?)\s+/i.test(
          nextLine,
        );

      // If current question ALREADY has options and the NEXT line is a fresh "(A)",
      // this line is the unnumbered stem of the NEXT question — NEVER append it to the previous question's last option
      if (filledOptCount >= 2 && nextIsOptionA && !current.explanation) {
        commitCurrent();
        current = {
          number: questions.length + 1,
          hasExplicitNumber: false,
          stemLines: [line],
          options: [],
          lastOptionIdx: null,
          inOptionE: false,
          sourcePage: pageNumber,
          sourceEndPage: pageNumber,
          rawLines: [line],
          tableRows: [],
        };
        continue;
      }

      current.rawLines.push(line);
      current.sourceEndPage = Math.max(current.sourceEndPage, pageNumber);
      if (current.explanation) {
        current.explanation = `${current.explanation} ${line}`.trim();
      } else if (current.lastOptionIdx === null && !current.inOptionE) {
        current.stemLines.push(line);
      } else if (current.inOptionE) {
        current.optionE = `${current.optionE ?? ''} ${line}`.trim();
      } else if (current.lastOptionIdx !== null) {
        const idx = current.lastOptionIdx;
        current.options[idx] = `${current.options[idx] ?? ''} ${line}`.trim();
      }
    }
  }

  commitCurrent();

  if (questions.length > 0) {
    return analyzeQuestionQuality(questions);
  }

  // Smart Option-Anchor Fallback:
  // If questions lacked explicit numeric prefixes (e.g., no "1.", "Q1") but DO have (A)-(D) options,
  // group each stem + its attached (A)-(D) options into ONE complete question!
  // NEVER split (A), (B), (C), (D) into independent questions/slides!
  const hasAnyOptionMarkers = taggedLines.some((l) =>
    OPTION_LINE_REGEX.test(l.text),
  );
  if (hasAnyOptionMarkers) {
    let fallbackCurrent: RawQuestionBuilder | null = null;
    const commitFallback = () => {
      if (!fallbackCurrent) return;
      const stemText = fallbackCurrent.stemLines.join(' ').trim();
      if (!stemText && fallbackCurrent.options.every((o) => !o?.trim())) {
        fallbackCurrent = null;
        return;
      }
      current = fallbackCurrent;
      commitCurrent();
      fallbackCurrent = null;
    };

    for (let i = 0; i < taggedLines.length; i++) {
      const { text: line, pageNumber } = taggedLines[i];
      const optMatch = line.match(OPTION_LINE_REGEX);
      if (optMatch) {
        const optLetter = (
          optMatch[1] ||
          optMatch[2] ||
          optMatch[3] ||
          optMatch[4]
        ).toUpperCase();
        const val = (optMatch[5] ?? '').trim();
        if (!fallbackCurrent) {
          fallbackCurrent = {
            number: questions.length + 1,
            hasExplicitNumber: false,
            stemLines: ['[Unnumbered question — verify stem]'],
            options: [],
            lastOptionIdx: null,
            inOptionE: false,
            sourcePage: pageNumber,
            sourceEndPage: pageNumber,
            rawLines: [line],
            tableRows: [],
          };
        }
        if (optLetter === 'E') {
          fallbackCurrent.optionE = val;
          fallbackCurrent.inOptionE = true;
          fallbackCurrent.lastOptionIdx = null;
        } else {
          const optIdx = ['A', 'B', 'C', 'D'].indexOf(optLetter);
          if (optIdx >= 0) {
            if (
              optIdx === 0 &&
              Boolean(fallbackCurrent.options[0]?.trim()) &&
              fallbackCurrent.options.filter((o) => Boolean(o?.trim())).length >=
                2
            ) {
              commitFallback();
              fallbackCurrent = {
                number: questions.length + 1,
                hasExplicitNumber: false,
                stemLines: ['[Unnumbered question — verify stem]'],
                options: [],
                lastOptionIdx: null,
                inOptionE: false,
                sourcePage: pageNumber,
                sourceEndPage: pageNumber,
                rawLines: [line],
                tableRows: [],
              };
            }
            fallbackCurrent.options[optIdx] = val;
            fallbackCurrent.lastOptionIdx = optIdx;
            fallbackCurrent.inOptionE = false;
          }
        }
        fallbackCurrent.rawLines.push(line);
        fallbackCurrent.sourceEndPage = Math.max(
          fallbackCurrent.sourceEndPage,
          pageNumber,
        );
      } else {
        const hasFilledOptions = Boolean(
          fallbackCurrent &&
            fallbackCurrent.options.filter((o) => Boolean(o?.trim())).length >= 2,
        );
        if (hasFilledOptions) {
          commitFallback();
        }
        if (!fallbackCurrent) {
          fallbackCurrent = {
            number: questions.length + 1,
            hasExplicitNumber: false,
            stemLines: [line],
            options: [],
            lastOptionIdx: null,
            inOptionE: false,
            sourcePage: pageNumber,
            sourceEndPage: pageNumber,
            rawLines: [line],
            tableRows: [],
          };
        } else if (fallbackCurrent.lastOptionIdx === null) {
          fallbackCurrent.stemLines.push(line);
          fallbackCurrent.rawLines.push(line);
          fallbackCurrent.sourceEndPage = Math.max(
            fallbackCurrent.sourceEndPage,
            pageNumber,
          );
        } else {
          const idx = fallbackCurrent.lastOptionIdx;
          fallbackCurrent.options[idx] =
            `${fallbackCurrent.options[idx] ?? ''} ${line}`.trim();
          fallbackCurrent.rawLines.push(line);
          fallbackCurrent.sourceEndPage = Math.max(
            fallbackCurrent.sourceEndPage,
            pageNumber,
          );
        }
      }
    }
    commitFallback();

    if (questions.length > 0) {
      return analyzeQuestionQuality(questions);
    }
  }

  // Last-resort fallback when text exists with neither question numbers nor option labels
  const fallbackBlocks = taggedLines
    .filter((l) => l.text.length > 18 && !OPTION_LINE_REGEX.test(l.text))
    .slice(0, 50);

  if (fallbackBlocks.length === 0) {
    return analyzeQuestionQuality([
      {
        id: `parsed-${Date.now()}-1`,
        number: 1,
        stem: `[unreadable] No selectable text layer was detected in ${sourceName}. Use Vision OCR on the page preview or paste text directly.`,
        options: ['', '', '', ''],
        questionType: 'mcq',
        confidence: 55,
        ocrCheckNote: `Image-only or scanned document detected in ${sourceName}.`,
        sourceSetName: sourceName.replace(/\.[^.]+$/, ''),
        sourceQuestionLabel: `${sourceName} · Q.01`,
        sourcePage: 1,
        unclearNumbering: true,
      },
    ]);
  }

  const cleanBase = sourceName.replace(/\.[^.]+$/, '');
  const unnumbered: ExtractedQuestion[] = fallbackBlocks.map((block, idx) => ({
    id: `parsed-${Date.now()}-${idx + 1}`,
    number: idx + 1,
    stem: block.text,
    options: ['', '', '', ''],
    questionType: 'mcq',
    confidence: 74,
    sourceSetName: cleanBase,
    sourceQuestionLabel: `${cleanBase} · Q.${String(idx + 1).padStart(2, '0')}`,
    sourcePage: block.pageNumber,
    sourceSnippet: block.text,
    unclearNumbering: true,
  }));

  return analyzeQuestionQuality(unnumbered);
}

export function parseQuestionsFromRawText(
  rawText: string,
  sourceName: string,
  options: ExtractionOptions,
): ExtractedQuestion[] {
  return parseQuestionsFromPages([rawText], sourceName, options);
}

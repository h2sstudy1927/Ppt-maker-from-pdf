import type {
  BulkGenerationConfig,
  CustomBoxRect,
  ExtractedQuestion,
  OptionLabelStyle,
  OptionLayoutMode,
  SlideCustomStyle,
  SlidePlaceholderMapping,
  SlidePlanItem,
  SlideQualityIssue,
  TemplateSlide,
  TemplateSlideElement,
  TextBoxPlacementMode,
} from '../types';

export const DEFAULT_QUESTION_FONT_PT = 24;
export const DEFAULT_OPTION_FONT_PT = 20;

export const DEFAULT_BULK_CONFIG: BulkGenerationConfig = {
  questionsPerSlide: 1,
  includeSectionSlides: false,
  sectionTitle: '',
  includeAnswerSlides: false,
  includeExplanationSlides: false,
  customSlideNumbering: false,
  slideNumberStart: 1,
  slideNumberFormat: 'Slide {n}',
};

export interface SlideLineSpec {
  text: string;
  kind:
    | 'heading'
    | 'title'
    | 'passage'
    | 'stem'
    | 'option'
    | 'table'
    | 'diagram'
    | 'body';
}

export interface IntelligentFitResult {
  fittedQuestionPt: number;
  fittedOptionPt: number;
  fittedLineSpacingPct: number;
  fittedParagraphSpacingPt: number;
  fittedBox: CustomBoxRect;
  estimatedHeightPt: number;
  availableHeightPt: number;
  isOverflowing: boolean;
  fitNotes: string[];
}

export function formatQuestionPrefix(
  number: number,
  prefixTemplate?: string,
): string {
  const tpl =
    prefixTemplate && prefixTemplate.trim().length > 0
      ? prefixTemplate
      : '{n}. ';
  if (tpl.includes('{n}')) {
    return tpl.replace(/\{n\}/g, String(number));
  }
  return `${tpl}${number}. `;
}

export function formatOptionTag(
  idx: number,
  style?: OptionLabelStyle,
): string {
  const upper = ['A', 'B', 'C', 'D', 'E'][idx] ?? 'A';
  const lower = upper.toLowerCase();
  if (style === 'paren-lower') return `(${lower})`;
  if (style === 'dot-upper') return `${upper}.`;
  if (style === 'dot-lower') return `${lower}.`;
  return `(${upper})`;
}

export function formatCustomSlideNumber(
  num: number,
  total: number,
  formatTemplate?: string,
): string {
  const tpl = formatTemplate?.trim() || 'Slide {n}';
  return tpl
    .replace(/\{n\}/gi, String(num))
    .replace(/\{total\}/gi, String(total));
}

/**
 * Builds the complete ordered slide plan shared by Live Preview,
 * Slide Quality Check, OOXML Template Exporter, and PptxGenJS Exporter.
 */
export function buildSlideDeckPlan(params: {
  questions: ExtractedQuestion[];
  subjectLabel: string;
  bulkConfig: BulkGenerationConfig;
  questionPrefix?: string;
}): SlidePlanItem[] {
  const { questions, subjectLabel, bulkConfig, questionPrefix } = params;
  const rawSlides: Array<Omit<SlidePlanItem, 'slideIndex' | 'displaySlideNumber'>> =
    [];

  const perSlide = bulkConfig.questionsPerSlide || 1;

  if (bulkConfig.includeSectionSlides && questions.length > 0) {
    // Group by sourceSetName when multiple sets exist in the range, otherwise create one opening section slide
    const groups: Array<{ title: string; items: ExtractedQuestion[] }> = [];
    for (const q of questions) {
      const groupTitle =
        bulkConfig.sectionTitle.trim() ||
        q.sourceSetName ||
        subjectLabel ||
        'Question Section';
      const last = groups[groups.length - 1];
      if (!last || (bulkConfig.sectionTitle.trim() === '' && last.title !== groupTitle)) {
        groups.push({ title: groupTitle, items: [q] });
      } else {
        last.items.push(q);
      }
    }

    groups.forEach((grp, gIdx) => {
      const firstNum = grp.items[0]?.number ?? 1;
      const lastNum = grp.items[grp.items.length - 1]?.number ?? grp.items.length;
      rawSlides.push({
        id: `section-${gIdx + 1}`,
        kind: 'section',
        title: grp.title,
        subtitle: `Questions ${firstNum}–${lastNum} · ${grp.items.length} Question${grp.items.length === 1 ? '' : 's'}`,
        questions: [],
        lines: [
          grp.title,
          `Questions ${firstNum}–${lastNum} (${grp.items.length} item${grp.items.length === 1 ? '' : 's'})`,
        ],
      });

      for (let i = 0; i < grp.items.length; i += perSlide) {
        const chunk = grp.items.slice(i, i + perSlide);
        const label =
          chunk.length === 1
            ? `Question ${chunk[0].number}`
            : `Questions ${chunk[0].number}–${chunk[chunk.length - 1].number}`;
        rawSlides.push({
          id: `qslide-${gIdx + 1}-${i + 1}`,
          kind: 'question',
          title: label,
          subtitle: grp.title,
          questions: chunk,
        });
      }
    });
  } else {
    for (let i = 0; i < questions.length; i += perSlide) {
      const chunk = questions.slice(i, i + perSlide);
      const label =
        chunk.length === 1
          ? `Question ${chunk[0].number}`
          : `Questions ${chunk[0].number}–${chunk[chunk.length - 1].number}`;
      rawSlides.push({
        id: `qslide-${i + 1}`,
        kind: 'question',
        title: label,
        subtitle: subjectLabel,
        questions: chunk,
      });
    }
  }

  // Dedicated Answer Key slides (paginated at 10 entries per slide)
  if (bulkConfig.includeAnswerSlides && questions.length > 0) {
    const answerLines = questions.map((q) => {
      const prefix = formatQuestionPrefix(q.number, questionPrefix);
      if (q.numericalAnswer?.trim()) {
        return `${prefix}Answer: ${q.numericalAnswer.trim()}`;
      }
      if (q.explanation?.trim()) {
        const shortAns = q.explanation.trim().split(/[.!?\n]/)[0].slice(0, 95);
        return `${prefix}${shortAns}`;
      }
      return `${prefix}Answer key not specified in source`;
    });

    const perAnswerSlide = 10;
    const totalAnsPages = Math.ceil(answerLines.length / perAnswerSlide);
    for (let p = 0; p < totalAnsPages; p++) {
      const slice = answerLines.slice(
        p * perAnswerSlide,
        (p + 1) * perAnswerSlide,
      );
      rawSlides.push({
        id: `answer-${p + 1}`,
        kind: 'answer',
        title:
          totalAnsPages > 1
            ? `Answer Key (${p + 1}/${totalAnsPages})`
            : 'Answer Key',
        subtitle: subjectLabel,
        questions: [],
        lines: slice,
      });
    }
  }

  // Dedicated Detailed Explanation slides (paginated at 3 explanations per slide)
  if (bulkConfig.includeExplanationSlides && questions.length > 0) {
    const explained = questions.filter(
      (q) => Boolean(q.explanation?.trim()) || Boolean(q.numericalAnswer?.trim()),
    );
    const sourceForExp = explained.length > 0 ? explained : questions;
    const expLines = sourceForExp.map((q) => {
      const prefix = formatQuestionPrefix(q.number, questionPrefix);
      const body =
        q.explanation?.trim() ||
        (q.numericalAnswer?.trim()
          ? `Numerical Answer: ${q.numericalAnswer.trim()}`
          : 'Explanation pending review.');
      return `${prefix}${body}`;
    });

    const perExpSlide = 3;
    const totalExpPages = Math.ceil(expLines.length / perExpSlide);
    for (let p = 0; p < totalExpPages; p++) {
      const slice = expLines.slice(p * perExpSlide, (p + 1) * perExpSlide);
      rawSlides.push({
        id: `explanation-${p + 1}`,
        kind: 'explanation',
        title:
          totalExpPages > 1
            ? `Detailed Explanations (${p + 1}/${totalExpPages})`
            : 'Detailed Explanations',
        subtitle: subjectLabel,
        questions: [],
        lines: slice,
      });
    }
  }

  const totalCount = rawSlides.length;
  const startNum = Math.max(1, Math.round(bulkConfig.slideNumberStart || 1));

  return rawSlides.map((slide, idx) => ({
    ...slide,
    slideIndex: idx + 1,
    displaySlideNumber: formatCustomSlideNumber(
      startNum + idx,
      startNum + totalCount - 1,
      bulkConfig.slideNumberFormat,
    ),
  }));
}

/**
 * Generates exact text lines for a question slide (or separate stem vs options lists
 * when the user maps Question and Options to distinct template placeholders).
 */
export function buildQuestionSlideLines(params: {
  questions: ExtractedQuestion[];
  optionLayout: OptionLayoutMode;
  includePassages: boolean;
  customStyle?: SlideCustomStyle;
}): {
  combined: SlideLineSpec[];
  stemOnly: SlideLineSpec[];
  optionsOnly: SlideLineSpec[];
} {
  const { questions, optionLayout, includePassages, customStyle } = params;
  const combined: SlideLineSpec[] = [];
  const stemOnly: SlideLineSpec[] = [];
  const optionsOnly: SlideLineSpec[] = [];

  const seenPassages = new Set<string>();

  for (let qIdx = 0; qIdx < questions.length; qIdx++) {
    const q = questions[qIdx];
    const displayNum =
      customStyle?.maintainOriginalNumbering === false
        ? qIdx + 1
        : q.number;

    if (customStyle?.questionHeading?.trim()) {
      const headingText = customStyle.questionHeading
        .trim()
        .replace(/\{n\}/gi, String(displayNum))
        .replace(/\{subject\}/gi, q.sourceSetName || 'Question');
      const headingSpec: SlideLineSpec = {
        text: headingText,
        kind: 'heading',
      };
      combined.push(headingSpec);
      stemOnly.push(headingSpec);
    }

    if (
      includePassages &&
      q.passageText?.trim() &&
      !seenPassages.has(q.passageId || q.passageText)
    ) {
      seenPassages.add(q.passageId || q.passageText);
      const passageSpec: SlideLineSpec = {
        text: `${q.passageTitle ?? 'Passage'}: ${q.passageText.trim()}`,
        kind: 'passage',
      };
      combined.push(passageSpec);
      stemOnly.push(passageSpec);
    }

    const stemSpec: SlideLineSpec = {
      text: `${formatQuestionPrefix(displayNum, customStyle?.questionPrefix)}${q.stem}`,
      kind: 'stem',
    };
    combined.push(stemSpec);
    stemOnly.push(stemSpec);

    if (q.hasDiagram) {
      const diagSpec: SlideLineSpec = {
        text: q.diagramNote
          ? `[Diagram: ${q.diagramNote.replace(/^Referenced visual cue\s*/i, '').slice(0, 72)}]`
          : '[Diagram reference — attach figure in template image placeholder]',
        kind: 'diagram',
      };
      combined.push(diagSpec);
      stemOnly.push(diagSpec);
    }

    if (q.tableData && q.tableData.length > 0) {
      for (const row of q.tableData.slice(0, 6)) {
        const rowSpec: SlideLineSpec = {
          text: row.join('  |  '),
          kind: 'table',
        };
        combined.push(rowSpec);
        stemOnly.push(rowSpec);
      }
    }

    if (q.questionType === 'numerical') {
      const numSpec: SlideLineSpec = {
        text: q.numericalAnswer?.trim()
          ? `Numerical Answer: ____________`
          : `Answer: ____________`,
        kind: 'option',
      };
      combined.push(numSpec);
      optionsOnly.push(numSpec);
    } else {
      const activeOptionCount = q.questionType === 'true-false' ? 2 : 4;
      const optList = q.options.slice(0, activeOptionCount);
      if (optionLayout === 'grid' && optList.length >= 2) {
        const row1: SlideLineSpec = {
          text: `${formatOptionTag(0, customStyle?.optionStyle)} ${optList[0] || ''}      ${formatOptionTag(1, customStyle?.optionStyle)} ${optList[1] || ''}`,
          kind: 'option',
        };
        combined.push(row1);
        optionsOnly.push(row1);
        if (optList.length >= 4) {
          const row2: SlideLineSpec = {
            text: `${formatOptionTag(2, customStyle?.optionStyle)} ${optList[2] || ''}      ${formatOptionTag(3, customStyle?.optionStyle)} ${optList[3] || ''}`,
            kind: 'option',
          };
          combined.push(row2);
          optionsOnly.push(row2);
        }
      } else {
        optList.forEach((opt, optIdx) => {
          const spec: SlideLineSpec = {
            text: `${formatOptionTag(optIdx, customStyle?.optionStyle)} ${opt || ''}`,
            kind: 'option',
          };
          combined.push(spec);
          optionsOnly.push(spec);
        });
      }

      if (q.optionE?.trim()) {
        const specE: SlideLineSpec = {
          text: `${formatOptionTag(4, customStyle?.optionStyle)} ${q.optionE.trim()}`,
          kind: 'option',
        };
        combined.push(specE);
        optionsOnly.push(specE);
      }
    }
  }

  return { combined, stemOnly, optionsOnly };
}

export function getPresetPlacementBox(
  placement: TextBoxPlacementMode,
): CustomBoxRect {
  if (placement === 'left-half') {
    return { xPct: 4, yPct: 11, wPct: 45, hPct: 76 };
  }
  if (placement === 'full-width') {
    return { xPct: 6, yPct: 12, wPct: 88, hPct: 74 };
  }
  return { xPct: 50, yPct: 11, wPct: 47, hPct: 76 };
}

/**
 * Estimates total rendered height in points for a list of SlideLineSpecs
 * inside a bounding box on a PowerPoint canvas (default 16:9 = 960pt x 540pt).
 */
function measureLinesHeightPt(params: {
  lines: SlideLineSpec[];
  questionPt: number;
  optionPt: number;
  lineSpacingPct: number;
  paragraphSpacingPt: number;
  optionSpacingPt?: number;
  boxWidthPt: number;
  boldStem?: boolean;
  boldOptions?: boolean;
}): number {
  const {
    lines,
    questionPt,
    optionPt,
    lineSpacingPct,
    paragraphSpacingPt,
    optionSpacingPt,
    boxWidthPt,
    boldStem,
    boldOptions,
  } = params;

  const usableW = Math.max(80, boxWidthPt);
  const lineMult = Math.max(1.0, lineSpacingPct / 100);
  let totalH = 0;

  for (let i = 0; i < lines.length; i++) {
    const spec = lines[i];
    const isOpt = spec.kind === 'option' || spec.kind === 'body';
    const isMeta =
      spec.kind === 'passage' ||
      spec.kind === 'diagram' ||
      spec.kind === 'table' ||
      spec.kind === 'heading';
    const pt = isOpt
      ? optionPt
      : spec.kind === 'heading'
        ? Math.max(12, Math.round(questionPt * 0.78))
        : isMeta
          ? Math.max(12, Math.round(optionPt * 0.88))
          : questionPt;
    const isBold =
      spec.kind === 'stem' || spec.kind === 'title' || spec.kind === 'heading'
        ? Boolean(boldStem || spec.kind === 'heading')
        : Boolean(boldOptions);
    const charWidthFactor = isBold ? 0.56 : 0.52;
    const charsPerLine = Math.max(12, Math.floor(usableW / (pt * charWidthFactor)));

    const explicitLines = (spec.text || ' ').split('\n');
    let wrappedLines = 0;
    for (const seg of explicitLines) {
      wrappedLines += Math.max(1, Math.ceil(Math.max(1, seg.length) / charsPerLine));
    }

    totalH += wrappedLines * pt * lineMult;
    if (i < lines.length - 1) {
      const gap =
        spec.kind === 'option' && optionSpacingPt !== undefined
          ? optionSpacingPt
          : paragraphSpacingPt;
      totalH += gap;
    }
  }

  return totalH;
}

/**
 * Intelligent Text Fitting:
 * 1) Keeps preferred question/option font sizes when content fits.
 * 2) If content is long and autoFit is enabled:
 *    a) Expands the text box downward/upward within the unobstructed safe zone first.
 *    b) Tightens line spacing (floor 108%) and paragraph spacing (floor 2pt) sensibly.
 *    c) Gently scales font size only within a readable floor (>= 72% of base, min 14pt stem / 12pt options).
 */
export function computeIntelligentTextFit(params: {
  lines: SlideLineSpec[];
  baseQuestionPt: number;
  baseOptionPt: number;
  baseLineSpacingPct: number;
  baseParagraphSpacingPt: number;
  baseOptionSpacingPt?: number;
  marginLeftPt: number;
  marginRightPt: number;
  marginTopPt: number;
  marginBottomPt: number;
  box: CustomBoxRect;
  safeZone?: CustomBoxRect;
  autoFit: boolean;
  allowBoxExpansion?: boolean;
  boldStem?: boolean;
  boldOptions?: boolean;
  slideWidthPt?: number;
  slideHeightPt?: number;
}): IntelligentFitResult {
  const slideW = params.slideWidthPt ?? 960;
  const slideH = params.slideHeightPt ?? 540;
  const safe = params.safeZone ?? { xPct: 3, yPct: 9, wPct: 94, hPct: 83 };

  let box: CustomBoxRect = { ...params.box };
  let qPt = Math.max(12, params.baseQuestionPt);
  let oPt = Math.max(11, params.baseOptionPt);
  let lineSpc = Math.max(100, params.baseLineSpacingPct);
  let paraSpc = Math.max(0, params.baseParagraphSpacingPt);
  const optSpc = params.baseOptionSpacingPt;
  const fitNotes: string[] = [];

  const getAvailable = (b: CustomBoxRect) => ({
    wPt: Math.max(80, (b.wPct / 100) * slideW - params.marginLeftPt - params.marginRightPt),
    hPt: Math.max(40, (b.hPct / 100) * slideH - params.marginTopPt - params.marginBottomPt),
  });

  const measureCurrent = () => {
    const avail = getAvailable(box);
    const needed = measureLinesHeightPt({
      lines: params.lines,
      questionPt: qPt,
      optionPt: oPt,
      lineSpacingPct: lineSpc,
      paragraphSpacingPt: paraSpc,
      optionSpacingPt: optSpc,
      boxWidthPt: avail.wPt,
      boldStem: params.boldStem,
      boldOptions: params.boldOptions,
    });
    return { needed, availH: avail.hPt };
  };

  let { needed, availH } = measureCurrent();

  if (params.autoFit && needed > availH) {
    // Step 1: Expand box vertically within safe zone (preserving headers/footers)
    if (params.allowBoxExpansion !== false) {
      const safeBottom = Math.min(96, safe.yPct + safe.hPct);
      const currentBottom = box.yPct + box.hPct;
      if (currentBottom < safeBottom) {
        const extraDown = Math.min(
          safeBottom - currentBottom,
          ((needed - availH) / slideH) * 100 + 2,
        );
        box.hPct = Number((box.hPct + extraDown).toFixed(1));
        fitNotes.push(`Expanded box height +${Math.round(extraDown)}%`);
        ({ needed, availH } = measureCurrent());
      }

      if (needed > availH && box.yPct > safe.yPct) {
        const extraUp = Math.min(
          box.yPct - safe.yPct,
          ((needed - availH) / slideH) * 100 + 1,
        );
        box.yPct = Number((box.yPct - extraUp).toFixed(1));
        box.hPct = Number((box.hPct + extraUp).toFixed(1));
        fitNotes.push(`Adjusted top margin -${Math.round(extraUp)}%`);
        ({ needed, availH } = measureCurrent());
      }
    }

    // Step 2: Tighten line spacing & paragraph spacing within sensible readable bounds
    if (needed > availH && (lineSpc > 108 || paraSpc > 2)) {
      const targetLineSpc = Math.max(108, Math.round(lineSpc * 0.88));
      const targetParaSpc = Math.min(paraSpc, 2);
      if (targetLineSpc < lineSpc || targetParaSpc < paraSpc) {
        lineSpc = targetLineSpc;
        paraSpc = targetParaSpc;
        fitNotes.push(`Tightened spacing to ${lineSpc}%`);
        ({ needed, availH } = measureCurrent());
      }
    }

    // Step 3: Preserve readable font size — gentle reduction with strict readability floor
    if (needed > availH) {
      const minQPt = Math.max(14, Math.round(params.baseQuestionPt * 0.72));
      const minOPt = Math.max(12, Math.round(params.baseOptionPt * 0.72));
      while (needed > availH && (qPt > minQPt || oPt > minOPt)) {
        if (qPt > minQPt) qPt -= 1;
        if (oPt > minOPt) oPt -= 1;
        ({ needed, availH } = measureCurrent());
      }
      if (qPt < params.baseQuestionPt || oPt < params.baseOptionPt) {
        fitNotes.push(`Scaled text gently to ${qPt}pt / ${oPt}pt (readable floor)`);
      }
    }
  }

  return {
    fittedQuestionPt: qPt,
    fittedOptionPt: oPt,
    fittedLineSpacingPct: lineSpc,
    fittedParagraphSpacingPt: paraSpc,
    fittedBox: box,
    estimatedHeightPt: Math.round(needed),
    availableHeightPt: Math.round(availH),
    isOverflowing: needed > availH * 1.03,
    fitNotes,
  };
}

function rectsOverlapAreaPct(a: CustomBoxRect, b: CustomBoxRect): number {
  const xOverlap = Math.max(
    0,
    Math.min(a.xPct + a.wPct, b.xPct + b.wPct) - Math.max(a.xPct, b.xPct),
  );
  const yOverlap = Math.max(
    0,
    Math.min(a.yPct + a.hPct, b.yPct + b.hPct) - Math.max(a.yPct, b.yPct),
  );
  return (xOverlap * yOverlap) / 100;
}

/**
 * Pre-export Slide Quality Check:
 * Detects text overflow, missing options, missing images, overlapping elements,
 * empty slides, and incorrect question numbering across the full deck plan.
 */
export function runSlideQualityChecks(params: {
  deckPlan: SlidePlanItem[];
  slideMeta?: TemplateSlide;
  placementMode: TextBoxPlacementMode;
  placeholderMapping?: SlidePlaceholderMapping;
  optionLayout: OptionLayoutMode;
  includePassages: boolean;
  customStyle: SlideCustomStyle;
  questionFontSizePt: number;
  optionFontSizePt: number;
  autoFit: boolean;
  slideWidthEmu?: number;
  slideHeightEmu?: number;
}): SlideQualityIssue[] {
  const {
    deckPlan,
    slideMeta,
    placementMode,
    placeholderMapping,
    optionLayout,
    includePassages,
    customStyle,
    questionFontSizePt,
    optionFontSizePt,
    autoFit,
    slideWidthEmu,
    slideHeightEmu,
  } = params;

  const issues: SlideQualityIssue[] = [];
  const slideWidthPt = slideWidthEmu ? slideWidthEmu / 12700 : 960;
  const slideHeightPt = slideHeightEmu ? slideHeightEmu / 12700 : 540;
  const lineSpacingPct = customStyle.lineSpacingPct ?? 125;
  const paragraphSpacingPt = customStyle.paragraphSpacingPt ?? 6;
  const marginLeftPt = customStyle.marginLeftPt ?? 8;
  const marginRightPt = customStyle.marginRightPt ?? 8;
  const marginTopPt = customStyle.marginTopPt ?? 6;
  const marginBottomPt = customStyle.marginBottomPt ?? 6;

  // Determine active content box(es)
  const boxes = slideMeta?.textBoxes ?? [];
  const qBox =
    placementMode === 'template' && placeholderMapping?.questionBoxIndex !== undefined
      ? boxes.find((b) => b.shapeIndex === placeholderMapping.questionBoxIndex)
      : undefined;
  const optBox =
    placementMode === 'template' &&
    placeholderMapping?.optionsBoxIndex !== undefined &&
    placeholderMapping.optionsBoxIndex !== placeholderMapping.questionBoxIndex
      ? boxes.find((b) => b.shapeIndex === placeholderMapping.optionsBoxIndex)
      : undefined;

  const activeMainBox: CustomBoxRect = customStyle.customBox
    ? customStyle.customBox
    : qBox
      ? { xPct: qBox.xPct, yPct: qBox.yPct, wPct: qBox.wPct, hPct: qBox.hPct }
      : getPresetPlacementBox(
          placementMode === 'template' ? 'right-half' : placementMode,
        );

  const protectedElements: TemplateSlideElement[] = (
    slideMeta?.elements ?? []
  ).filter(
    (el) =>
      el.protected &&
      (el.role === 'header' || el.role === 'footer' || el.role === 'logo'),
  );

  // Check for overlap between Question box and separate Options box
  if (qBox && optBox) {
    const overlap = rectsOverlapAreaPct(qBox, optBox);
    if (overlap > 1.2) {
      issues.push({
        id: 'qc-overlap-q-opt',
        slideIndex: 1,
        slideLabel: 'Template Layout',
        severity: 'warning',
        category: 'overlap',
        message: `Mapped Question box ("${qBox.name}") overlaps Options box ("${optBox.name}").`,
      });
    }
  }

  // Track numbering across question slides
  const seenNumbers = new Set<number>();
  let prevNumber: number | null = null;

  for (const slide of deckPlan) {
    const slideLabel = `Slide ${slide.slideIndex} (${slide.title})`;

    // 1. Empty slide check
    if (slide.kind === 'question') {
      const hasAnyStem = slide.questions.some((q) => Boolean(q.stem.trim()));
      if (slide.questions.length === 0 || !hasAnyStem) {
        issues.push({
          id: `qc-empty-${slide.id}`,
          slideIndex: slide.slideIndex,
          slideLabel,
          severity: 'error',
          category: 'empty-slide',
          message: 'Slide contains an empty question stem.',
        });
      }
    } else if (!slide.lines || slide.lines.every((l) => !l.trim())) {
      issues.push({
        id: `qc-empty-${slide.id}`,
        slideIndex: slide.slideIndex,
        slideLabel,
        severity: 'error',
        category: 'empty-slide',
        message: 'Generated slide has no readable text content.',
      });
    }

    if (slide.kind === 'question') {
      const { combined, stemOnly, optionsOnly } = buildQuestionSlideLines({
        questions: slide.questions,
        optionLayout,
        includePassages,
        customStyle,
      });

      // 2. Overflow check (uses exact intelligent fitting model)
      const mainFit = computeIntelligentTextFit({
        lines: optBox ? stemOnly : combined,
        baseQuestionPt: questionFontSizePt,
        baseOptionPt: optionFontSizePt,
        baseLineSpacingPct: lineSpacingPct,
        baseParagraphSpacingPt: paragraphSpacingPt,
        marginLeftPt,
        marginRightPt,
        marginTopPt,
        marginBottomPt,
        box: activeMainBox,
        safeZone: slideMeta?.safeContentZone,
        autoFit,
        allowBoxExpansion: placementMode !== 'template',
        boldStem: customStyle.boldStem,
        boldOptions: customStyle.boldOptions,
        slideWidthPt,
        slideHeightPt,
      });

      if (mainFit.isOverflowing) {
        issues.push({
          id: `qc-overflow-${slide.id}`,
          slideIndex: slide.slideIndex,
          slideLabel,
          severity: 'warning',
          category: 'overflow',
          message: `Content height (~${mainFit.estimatedHeightPt}pt) exceeds box capacity (${mainFit.availableHeightPt}pt). Consider 1 Q/slide, wider placement, or enabling Auto-fit.`,
        });
      }

      if (optBox) {
        const optFit = computeIntelligentTextFit({
          lines: optionsOnly,
          baseQuestionPt: questionFontSizePt,
          baseOptionPt: optionFontSizePt,
          baseLineSpacingPct: lineSpacingPct,
          baseParagraphSpacingPt: paragraphSpacingPt,
          marginLeftPt,
          marginRightPt,
          marginTopPt,
          marginBottomPt,
          box: optBox,
          safeZone: slideMeta?.safeContentZone,
          autoFit,
          allowBoxExpansion: false,
          boldStem: customStyle.boldStem,
          boldOptions: customStyle.boldOptions,
          slideWidthPt,
          slideHeightPt,
        });
        if (optFit.isOverflowing) {
          issues.push({
            id: `qc-overflow-opt-${slide.id}`,
            slideIndex: slide.slideIndex,
            slideLabel,
            severity: 'warning',
            category: 'overflow',
            message: `Options box "${optBox.name}" may overflow (${optFit.estimatedHeightPt}pt > ${optFit.availableHeightPt}pt).`,
          });
        }
      }

      // 3. Overlap with protected template elements (headers, footers, logos)
      for (const el of protectedElements) {
        const area = rectsOverlapAreaPct(mainFit.fittedBox, el);
        if (area > 1.8) {
          issues.push({
            id: `qc-overlap-${slide.id}-${el.id}`,
            slideIndex: slide.slideIndex,
            slideLabel,
            severity: 'warning',
            category: 'overlap',
            message: `Text box overlaps template ${el.role} ("${el.name}"). Adjust top/height positioning.`,
          });
          break;
        }
      }

      // Per-question checks: missing options, missing images, incorrect numbering
      for (const q of slide.questions) {
        // 4. Missing options
        if (q.questionType !== 'numerical') {
          const requiredCount = q.questionType === 'true-false' ? 2 : 4;
          const missingLetters = ['A', 'B', 'C', 'D']
            .slice(0, requiredCount)
            .filter((_, idx) => !q.options[idx]?.trim());
          if (missingLetters.length > 0) {
            issues.push({
              id: `qc-missing-opt-${slide.id}-${q.id}`,
              slideIndex: slide.slideIndex,
              slideLabel,
              severity: 'error',
              category: 'missing-options',
              message: `Q.${q.number} is missing option${missingLetters.length > 1 ? 's' : ''} (${missingLetters.join('), (')}).`,
            });
          }
        }

        // 5. Missing image / diagram check
        if (
          q.hasDiagram ||
          /\b(?:adjacent\s+fig|shown\s+in\s+the\s+fig|given\s+diagram|\[diagram)/i.test(
            q.stem,
          )
        ) {
          if (placeholderMapping?.imageBoxIndex === undefined) {
            issues.push({
              id: `qc-missing-img-${slide.id}-${q.id}`,
              slideIndex: slide.slideIndex,
              slideLabel,
              severity: 'warning',
              category: 'missing-image',
              message: `Q.${q.number} references a figure/diagram — verify or map an image placeholder on this slide.`,
            });
          }
        }

        // 6. Incorrect question numbering
        if (!Number.isFinite(q.number) || q.number <= 0) {
          issues.push({
            id: `qc-num-invalid-${slide.id}-${q.id}`,
            slideIndex: slide.slideIndex,
            slideLabel,
            severity: 'error',
            category: 'numbering',
            message: `Question has invalid numbering (${q.number}).`,
          });
        } else if (seenNumbers.has(q.number)) {
          issues.push({
            id: `qc-num-dup-${slide.id}-${q.id}`,
            slideIndex: slide.slideIndex,
            slideLabel,
            severity: 'warning',
            category: 'numbering',
            message: `Duplicate question number Q.${q.number} detected in export range.`,
          });
        } else if (
          prevNumber !== null &&
          (q.number < prevNumber || q.number > prevNumber + 1)
        ) {
          issues.push({
            id: `qc-num-gap-${slide.id}-${q.id}`,
            slideIndex: slide.slideIndex,
            slideLabel,
            severity: 'warning',
            category: 'numbering',
            message: `Non-sequential question numbering jump: Q.${prevNumber} → Q.${q.number}.`,
          });
        }
        seenNumbers.add(q.number);
        prevNumber = q.number;
      }
    }
  }

  return issues;
}

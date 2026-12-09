import type {
  BulkGenerationConfig,
  CommandTargetScope,
  CustomBoxRect,
  ExtractedQuestion,
  OptionLayoutMode,
  PlannedSlideOperation,
  PptCommandResponse,
  SlideCustomStyle,
  SlideOverridePatch,
  SlidePlanItem,
  TextBoxPlacementMode,
} from '../types';
import { getPresetPlacementBox } from './slideDeckEngine';

export interface SlideEditorState {
  placementMode: TextBoxPlacementMode;
  optionLayout: OptionLayoutMode;
  fontSizePt: number;
  optionFontSizePt: number;
  autoFit: boolean;
  includePassages: boolean;
  fromNum: number;
  toNum: number;
  selectedSlideIdx: number;
  customStyle: SlideCustomStyle;
  bulkConfig: BulkGenerationConfig;
  /** Per-slide formatting overrides keyed by 1-based generated slide index */
  slideOverrides: Record<number, SlideOverridePatch>;
  /** Per-question formatting overrides keyed by question number */
  questionOverrides: Record<number, SlideOverridePatch>;
}

export interface CommandExecutionContext {
  currentSlideIndex: number;
  totalSlides: number;
  templateSlideCount: number;
  safeContentZone?: CustomBoxRect;
  activeTemplateBox?: CustomBoxRect;
  deckPlan: SlidePlanItem[];
  overrideScope?: CommandTargetScope;
}

export interface CommandApplicationResult {
  nextState: SlideEditorState;
  effectiveScope: CommandTargetScope;
  appliedOperations: PlannedSlideOperation[];
  hasActualChanges: boolean;
  verifiedSummary: string;
}

export function formatScopeLabel(scope: CommandTargetScope): string {
  if (scope.type === 'current-slide') {
    return `Slide ${scope.slideIndex} Only`;
  }
  if (scope.type === 'slide-range') {
    return scope.fromSlide === scope.toSlide
      ? `Slide ${scope.fromSlide} Only`
      : `Slides ${scope.fromSlide}–${scope.toSlide}`;
  }
  if (scope.type === 'questions') {
    if (scope.questionNumbers.length === 1) {
      return `Question ${scope.questionNumbers[0]}`;
    }
    return `Questions ${scope.questionNumbers.join(', ')}`;
  }
  return 'All Slides';
}

/**
 * Resolves the exact merged placement, option layout, and SlideCustomStyle
 * for a given generated slide — shared identically across Live Preview,
 * Slide Quality Check, OOXML Template Exporter, and PptxGenJS Exporter.
 */
export function resolveEffectiveSlideConfig(params: {
  slideIndex: number;
  questions: ExtractedQuestion[];
  basePlacementMode: TextBoxPlacementMode;
  baseOptionLayout: OptionLayoutMode;
  baseCustomStyle?: SlideCustomStyle;
  slideOverrides?: Record<number, SlideOverridePatch>;
  questionOverrides?: Record<number, SlideOverridePatch>;
}): {
  placementMode: TextBoxPlacementMode;
  optionLayout: OptionLayoutMode;
  customStyle: SlideCustomStyle;
  hasScopedOverride: boolean;
} {
  const {
    slideIndex,
    questions,
    basePlacementMode,
    baseOptionLayout,
    baseCustomStyle,
    slideOverrides,
    questionOverrides,
  } = params;

  let placementMode = basePlacementMode;
  let optionLayout = baseOptionLayout;
  let customStyle: SlideCustomStyle = { ...(baseCustomStyle ?? {}) };
  let hasScopedOverride = false;

  // Apply question-level overrides first (if any question on this slide has a dedicated override)
  if (questionOverrides) {
    for (const q of questions) {
      const qPatch = questionOverrides[q.number];
      if (!qPatch) continue;
      hasScopedOverride = true;
      if (qPatch.placementMode) placementMode = qPatch.placementMode;
      if (qPatch.optionLayout) optionLayout = qPatch.optionLayout;
      if (qPatch.customStyle) {
        customStyle = {
          ...customStyle,
          ...qPatch.customStyle,
          customBox: qPatch.customStyle.customBox ?? customStyle.customBox,
        };
      }
    }
  }

  // Apply slide-level override on top (highest specificity)
  const sPatch = slideOverrides?.[slideIndex];
  if (sPatch) {
    hasScopedOverride = true;
    if (sPatch.placementMode) placementMode = sPatch.placementMode;
    if (sPatch.optionLayout) optionLayout = sPatch.optionLayout;
    if (sPatch.customStyle) {
      customStyle = {
        ...customStyle,
        ...sPatch.customStyle,
        customBox: sPatch.customStyle.customBox ?? customStyle.customBox,
      };
    }
  }

  return { placementMode, optionLayout, customStyle, hasScopedOverride };
}

function resolveBaseBoxForOffset(
  placement: TextBoxPlacementMode,
  existingCustomBox: CustomBoxRect | undefined,
  activeTemplateBox: CustomBoxRect | undefined,
): CustomBoxRect {
  if (existingCustomBox) return { ...existingCustomBox };
  if (placement === 'template' && activeTemplateBox) {
    return { ...activeTemplateBox };
  }
  return getPresetPlacementBox(placement);
}

/**
 * Deterministic PowerPoint Editing Engine:
 * Converts a parsed PptCommandResponse (from Gemini or local fallback) into
 * verified, immutable SlideEditorState mutations + a human-readable list of
 * actual changes applied. Never mutates state or claims success if no real
 * change was produced.
 */
export function applyCommandToEditorState(
  current: SlideEditorState,
  response: PptCommandResponse,
  ctx: CommandExecutionContext,
): CommandApplicationResult {
  const effectiveScope: CommandTargetScope =
    ctx.overrideScope ?? response.targetScope ?? { type: 'all' };

  const ops: PlannedSlideOperation[] = [];
  const pushOp = (targetElement: string, action: string, detail: string) => {
    ops.push({
      id: `op-${ops.length + 1}`,
      targetElement,
      action,
      detail,
    });
  };

  const patch = response.settingsPatch ?? {};
  const incomingStyle: SlideCustomStyle = { ...(patch.customStyle ?? {}) };

  // Normalize font sizes from settingsPatch into incomingStyle as well
  if (
    typeof patch.fontSizePt === 'number' &&
    !Number.isNaN(patch.fontSizePt) &&
    incomingStyle.questionFontSizePt === undefined
  ) {
    incomingStyle.questionFontSizePt = Math.max(
      12,
      Math.min(40, Math.round(patch.fontSizePt)),
    );
  }
  if (
    typeof patch.optionFontSizePt === 'number' &&
    !Number.isNaN(patch.optionFontSizePt) &&
    incomingStyle.optionFontSizePt === undefined
  ) {
    incomingStyle.optionFontSizePt = Math.max(
      11,
      Math.min(34, Math.round(patch.optionFontSizePt)),
    );
  }
  if (typeof patch.maintainOriginalNumbering === 'boolean') {
    incomingStyle.maintainOriginalNumbering = patch.maintainOriginalNumbering;
  }

  // Handle relative offsets (e.g., "move 20 pixels downward", "insert below existing banner")
  if (response.relativeOffset) {
    const rel = response.relativeOffset;
    const basePlacement = patch.placementMode ?? current.placementMode;
    const seedBox = resolveBaseBoxForOffset(
      basePlacement,
      incomingStyle.customBox ?? current.customStyle.customBox,
      ctx.activeTemplateBox,
    );
    const nextBox: CustomBoxRect = { ...seedBox };

    if (rel.placeBelowBanner) {
      const safeTop = ctx.safeContentZone?.yPct
        ? Math.max(12, Math.round(ctx.safeContentZone.yPct))
        : 16;
      const safeBottom = ctx.safeContentZone
        ? Math.min(92, ctx.safeContentZone.yPct + ctx.safeContentZone.hPct)
        : 88;
      nextBox.yPct = safeTop;
      nextBox.hPct = Math.max(24, Number((safeBottom - safeTop).toFixed(1)));
      pushOp(
        'Question Text Box',
        'Align below banner',
        `Top set to ${nextBox.yPct}% (clears header banner) · height ${nextBox.hPct}%`,
      );
    }

    if (typeof rel.offsetYPx === 'number' && rel.offsetYPx !== 0) {
      // Standard 16:9 presentation reference height = 720px (1px = 0.1389%)
      const deltaYPct = Number(((rel.offsetYPx / 720) * 100).toFixed(1));
      const newY = Math.max(2, Math.min(82, Number((nextBox.yPct + deltaYPct).toFixed(1))));
      const maxH = Math.max(18, Number((96 - newY).toFixed(1)));
      nextBox.yPct = newY;
      nextBox.hPct = Math.min(nextBox.hPct, maxH);
      pushOp(
        'Question Text Box',
        rel.offsetYPx > 0 ? 'Shift downward' : 'Shift upward',
        `Moved ${Math.abs(rel.offsetYPx)}px (${rel.offsetYPx > 0 ? '+' : ''}${deltaYPct}% Y → top ${nextBox.yPct}%)`,
      );
    }

    if (typeof rel.offsetXPx === 'number' && rel.offsetXPx !== 0) {
      // Standard 16:9 presentation reference width = 1280px (1px = 0.0781%)
      const deltaXPct = Number(((rel.offsetXPx / 1280) * 100).toFixed(1));
      const newX = Math.max(2, Math.min(80, Number((nextBox.xPct + deltaXPct).toFixed(1))));
      const maxW = Math.max(20, Number((98 - newX).toFixed(1)));
      nextBox.xPct = newX;
      nextBox.wPct = Math.min(nextBox.wPct, maxW);
      pushOp(
        'Question Text Box',
        rel.offsetXPx > 0 ? 'Shift right' : 'Shift left',
        `Moved ${Math.abs(rel.offsetXPx)}px (${rel.offsetXPx > 0 ? '+' : ''}${deltaXPct}% X → left ${nextBox.xPct}%)`,
      );
    }

    incomingStyle.customBox = nextBox;
  }

  // Record explicit style operations cleanly
  if (patch.placementMode) {
    const labelMap: Record<TextBoxPlacementMode, string> = {
      'right-half': 'Right Half (left side clear)',
      'left-half': 'Left Half (right side clear)',
      'full-width': 'Full Width',
      template: 'Original Template Placeholder',
    };
    pushOp(
      'Slide Layout',
      'Set placement',
      labelMap[patch.placementMode],
    );
  }

  if (patch.optionLayout) {
    pushOp(
      'Options List',
      'Set option layout',
      patch.optionLayout === 'grid' ? '2-Column Grid' : 'Stacked (A)–(D)',
    );
  }

  if (incomingStyle.fontFamily) {
    pushOp('Typography', 'Set font family', incomingStyle.fontFamily);
  }
  if (typeof incomingStyle.questionFontSizePt === 'number') {
    pushOp(
      'Question Text',
      'Set question size',
      `${incomingStyle.questionFontSizePt} pt`,
    );
  }
  if (typeof incomingStyle.optionFontSizePt === 'number') {
    pushOp(
      'Options Text',
      'Set option size',
      `${incomingStyle.optionFontSizePt} pt`,
    );
  }
  if (typeof incomingStyle.boldStem === 'boolean') {
    pushOp(
      'Question Text',
      incomingStyle.boldStem ? 'Enable bold' : 'Disable bold',
      incomingStyle.boldStem ? 'Question stem bold' : 'Question stem regular',
    );
  }
  if (typeof incomingStyle.italicStem === 'boolean') {
    pushOp(
      'Question Text',
      incomingStyle.italicStem ? 'Enable italic' : 'Disable italic',
      incomingStyle.italicStem ? 'Question stem italic' : 'Question stem upright',
    );
  }
  if (typeof incomingStyle.boldOptions === 'boolean') {
    pushOp(
      'Options Text',
      incomingStyle.boldOptions ? 'Enable bold' : 'Disable bold',
      incomingStyle.boldOptions ? 'Options bold' : 'Options regular',
    );
  }
  if (typeof incomingStyle.italicOptions === 'boolean') {
    pushOp(
      'Options Text',
      incomingStyle.italicOptions ? 'Enable italic' : 'Disable italic',
      incomingStyle.italicOptions ? 'Options italic' : 'Options upright',
    );
  }
  if (incomingStyle.textColorHex) {
    pushOp('Question Text', 'Set text color', incomingStyle.textColorHex);
  }
  if (incomingStyle.optionColorHex) {
    pushOp('Options Text', 'Set option color', incomingStyle.optionColorHex);
  }
  if (incomingStyle.align) {
    pushOp(
      'Paragraph Formatting',
      'Set alignment',
      incomingStyle.align === 'justify'
        ? 'Justified (left-aligned last line, no forced justification)'
        : `${incomingStyle.align.charAt(0).toUpperCase()}${incomingStyle.align.slice(1)} aligned`,
    );
  }
  if (incomingStyle.verticalAlign) {
    pushOp(
      'Question Text Box',
      'Set vertical align',
      `${incomingStyle.verticalAlign.charAt(0).toUpperCase()}${incomingStyle.verticalAlign.slice(1)}`,
    );
  }
  if (typeof incomingStyle.lineSpacingPct === 'number') {
    pushOp(
      'Paragraph Formatting',
      'Set line spacing',
      `${incomingStyle.lineSpacingPct}%`,
    );
  }
  if (typeof incomingStyle.paragraphSpacingPt === 'number') {
    pushOp(
      'Paragraph Formatting',
      'Set paragraph spacing',
      `${incomingStyle.paragraphSpacingPt} pt after paragraphs`,
    );
  }
  if (typeof incomingStyle.optionSpacingPt === 'number') {
    pushOp(
      'Options List',
      'Adjust option gaps',
      `${incomingStyle.optionSpacingPt} pt spacing between options`,
    );
  }
  if (
    incomingStyle.marginLeftPt !== undefined ||
    incomingStyle.marginRightPt !== undefined ||
    incomingStyle.marginTopPt !== undefined ||
    incomingStyle.marginBottomPt !== undefined
  ) {
    pushOp(
      'Question Text Box',
      'Update margins',
      `L:${incomingStyle.marginLeftPt ?? current.customStyle.marginLeftPt ?? 8}pt R:${incomingStyle.marginRightPt ?? current.customStyle.marginRightPt ?? 8}pt T:${incomingStyle.marginTopPt ?? current.customStyle.marginTopPt ?? 6}pt B:${incomingStyle.marginBottomPt ?? current.customStyle.marginBottomPt ?? 6}pt`,
    );
  }
  if (incomingStyle.questionHeading !== undefined) {
    pushOp(
      'Question Heading',
      incomingStyle.questionHeading ? 'Add heading above questions' : 'Remove question heading',
      incomingStyle.questionHeading
        ? `Heading template: "${incomingStyle.questionHeading}"`
        : 'Cleared custom question heading',
    );
  }
  if (incomingStyle.questionPrefix !== undefined) {
    pushOp(
      'Question Numbering',
      'Set question prefix',
      `Prefix format: "${incomingStyle.questionPrefix}"`,
    );
  }
  if (typeof incomingStyle.maintainOriginalNumbering === 'boolean') {
    pushOp(
      'Question Numbering',
      incomingStyle.maintainOriginalNumbering
        ? 'Maintain original numbering'
        : 'Renumber sequentially',
      incomingStyle.maintainOriginalNumbering
        ? 'Keep original source paper question numbers'
        : 'Number slides sequentially from 1',
    );
  }
  if (incomingStyle.optionStyle) {
    pushOp('Options List', 'Set option labels', incomingStyle.optionStyle);
  }
  if (patch.customStyle?.customBox && !response.relativeOffset) {
    const b = patch.customStyle.customBox;
    pushOp(
      'Question Text Box',
      'Set custom box coordinates',
      `X:${b.xPct}% Y:${b.yPct}% W:${b.wPct}% H:${b.hPct}%`,
    );
  }
  if (incomingStyle.preserveTemplateElements || response.preservesTemplateElements) {
    pushOp(
      'Template Media (Protected)',
      'Lock template assets',
      'All logos, banners, images, and watermarks preserved untouched',
    );
  }

  // Build nextState immutably
  const nextState: SlideEditorState = {
    ...current,
    customStyle: { ...current.customStyle },
    bulkConfig: { ...current.bulkConfig },
    slideOverrides: { ...current.slideOverrides },
    questionOverrides: { ...current.questionOverrides },
  };

  // Deck-wide structural patches (always deck-level)
  if (typeof patch.autoFit === 'boolean') {
    nextState.autoFit = patch.autoFit;
    pushOp(
      'Intelligent Text Fitting',
      patch.autoFit ? 'Enable auto-fit' : 'Disable auto-fit',
      patch.autoFit ? 'Auto-fit box & spacing active' : 'Manual sizing only',
    );
  }
  if (typeof patch.includePassages === 'boolean') {
    nextState.includePassages = patch.includePassages;
    pushOp(
      'Shared Passages',
      patch.includePassages ? 'Include passages' : 'Hide passages',
      patch.includePassages
        ? 'Shared passages shown above linked questions'
        : 'Shared passages hidden',
    );
  }
  if (typeof patch.fromNum === 'number') {
    nextState.fromNum = Math.max(1, Math.round(patch.fromNum));
    pushOp('Question Range', 'Set start question', `From Q${nextState.fromNum}`);
  }
  if (typeof patch.toNum === 'number') {
    nextState.toNum = Math.max(nextState.fromNum, Math.round(patch.toNum));
    pushOp('Question Range', 'Set end question', `To Q${nextState.toNum}`);
  }
  if (
    typeof patch.selectedSlideIdx === 'number' &&
    patch.selectedSlideIdx >= 1 &&
    patch.selectedSlideIdx <= ctx.templateSlideCount
  ) {
    nextState.selectedSlideIdx = Math.round(patch.selectedSlideIdx);
    pushOp(
      'Master Template Slide',
      'Select template layout',
      `Using template slide ${nextState.selectedSlideIdx}`,
    );
  }
  if (
    patch.questionsPerSlide === 1 ||
    patch.questionsPerSlide === 2 ||
    patch.questionsPerSlide === 3
  ) {
    nextState.bulkConfig.questionsPerSlide = patch.questionsPerSlide;
    pushOp(
      'Bulk Generation',
      'Questions per slide',
      `${patch.questionsPerSlide} question${patch.questionsPerSlide === 1 ? '' : 's'} per slide`,
    );
  }
  if (typeof patch.includeSectionSlides === 'boolean') {
    nextState.bulkConfig.includeSectionSlides = patch.includeSectionSlides;
    pushOp(
      'Bulk Generation',
      patch.includeSectionSlides ? 'Add section slides' : 'Remove section slides',
      patch.includeSectionSlides
        ? 'Section divider slides enabled'
        : 'Section divider slides disabled',
    );
  }
  if (typeof patch.includeAnswerSlides === 'boolean') {
    nextState.bulkConfig.includeAnswerSlides = patch.includeAnswerSlides;
    pushOp(
      'Bulk Generation',
      patch.includeAnswerSlides ? 'Add answer slides' : 'Remove answer slides',
      patch.includeAnswerSlides
        ? 'Answer key slides appended'
        : 'Answer key slides removed',
    );
  }
  if (typeof patch.includeExplanationSlides === 'boolean') {
    nextState.bulkConfig.includeExplanationSlides =
      patch.includeExplanationSlides;
    pushOp(
      'Bulk Generation',
      patch.includeExplanationSlides
        ? 'Add explanation slides'
        : 'Remove explanation slides',
      patch.includeExplanationSlides
        ? 'Detailed explanation slides appended'
        : 'Explanation slides removed',
    );
  }
  if (typeof patch.customSlideNumbering === 'boolean') {
    nextState.bulkConfig.customSlideNumbering = patch.customSlideNumbering;
    pushOp(
      'Slide Numbering',
      patch.customSlideNumbering
        ? 'Enable custom slide numbers'
        : 'Disable custom slide numbers',
      patch.customSlideNumbering
        ? `Starting at ${patch.slideNumberStart ?? nextState.bulkConfig.slideNumberStart}`
        : 'Slide numbering hidden',
    );
  }
  if (typeof patch.slideNumberStart === 'number') {
    nextState.bulkConfig.slideNumberStart = Math.max(
      1,
      Math.round(patch.slideNumberStart),
    );
  }

  // Apply formatting changes according to effectiveScope
  const hasFormattingMutations =
    Boolean(patch.placementMode) ||
    Boolean(patch.optionLayout) ||
    Object.keys(incomingStyle).length > 0;

  if (hasFormattingMutations) {
    if (effectiveScope.type === 'all') {
      if (patch.placementMode) {
        nextState.placementMode = patch.placementMode;
        // Clear previous customBox only if user explicitly picked a named preset without specifying a new box or relative offset
        if (!incomingStyle.customBox) {
          delete nextState.customStyle.customBox;
        }
      }
      if (patch.optionLayout) {
        nextState.optionLayout = patch.optionLayout;
      }
      if (typeof incomingStyle.questionFontSizePt === 'number') {
        nextState.fontSizePt = incomingStyle.questionFontSizePt;
      }
      if (typeof incomingStyle.optionFontSizePt === 'number') {
        nextState.optionFontSizePt = incomingStyle.optionFontSizePt;
      }
      nextState.customStyle = {
        ...nextState.customStyle,
        ...incomingStyle,
      };
      // If user explicitly asked to apply same formatting to all slides, clear conflicting per-slide overrides
      if (
        response.summary.toLowerCase().includes('all slides') &&
        Object.keys(nextState.slideOverrides).length > 0
      ) {
        nextState.slideOverrides = {};
      }
    } else if (
      effectiveScope.type === 'current-slide' ||
      effectiveScope.type === 'slide-range'
    ) {
      const start =
        effectiveScope.type === 'current-slide'
          ? effectiveScope.slideIndex
          : Math.max(1, effectiveScope.fromSlide);
      const end =
        effectiveScope.type === 'current-slide'
          ? effectiveScope.slideIndex
          : Math.min(ctx.totalSlides, Math.max(start, effectiveScope.toSlide));

      for (let sIdx = start; sIdx <= end; sIdx++) {
        const existing = nextState.slideOverrides[sIdx] ?? {};
        const mergedStyle: SlideCustomStyle = {
          ...(existing.customStyle ?? {}),
          ...incomingStyle,
        };
        if (patch.placementMode && !incomingStyle.customBox) {
          delete mergedStyle.customBox;
        }
        nextState.slideOverrides[sIdx] = {
          placementMode: patch.placementMode ?? existing.placementMode,
          optionLayout: patch.optionLayout ?? existing.optionLayout,
          customStyle: mergedStyle,
        };
      }
    } else if (effectiveScope.type === 'questions') {
      for (const qNum of effectiveScope.questionNumbers) {
        const existing = nextState.questionOverrides[qNum] ?? {};
        const mergedStyle: SlideCustomStyle = {
          ...(existing.customStyle ?? {}),
          ...incomingStyle,
        };
        if (patch.placementMode && !incomingStyle.customBox) {
          delete mergedStyle.customBox;
        }
        nextState.questionOverrides[qNum] = {
          placementMode: patch.placementMode ?? existing.placementMode,
          optionLayout: patch.optionLayout ?? existing.optionLayout,
          customStyle: mergedStyle,
        };
      }
    }
  }

  const hasContentEdit =
    Boolean(response.modifyQuestions) &&
    Array.isArray(response.updatedQuestions) &&
    response.updatedQuestions.length > 0;

  if (hasContentEdit) {
    pushOp(
      'Question Content',
      'Edit question text',
      `Updated ${response.updatedQuestions!.length} question(s) as explicitly requested`,
    );
  }

  const hasActualChanges = ops.length > 0;
  const scopeLabel = formatScopeLabel(effectiveScope);

  const verifiedSummary = hasActualChanges
    ? `${response.summary || `Applied ${ops.length} formatting change${ops.length === 1 ? '' : 's'}`} (${scopeLabel}).`
    : response.clarificationMessage ||
      'No concrete formatting operations were recognized from that instruction. Please specify the element and change (e.g., font size, color, alignment, spacing, or placement).';

  return {
    nextState,
    effectiveScope,
    appliedOperations: ops,
    hasActualChanges,
    verifiedSummary,
  };
}

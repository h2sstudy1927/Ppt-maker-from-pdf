import type {
  CommandTargetScope,
  OptionLabelStyle,
  PptCommandResponse,
  RelativeBoxOffset,
  SlideCustomStyle,
  TextBoxPlacementMode,
} from '../types';

const COLOR_MAP: Record<string, string> = {
  white: '#FFFFFF',
  black: '#000000',
  yellow: '#FACC15',
  gold: '#FFD700',
  amber: '#F59E0B',
  cyan: '#38BDF8',
  blue: '#60A5FA',
  sky: '#38BDF8',
  green: '#4ADE80',
  lime: '#A3E635',
  red: '#F87171',
  orange: '#FB923C',
  pink: '#F472B6',
  purple: '#C084FC',
  gray: '#D1D5DB',
  grey: '#D1D5DB',
};

const FONTS = [
  'Arial',
  'Calibri',
  'Times New Roman',
  'Georgia',
  'Verdana',
  'Tahoma',
  'Helvetica',
  'Cambria',
  'Segoe UI',
];

function extractColorAfterKeyword(
  lower: string,
  keywordPattern: RegExp,
): string | undefined {
  // Split into independent clauses so e.g. "make options yellow and question text white"
  // does not let a color in one clause bleed into another clause.
  const clauses = lower.split(/(?:[.;,]|\band\b|\bwhile\b)/i);
  const colorNames = Object.keys(COLOR_MAP).join('|');
  const colorTokenRe = new RegExp(`(#[0-9a-f]{6}|\\b(?:${colorNames})\\b)`, 'gi');

  for (const clause of clauses) {
    const kwMatch = clause.match(keywordPattern);
    if (!kwMatch || kwMatch.index === undefined) continue;

    const kwCenter = kwMatch.index + kwMatch[0].length / 2;
    let bestHex: string | undefined;
    let bestDistance = Number.POSITIVE_INFINITY;

    for (const match of clause.matchAll(colorTokenRe)) {
      if (match.index === undefined) continue;
      const token = match[1].toLowerCase();
      const hex = token.startsWith('#') ? token.toUpperCase() : COLOR_MAP[token];
      if (!hex) continue;
      const dist = Math.abs(match.index - kwCenter);
      if (dist < bestDistance) {
        bestDistance = dist;
        bestHex = hex;
      }
    }

    if (bestHex) return bestHex;
  }

  return undefined;
}

/**
 * Deterministic local parser used when deployed on a static-only host (such as GitHub Pages)
 * where the Express /api/ppt-command endpoint is unavailable. Parses multi-instruction commands,
 * scoped slide/question targets, relative pixel shifts, banner alignment, justify, headings,
 * option spacing, and detects ambiguous instructions honestly without faking success.
 */
export function parseLocalSlideCommand(
  prompt: string,
  context?: { currentSlideIndex?: number },
): PptCommandResponse {
  const lower = prompt.toLowerCase().trim();
  const patch: NonNullable<PptCommandResponse['settingsPatch']> = {};
  const customStyle: SlideCustomStyle = {};
  const relativeOffset: RelativeBoxOffset = {};
  const changes: string[] = [];

  // 1) Target Scope detection
  let targetScope: CommandTargetScope = { type: 'all' };
  const slideRangeMatch = lower.match(
    /\bslides?\s*(\d+)\s*(?:to|-|–|through)\s*(\d+)\b/i,
  );
  const onlyCurrentSlide =
    /\b(?:this|current|selected)\s+slide\b|\bonly\s+(?:on\s+)?this\s+slide\b/i.test(
      lower,
    );
  const singleTargetSlide = lower.match(
    /\b(?:on|for)\s+slide\s*(\d+)\b/i,
  );
  const specificQuestionsMatch = lower.match(
    /\b(?:for|on)\s+questions?\s+([\d,\s&and]+)\b/i,
  );

  if (/\ball\s+slides\b|\bevery\s+slide\b/i.test(lower)) {
    targetScope = { type: 'all' };
  } else if (slideRangeMatch) {
    const fromSlide = Math.max(1, Number(slideRangeMatch[1]));
    const toSlide = Math.max(fromSlide, Number(slideRangeMatch[2]));
    targetScope = { type: 'slide-range', fromSlide, toSlide };
  } else if (onlyCurrentSlide) {
    targetScope = {
      type: 'current-slide',
      slideIndex: Math.max(1, context?.currentSlideIndex ?? 1),
    };
  } else if (singleTargetSlide && !/\btemplate\s+slide\b/i.test(lower)) {
    const idx = Math.max(1, Number(singleTargetSlide[1]));
    targetScope = { type: 'slide-range', fromSlide: idx, toSlide: idx };
  } else if (specificQuestionsMatch) {
    const nums = Array.from(
      new Set(
        (specificQuestionsMatch[1].match(/\d+/g) ?? [])
          .map((n) => Number(n))
          .filter((n) => n >= 1),
      ),
    );
    if (nums.length > 0 && !/\bto\b|-|–/.test(specificQuestionsMatch[0])) {
      targetScope = { type: 'questions', questionNumbers: nums };
    }
  }

  // 2) Placement mode (including "keep left side empty for diagrams")
  if (
    /\bright[\s-]*half\b|\bright\s+side\b|\bteaching\s+board\b|\bkeep\s+(?:the\s+)?left\s+(?:side|half)\s+(?:empty|clear|blank)\b|\bleave\s+(?:the\s+)?left\s+(?:side|half)\s+(?:empty|clear|open)\b/i.test(
      lower,
    )
  ) {
    patch.placementMode = 'right-half';
    changes.push('right-half placement (left side clear)');
  } else if (
    /\bleft[\s-]*half\b|\bleft\s+side\b|\bkeep\s+(?:the\s+)?right\s+(?:side|half)\s+(?:empty|clear|blank)\b/i.test(
      lower,
    )
  ) {
    patch.placementMode = 'left-half';
    changes.push('left-half placement');
  } else if (/\bfull[\s-]*width\b|\bacross\s+slide\b|\bwide\b/i.test(lower)) {
    patch.placementMode = 'full-width';
    changes.push('full-width placement');
  } else if (/\btemplate\s+box\b|\boriginal\s+box\b/i.test(lower)) {
    patch.placementMode = 'template';
    changes.push('original template placeholder');
  }

  // 3) Relative pixel shifts & below-banner placement
  const downPxMatch = lower.match(
    /(?:move|shift|push|nudge)[^.,;]*?(\d{1,3})\s*(?:px|pixels?)\s*(?:down|downward|downwards|lower)/i,
  );
  const upPxMatch = lower.match(
    /(?:move|shift|push|nudge)[^.,;]*?(\d{1,3})\s*(?:px|pixels?)\s*(?:up|upward|upwards|higher)/i,
  );
  const rightPxMatch = lower.match(
    /(?:move|shift|push|nudge)[^.,;]*?(\d{1,3})\s*(?:px|pixels?)\s*(?:right|rightward)/i,
  );
  const leftPxMatch = lower.match(
    /(?:move|shift|push|nudge)[^.,;]*?(\d{1,3})\s*(?:px|pixels?)\s*(?:left|leftward)/i,
  );
  if (downPxMatch) {
    relativeOffset.offsetYPx = Number(downPxMatch[1]);
    changes.push(`move ${relativeOffset.offsetYPx}px downward`);
  } else if (upPxMatch) {
    relativeOffset.offsetYPx = -Number(upPxMatch[1]);
    changes.push(`move ${Math.abs(relativeOffset.offsetYPx)}px upward`);
  }
  if (rightPxMatch) {
    relativeOffset.offsetXPx = Number(rightPxMatch[1]);
    changes.push(`move ${relativeOffset.offsetXPx}px right`);
  } else if (leftPxMatch) {
    relativeOffset.offsetXPx = -Number(leftPxMatch[1]);
    changes.push(`move ${Math.abs(relativeOffset.offsetXPx)}px left`);
  }

  if (
    /\bbelow\s+(?:the\s+)?(?:existing\s+|top\s+)?(?:banner|header)\b|\bunder\s+(?:the\s+)?(?:top\s+)?banner\b/i.test(
      lower,
    )
  ) {
    relativeOffset.placeBelowBanner = true;
    changes.push('position below existing banner');
  }

  // Explicit percentage box coordinates
  const topMatch = lower.match(/\btop\s*(\d{1,2})\s*%/i);
  const heightMatch = lower.match(/\bheight\s*(\d{1,2})\s*%/i);
  const leftMatch = lower.match(/\bleft\s*(\d{1,2})\s*%/i);
  const widthMatch = lower.match(/\bwidth\s*(\d{1,2})\s*%/i);
  if (topMatch || heightMatch || leftMatch || widthMatch) {
    const baseMode: TextBoxPlacementMode = patch.placementMode ?? 'right-half';
    const defaults =
      baseMode === 'left-half'
        ? { xPct: 4, yPct: 11, wPct: 45, hPct: 76 }
        : baseMode === 'full-width'
          ? { xPct: 6, yPct: 12, wPct: 88, hPct: 74 }
          : { xPct: 50, yPct: 11, wPct: 47, hPct: 76 };

    customStyle.customBox = {
      xPct: leftMatch ? Number(leftMatch[1]) : defaults.xPct,
      yPct: topMatch ? Number(topMatch[1]) : defaults.yPct,
      wPct: widthMatch ? Number(widthMatch[1]) : defaults.wPct,
      hPct: heightMatch ? Number(heightMatch[1]) : defaults.hPct,
    };
    changes.push(
      `box coordinates (${customStyle.customBox.xPct}% left, ${customStyle.customBox.yPct}% top)`,
    );
  }

  // 4) Option layout
  if (/\b2[\s-]*col|\btwo[\s-]*col|\bgrid\b/i.test(lower)) {
    patch.optionLayout = 'grid';
    changes.push('2-column options');
  } else if (/\bstacked\b|\bvertical\b|\bone\s+per\s+line\b/i.test(lower)) {
    patch.optionLayout = 'stacked';
    changes.push('stacked (A)–(D) options');
  }

  // 5) Separate question & option font sizes
  const optPtMatch = lower.match(
    /(?:options?\s*(?:font\s*)?(?:size\s*)?(?:to\s*)?(\d{2})\s*(?:pt|px|point)|(\d{2})\s*(?:pt|px|point)\s*options?)/i,
  );
  if (optPtMatch) {
    const optPt = Math.max(11, Math.min(34, Number(optPtMatch[1] || optPtMatch[2])));
    patch.optionFontSizePt = optPt;
    customStyle.optionFontSizePt = optPt;
    changes.push(`${optPt}pt option font`);
  }

  const qPtMatch = lower.match(
    /(?:(?:question|stem)\s*(?:font\s*)?(?:size\s*)?(?:to\s*)?(\d{2})\s*(?:pt|px|point)|(\d{2})\s*(?:pt|px|point)\s*(?:question|stem))/i,
  );
  if (qPtMatch) {
    const qPt = Math.max(12, Math.min(40, Number(qPtMatch[1] || qPtMatch[2])));
    patch.fontSizePt = qPt;
    customStyle.questionFontSizePt = qPt;
    changes.push(`${qPt}pt question font`);
  } else {
    const genericPtMatch = lower.match(
      /(?:font(?:\s+size)?|size|arial|calibri|georgia|verdana|times\s+new\s+roman|cambria)[^.,;]{0,20}?(\d{2})\s*(?:pt|point)\b|\b(\d{2})\s*(?:pt|point)\s*(?:bold|italic|arial|calibri|font)?/i,
    );
    if (genericPtMatch && !optPtMatch && !/paragraph\s+spacing|option\s+(?:gap|spacing)/i.test(genericPtMatch[0])) {
      const val = Number(genericPtMatch[1] || genericPtMatch[2]);
      if (val >= 12 && val <= 40) {
        patch.fontSizePt = val;
        customStyle.questionFontSizePt = val;
        changes.push(`${val}pt question font`);
      }
    }
  }

  // 6) Font family
  for (const font of FONTS) {
    if (lower.includes(font.toLowerCase())) {
      customStyle.fontFamily = font;
      changes.push(`${font} font`);
      break;
    }
  }

  // 7) Colors
  const optionColor = extractColorAfterKeyword(lower, /\boptions?\b/);
  if (optionColor) {
    customStyle.optionColorHex = optionColor;
    changes.push(`option color ${optionColor}`);
  }
  const stemColor = extractColorAfterKeyword(
    lower,
    /\b(?:question|stem|text)\b/,
  );
  if (stemColor) {
    customStyle.textColorHex = stemColor;
    changes.push(`question color ${stemColor}`);
  } else if (!optionColor) {
    const anyHex = prompt.match(/#[0-9A-Fa-f]{6}/);
    if (anyHex) {
      customStyle.textColorHex = anyHex[0].toUpperCase();
      changes.push(`text color ${customStyle.textColorHex}`);
    }
  }

  // 8) Bold & italic
  if (/\bbold\s+(?:the\s+)?(?:question|stem)\b|\b(?:question|stem)[^.,;]*?\bbold\b/i.test(lower)) {
    customStyle.boldStem = true;
    changes.push('bold question stem');
  } else if (/\bbold\s+(?:the\s+)?options?\b|\boptions?[^.,;]*?\bbold\b/i.test(lower)) {
    customStyle.boldOptions = true;
    changes.push('bold options');
  } else if (/\bnot\s+bold\b|\bunbold\b|\bregular\s+weight\b/i.test(lower)) {
    customStyle.boldStem = false;
    changes.push('regular question weight');
  } else if (/\bbold\b/i.test(lower)) {
    customStyle.boldStem = true;
    changes.push('bold question stem');
  }

  if (/\bitalic\s+(?:the\s+)?options?\b|\boptions?\s+italic\b/i.test(lower)) {
    customStyle.italicOptions = true;
    changes.push('italic options');
  } else if (/\bitalic\b/i.test(lower)) {
    customStyle.italicStem = true;
    changes.push('italic question stem');
  }

  // 9) Alignment (including justify without forced justification!)
  if (/\bjustif(?:y|ied|ication)\b/i.test(lower)) {
    customStyle.align = 'justify';
    changes.push('justified paragraphs (no forced justification)');
  } else if (/\bcenter[\s-]*align|\bcentered\b/i.test(lower)) {
    customStyle.align = 'center';
    changes.push('center alignment');
  } else if (/\bright[\s-]*align/i.test(lower)) {
    customStyle.align = 'right';
    changes.push('right alignment');
  } else if (/\bleft[\s-]*align/i.test(lower)) {
    customStyle.align = 'left';
    changes.push('left alignment');
  }

  if (/\bvertically\s+center|\bvertical(?:ly)?\s+middle\b|\bmiddle\s+align/i.test(lower)) {
    customStyle.verticalAlign = 'middle';
    changes.push('middle vertical align');
  } else if (/\bbottom\s+align/i.test(lower)) {
    customStyle.verticalAlign = 'bottom';
    changes.push('bottom vertical align');
  } else if (/\btop\s+align/i.test(lower)) {
    customStyle.verticalAlign = 'top';
    changes.push('top vertical align');
  }

  // 10) Line spacing, paragraph spacing, and option gap control
  const spacingPctMatch = lower.match(/line\s*spacing[^\d]*(\d{3})\s*%/i);
  const spacingMultMatch = lower.match(/(\d(?:\.\d{1,2})?)x\s*(?:line\s*)?spacing/i);
  if (spacingPctMatch) {
    customStyle.lineSpacingPct = Number(spacingPctMatch[1]);
    changes.push(`${customStyle.lineSpacingPct}% line spacing`);
  } else if (spacingMultMatch) {
    customStyle.lineSpacingPct = Math.round(Number(spacingMultMatch[1]) * 100);
    changes.push(`${customStyle.lineSpacingPct}% line spacing`);
  }

  const paraMatch = lower.match(
    /(?:add|set)?\s*(\d{1,2})\s*(?:pt|point)?\s*paragraph\s*spacing|paragraph\s*spacing[^\d]*(\d{1,2})\s*(?:pt|point)?/i,
  );
  if (paraMatch) {
    const pt = Math.max(0, Math.min(24, Number(paraMatch[1] || paraMatch[2])));
    customStyle.paragraphSpacingPt = pt;
    changes.push(`${pt}pt paragraph spacing`);
  }

  const optGapExplicit = lower.match(
    /(?:option\s*(?:gap|spacing)[^\d]*(\d{1,2})\s*(?:pt)?|(\d{1,2})\s*pt\s*(?:gap|spacing)\s*between\s*options)/i,
  );
  if (optGapExplicit) {
    const pt = Math.max(
      0,
      Math.min(20, Number(optGapExplicit[1] || optGapExplicit[2])),
    );
    customStyle.optionSpacingPt = pt;
    changes.push(`${pt}pt option spacing`);
  } else if (
    /\breduce\b.*\b(?:gaps?|spacing)\b.*\boptions?\b|\btighten\b.*\boptions?\b|\bless\s+(?:gap|space)\s+between\s+options?\b/i.test(
      lower,
    )
  ) {
    customStyle.optionSpacingPt = 2;
    changes.push('tightened option spacing to 2pt');
  }

  const marginMatch = lower.match(/margin[s]?[^\d]*(\d{1,2})\s*(?:pt)?/i);
  if (marginMatch) {
    const m = Math.max(0, Math.min(36, Number(marginMatch[1])));
    customStyle.marginLeftPt = m;
    customStyle.marginRightPt = m;
    customStyle.marginTopPt = m;
    customStyle.marginBottomPt = m;
    changes.push(`${m}pt box margins`);
  }

  // 11) Headings above questions & numbering preservation
  if (/\bremove\b.*\bheading\b|\bno\s+heading\b/i.test(lower)) {
    customStyle.questionHeading = '';
    changes.push('removed question heading');
  } else if (/\badd\s+(?:a\s+)?heading\b|\bheading\s+above\s+(?:every|each)\s+question\b/i.test(lower)) {
    const quotedHeading = prompt.match(/["']([^"']{2,48})["']/);
    customStyle.questionHeading = quotedHeading ? quotedHeading[1] : 'Question {n}';
    changes.push(`question heading "${customStyle.questionHeading}"`);
  }

  if (/\bmaintain\s+original\s+(?:question\s+)?numbering\b|\bkeep\s+original\s+(?:question\s+)?numbers?\b/i.test(lower)) {
    customStyle.maintainOriginalNumbering = true;
    patch.maintainOriginalNumbering = true;
    changes.push('maintain original question numbering');
  } else if (/\brenumber\s+sequentially\b|\bsequential\s+numbering\b/i.test(lower)) {
    customStyle.maintainOriginalNumbering = false;
    patch.maintainOriginalNumbering = false;
    changes.push('sequential numbering from 1');
  }

  if (/\bpreserve\b.*\b(?:logo|image|watermark|banner)/i.test(lower)) {
    customStyle.preserveTemplateElements = true;
    changes.push('locked logos, images, banners & watermarks');
  }

  // 12) Question prefix & option label style
  if (/question\s*\{?n\}?\s*:/i.test(lower) || /question\s+1:/i.test(lower)) {
    customStyle.questionPrefix = 'Question {n}: ';
    changes.push('"Question 1:" prefix');
  } else if (/\bq\.?\s*\{?n\}?\./i.test(lower) || /\bq\.?1\./i.test(lower)) {
    customStyle.questionPrefix = 'Q{n}. ';
    changes.push('"Q1." prefix');
  }

  let optStyle: OptionLabelStyle | undefined;
  if (/\(a\)/.test(prompt)) optStyle = 'paren-lower';
  else if (/\bA\.\s/.test(prompt)) optStyle = 'dot-upper';
  else if (/\ba\.\s/.test(prompt)) optStyle = 'dot-lower';
  else if (/\(A\)/.test(prompt)) optStyle = 'paren-upper';
  if (optStyle) {
    customStyle.optionStyle = optStyle;
    changes.push(`option label style ${optStyle}`);
  }

  // 13) Bulk slide generation
  const qPerSlideMatch = lower.match(/\b([123])\s+questions?\s+per\s+slide\b/i);
  if (qPerSlideMatch) {
    patch.questionsPerSlide = Number(qPerSlideMatch[1]) as 1 | 2 | 3;
    changes.push(`${patch.questionsPerSlide} questions per slide`);
  }
  if (/\bsection\s+slides?\b|\badd\s+section\b/i.test(lower)) {
    patch.includeSectionSlides = true;
    changes.push('section divider slides');
  }
  if (/\banswer\s*(?:key\s*)?slides?\b/i.test(lower)) {
    patch.includeAnswerSlides = true;
    changes.push('answer key slides');
  }
  if (/\bexplanation\s+slides?\b|\bsolution\s+slides?\b/i.test(lower)) {
    patch.includeExplanationSlides = true;
    changes.push('explanation slides');
  }
  if (/\bslide\s+number/i.test(lower)) {
    patch.customSlideNumbering = true;
    const startMatch = lower.match(/start(?:ing)?\s*(?:at|from)?\s*(\d+)/i);
    if (startMatch) {
      patch.slideNumberStart = Math.max(1, Number(startMatch[1]));
    }
    changes.push('custom slide numbering');
  }

  // 14) Question range (only when explicitly specifying a range like Q1 to Q10)
  const rangeMatch = lower.match(/(?:questions?|q\.?)\s*(\d+)\s*(?:to|-|–)\s*(\d+)/i);
  if (rangeMatch && targetScope.type === 'all') {
    patch.fromNum = Number(rangeMatch[1]);
    patch.toNum = Number(rangeMatch[2]);
    changes.push(`question range Q${patch.fromNum}–Q${patch.toNum}`);
  }

  // Template slide index
  const tplSlideMatch = lower.match(/\btemplate\s+slide\s*(\d+)\b/i);
  if (tplSlideMatch) {
    patch.selectedSlideIdx = Number(tplSlideMatch[1]);
    changes.push(`template slide ${patch.selectedSlideIdx}`);
  }

  if (Object.keys(customStyle).length > 0) {
    patch.customStyle = customStyle;
  }

  const hasRelative = Object.keys(relativeOffset).length > 0;
  const autoDownload = /\bdownload\b|\bexport\b|\bgenerate\s+(?:the\s+)?ppt/i.test(
    lower,
  );

  // Ambiguity detection: NEVER pretend an instruction succeeded if nothing concrete matched!
  if (changes.length === 0 && !autoDownload) {
    return {
      summary:
        'Your instruction is too general to apply safely. Please specify what to change — for example: font & size ("Arial 24pt bold"), colors ("yellow options, white question"), placement ("right half", "below banner", "move 20px downward"), alignment ("justify"), spacing ("10pt paragraph spacing"), or slide scope ("on slide 2").',
      ambiguous: true,
      clarificationMessage:
        'Could not map your instruction to a specific formatting operation. Please include concrete details such as font size, color, placement, alignment, spacing, heading, or target slides.',
      sourceEngine: 'local',
      targetScope,
      preservesTemplateElements: true,
      preservesQuestionWording: true,
      modifyQuestions: false,
    };
  }

  return {
    summary:
      changes.length > 0
        ? `Planned changes: ${changes.join(', ')}.`
        : 'Ready to export the PowerPoint presentation.',
    ambiguous: false,
    autoDownload,
    sourceEngine: 'local',
    targetScope,
    relativeOffset: hasRelative ? relativeOffset : undefined,
    preservesTemplateElements: true,
    preservesQuestionWording: true,
    settingsPatch: patch,
    modifyQuestions: false,
  };
}

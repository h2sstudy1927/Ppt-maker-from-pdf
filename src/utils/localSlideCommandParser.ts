import type {
  OptionLabelStyle,
  PptCommandResponse,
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
  const hexMatch = lower.match(
    new RegExp(`${keywordPattern.source}[^.,;]*?(#[0-9a-f]{6})`, 'i'),
  );
  if (hexMatch) return hexMatch[1].toUpperCase();

  for (const [name, hex] of Object.entries(COLOR_MAP)) {
    const before = new RegExp(`\\b${name}\\b[^.,;]*?${keywordPattern.source}`, 'i');
    const after = new RegExp(`${keywordPattern.source}[^.,;]*?\\b${name}\\b`, 'i');
    if (before.test(lower) || after.test(lower)) {
      return hex;
    }
  }
  return undefined;
}

/**
 * Deterministic local parser used ONLY when the app is deployed on a static-only
 * host (such as GitHub Pages) where the Express /api/ppt-command route does not exist.
 */
export function parseLocalSlideCommand(prompt: string): PptCommandResponse {
  const lower = prompt.toLowerCase();
  const patch: NonNullable<PptCommandResponse['settingsPatch']> = {};
  const customStyle: SlideCustomStyle = {};
  const changes: string[] = [];

  // Placement mode
  if (/\bright[\s-]*half\b|\bright\s+side\b|\bteaching\s+board\b/i.test(lower)) {
    patch.placementMode = 'right-half';
    changes.push('right-half placement');
  } else if (/\bleft[\s-]*half\b|\bleft\s+side\b/i.test(lower)) {
    patch.placementMode = 'left-half';
    changes.push('left-half placement');
  } else if (/\bfull[\s-]*width\b|\bacross\s+slide\b|\bwide\b/i.test(lower)) {
    patch.placementMode = 'full-width';
    changes.push('full-width placement');
  } else if (/\btemplate\s+box\b|\boriginal\s+box\b/i.test(lower)) {
    patch.placementMode = 'template';
    changes.push('original template box');
  }

  // Custom vertical / position adjustments
  const topMatch = lower.match(/top\s*(\d{1,2})\s*%/i);
  const heightMatch = lower.match(/height\s*(\d{1,2})\s*%/i);
  const leftMatch = lower.match(/left\s*(\d{1,2})\s*%/i);
  const widthMatch = lower.match(/width\s*(\d{1,2})\s*%/i);
  if (
    topMatch ||
    heightMatch ||
    leftMatch ||
    widthMatch ||
    /\bpush\b.*\blower\b|\bmove\b.*\b(lower|down)\b|\bbelow\s+(?:the\s+)?top\s+banner\b/i.test(
      lower,
    )
  ) {
    const baseMode: TextBoxPlacementMode = patch.placementMode ?? 'right-half';
    const defaults =
      baseMode === 'left-half'
        ? { xPct: 4, yPct: 11, wPct: 45, hPct: 76 }
        : baseMode === 'full-width'
          ? { xPct: 6, yPct: 12, wPct: 88, hPct: 74 }
          : { xPct: 50, yPct: 11, wPct: 47, hPct: 76 };

    customStyle.customBox = {
      xPct: leftMatch ? Number(leftMatch[1]) : defaults.xPct,
      yPct: topMatch ? Number(topMatch[1]) : 16,
      wPct: widthMatch ? Number(widthMatch[1]) : defaults.wPct,
      hPct: heightMatch ? Number(heightMatch[1]) : 70,
    };
    changes.push(
      `box position (${customStyle.customBox.xPct}% left, ${customStyle.customBox.yPct}% top)`,
    );
  }

  // Option layout
  if (/\b2[\s-]*col|\btwo[\s-]*col|\bgrid\b/i.test(lower)) {
    patch.optionLayout = 'grid';
    changes.push('2-column options');
  } else if (/\bstacked\b|\bvertical\b|\bone\s+per\s+line\b/i.test(lower)) {
    patch.optionLayout = 'stacked';
    changes.push('stacked (A)–(D) options');
  }

  // Font size
  const ptMatch = lower.match(/(\d{2})\s*(?:pt|px|point)/i);
  if (ptMatch) {
    const pt = Math.max(10, Math.min(36, Number(ptMatch[1])));
    patch.fontSizePt = pt;
    changes.push(`${pt}pt font`);
  }

  // Font family
  for (const font of FONTS) {
    if (lower.includes(font.toLowerCase())) {
      customStyle.fontFamily = font;
      changes.push(`${font} font`);
      break;
    }
  }

  // Colors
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

  // Bold flags
  if (/\bbold\s+(?:the\s+)?(?:question|stem)\b|\b(?:question|stem)\s+bold\b/i.test(lower)) {
    customStyle.boldStem = true;
    changes.push('bold question stem');
  } else if (/\bbold\s+(?:the\s+)?options?\b/i.test(lower)) {
    customStyle.boldOptions = true;
    changes.push('bold options');
  } else if (/\bbold\b/i.test(lower)) {
    customStyle.boldStem = true;
    changes.push('bold stem');
  }

  // Alignment
  if (/\bcenter[\s-]*align|\bcentered\b/i.test(lower)) {
    customStyle.align = 'center';
    changes.push('center alignment');
  } else if (/\bright[\s-]*align/i.test(lower)) {
    customStyle.align = 'right';
    changes.push('right alignment');
  } else if (/\bleft[\s-]*align/i.test(lower)) {
    customStyle.align = 'left';
    changes.push('left alignment');
  }

  // Line spacing
  const spacingPctMatch = lower.match(/line\s*spacing[^\d]*(\d{3})\s*%/i);
  const spacingMultMatch = lower.match(/(\d(?:\.\d{1,2})?)x\s*(?:line\s*)?spacing/i);
  if (spacingPctMatch) {
    customStyle.lineSpacingPct = Number(spacingPctMatch[1]);
    changes.push(`${customStyle.lineSpacingPct}% line spacing`);
  } else if (spacingMultMatch) {
    customStyle.lineSpacingPct = Math.round(Number(spacingMultMatch[1]) * 100);
    changes.push(`${customStyle.lineSpacingPct}% line spacing`);
  }

  // Question prefix
  if (/question\s*\{?n\}?\s*:/i.test(lower) || /question\s+1:/i.test(lower)) {
    customStyle.questionPrefix = 'Question {n}: ';
    changes.push('"Question 1:" prefix');
  } else if (/\bq\.?\s*\{?n\}?\./i.test(lower) || /\bq\.?1\./i.test(lower)) {
    customStyle.questionPrefix = 'Q{n}. ';
    changes.push('"Q1." prefix');
  }

  // Option label style
  let optStyle: OptionLabelStyle | undefined;
  if (/\(a\)/.test(prompt)) optStyle = 'paren-lower';
  else if (/\bA\.\s/.test(prompt)) optStyle = 'dot-upper';
  else if (/\ba\.\s/.test(prompt)) optStyle = 'dot-lower';
  else if (/\(A\)/.test(prompt)) optStyle = 'paren-upper';
  if (optStyle) {
    customStyle.optionStyle = optStyle;
  }

  // Question range
  const rangeMatch = lower.match(/(?:questions?|q\.?)\s*(\d+)\s*(?:to|-|–)\s*(\d+)/i);
  if (rangeMatch) {
    patch.fromNum = Number(rangeMatch[1]);
    patch.toNum = Number(rangeMatch[2]);
    changes.push(`range Q${patch.fromNum}–Q${patch.toNum}`);
  }

  // Slide index
  const slideMatch = lower.match(/\bslide\s*(\d+)\b/i);
  if (slideMatch) {
    patch.selectedSlideIdx = Number(slideMatch[1]);
    changes.push(`template slide ${patch.selectedSlideIdx}`);
  }

  if (Object.keys(customStyle).length > 0) {
    patch.customStyle = customStyle;
  }

  const autoDownload = /\bdownload\b|\bexport\b|\bgenerate\s+(?:the\s+)?ppt/i.test(
    lower,
  );

  return {
    summary:
      changes.length > 0
        ? `Applied locally: ${changes.join(', ')}.`
        : 'Applied local layout settings. (Note: AI text rewriting requires running the Node server; layout & styling commands work directly on GitHub Pages.)',
    autoDownload,
    settingsPatch: patch,
    modifyQuestions: false,
  };
}

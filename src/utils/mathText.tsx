import type { ReactNode } from 'react';

export const SUP_TO_ASCII: Record<string, string> = {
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
  'ᵃ': 'a',
  'ᵇ': 'b',
  'ᶜ': 'c',
  'ᵈ': 'd',
  'ᵉ': 'e',
  'ᶠ': 'f',
  'ᵍ': 'g',
  'ʰ': 'h',
  'ⁱ': 'i',
  'ʲ': 'j',
  'ᵏ': 'k',
  'ˡ': 'l',
  'ᵐ': 'm',
  'ⁿ': 'n',
  'ᵒ': 'o',
  'ᵖ': 'p',
  'ʳ': 'r',
  'ˢ': 's',
  'ᵗ': 't',
  'ᵘ': 'u',
  'ᵛ': 'v',
  'ʷ': 'w',
  'ˣ': 'x',
  'ʸ': 'y',
  'ᶻ': 'z',
};

export const SUB_TO_ASCII: Record<string, string> = {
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
  '₊': '+',
  '₋': '-',
  '₌': '=',
  '₍': '(',
  '₎': ')',
  'ₐ': 'a',
  'ₑ': 'e',
  'ₕ': 'h',
  'ᵢ': 'i',
  'ⱼ': 'j',
  'ₖ': 'k',
  'ₗ': 'l',
  'ₘ': 'm',
  'ₙ': 'n',
  'ₒ': 'o',
  'ₚ': 'p',
  'ᵣ': 'r',
  'ₛ': 's',
  'ₜ': 't',
  'ᵤ': 'u',
  'ᵥ': 'v',
  'ₓ': 'x',
};

export const ASCII_TO_SUP: Record<string, string> = Object.fromEntries(
  Object.entries(SUP_TO_ASCII).map(([k, v]) => [v, k]),
);

export const ASCII_TO_SUB: Record<string, string> = Object.fromEntries(
  Object.entries(SUB_TO_ASCII).map(([k, v]) => [v, k]),
);

export function toSuperscriptUnicode(text: string): string {
  return Array.from(text)
    .map((ch) => ASCII_TO_SUP[ch] ?? ch)
    .join('');
}

export function toSubscriptUnicode(text: string): string {
  return Array.from(text)
    .map((ch) => ASCII_TO_SUB[ch] ?? ch)
    .join('');
}

export interface ScriptSegment {
  text: string;
  mode: 'normal' | 'sup' | 'sub';
}

export function splitScriptSegments(input: string): ScriptSegment[] {
  const segments: ScriptSegment[] = [];
  let buf = '';
  let mode: 'normal' | 'sup' | 'sub' = 'normal';

  const flush = () => {
    if (!buf) return;
    segments.push({ text: buf, mode });
    buf = '';
  };

  for (const ch of input) {
    if (SUP_TO_ASCII[ch]) {
      if (mode !== 'sup') {
        flush();
        mode = 'sup';
      }
      buf += SUP_TO_ASCII[ch];
    } else if (SUB_TO_ASCII[ch]) {
      if (mode !== 'sub') {
        flush();
        mode = 'sub';
      }
      buf += SUB_TO_ASCII[ch];
    } else {
      if (mode !== 'normal') {
        flush();
        mode = 'normal';
      }
      buf += ch;
    }
  }
  flush();
  return segments;
}

export function renderScriptedText(input: string): ReactNode[] {
  return splitScriptSegments(input).map((seg, idx) => {
    if (seg.mode === 'sup') {
      return (
        <sup key={idx} className="text-[0.72em] leading-none align-super">
          {seg.text}
        </sup>
      );
    }
    if (seg.mode === 'sub') {
      return (
        <sub key={idx} className="text-[0.72em] leading-none align-sub">
          {seg.text}
        </sub>
      );
    }
    return <span key={idx}>{seg.text}</span>;
  });
}

/**
 * Extracts notable mathematical expressions (integrals, roots, fractions,
 * powers, Greek equations, matrices, geometry) from text for QC inspection.
 */
export function detectMathExpressions(text: string): string[] {
  if (!text) return [];
  const found = new Set<string>();
  const patterns: RegExp[] = [
    // Integrals & derivatives
    /(?:∫|∬|∮|d\/d[a-z]|∂\/∂[a-z]|lim)[^,.;\n]{1,48}/gi,
    // Square/cube/nth roots
    /(?:∛|∜|√)\s*(?:\([^)]+\)|[a-zA-Z0-9²³⁴⁵⁶⁷⁸⁹₀-₉.+*/-]+(?:\s*[+\-]\s*[a-zA-Z0-9²³⁴⁵⁶⁷⁸⁹]+)*)/g,
    // Matrices / determinants
    /\|[^|\n]{3,40}\||\[\s*[-+a-zA-Z0-9.,;\s]{3,48}\s*\]/g,
    // Equations / expressions with Greek letters, powers, fractions, or geometry symbols
    /(?:[a-zA-Zα-ωΑ-ΩΔΣΩ∠△⊥∥]+\s*[=≤≥≠≈±×÷]\s*[^,.;\n]{1,36})/g,
    // Powers / fractions like 1165 × 2⁸ / 3¹⁰ or ML² / 12
    /(?:[A-Za-z0-9()]+[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻ⁿⁱ₀₁₂₃₄₅₆₇₈₉]+(?:\s*[\/×÷+\-]\s*[A-Za-z0-9()⁰¹²³⁴⁵⁶⁷⁸⁹₀₁₂₃₄₅₆₇₈₉]+)*)/g,
    // Explicit numeric/algebraic fractions like 5120/3⁹ or (x+1)/(x-1)
    /(?:\([^)]+\)\s*\/\s*\([^)]+\)|\b\d+\s*\/\s*\d+[⁰¹²³⁴⁵⁶⁷⁸⁹]*\b)/g,
  ];

  for (const regex of patterns) {
    const matches = text.match(regex);
    if (!matches) continue;
    for (const m of matches) {
      const trimmed = m.trim();
      if (trimmed.length >= 2 && trimmed.length <= 64) {
        found.add(trimmed);
      }
      if (found.size >= 8) break;
    }
    if (found.size >= 8) break;
  }

  return Array.from(found);
}

/**
 * Flags potentially malformed or OCR-uncertain mathematical expressions
 * without silently modifying the original text.
 */
export function detectUncertainMath(text: string): string[] {
  if (!text) return [];
  const issues: string[] = [];

  // Unbalanced parentheses / brackets around math operators
  const openParen = (text.match(/\(/g) ?? []).length;
  const closeParen = (text.match(/\)/g) ?? []).length;
  if (openParen !== closeParen) {
    issues.push(`Unmatched parentheses (${openParen} "(" vs ${closeParen} ")")`);
  }

  const openBrack = (text.match(/\[/g) ?? []).length;
  const closeBrack = (text.match(/\]/g) ?? []).length;
  if (openBrack !== closeBrack) {
    issues.push(`Unmatched brackets (${openBrack} "[" vs ${closeBrack} "]")`);
  }

  // Incomplete fractions (e.g. "5 / " or "/ 12" with missing numerator/denominator)
  const brokenFrac = text.match(/(?:^|\s)\/\s*[A-Za-z0-9]+|[A-Za-z0-9]+\s*\/(?:\s*$|\s*[,;.)])/g);
  if (brokenFrac) {
    issues.push(`Incomplete fraction token: "${brokenFrac[0].trim()}"`);
  }

  // Dangling root / integral / summation symbols with no operand
  const danglingOp = text.match(/(?:√|∛|∫|∑|∏|∂)\s*(?:$|[.,;)])/g);
  if (danglingOp) {
    issues.push(`Missing operand after "${danglingOp[0].trim()}"`);
  }

  // Raw caret or underscore math artifacts that may need visual verification
  const caretSub = text.match(/[A-Za-z0-9]\^[A-Za-z0-9({]|[A-Za-z]_[A-Za-z0-9({]/g);
  if (caretSub) {
    issues.push(`Raw ASCII exponent/subscript notation: "${caretSub[0]}"`);
  }

  // Common OCR letter/number confusion inside equations (e.g., l/2 or O² instead of 0)
  const ocrConfusion = text.match(/\b[lI]\s*\/\s*\d+\b|\bO[²³⁴⁵⁶⁷⁸⁹]\b/g);
  if (ocrConfusion) {
    issues.push(`Possible OCR digit/letter ambiguity: "${ocrConfusion[0]}"`);
  }

  return issues;
}

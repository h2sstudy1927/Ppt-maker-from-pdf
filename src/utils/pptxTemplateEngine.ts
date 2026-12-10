import JSZip from 'jszip';
import type {
  BulkGenerationConfig,
  CustomBoxRect,
  ExtractedQuestion,
  OptionLayoutMode,
  PptxTemplate,
  SlideCustomStyle,
  SlideElementRole,
  SlideOverridePatch,
  SlidePlaceholderMapping,
  TemplateSlide,
  TemplateSlideElement,
  TemplateSlideImage,
  TemplateTextBox,
  TextAlignMode,
  TextBoxPlacementMode,
  VerticalAlignMode,
} from '../types';
import { splitScriptSegments } from './mathText';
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
  formatOptionTag,
  formatQuestionPrefix,
  getPresetPlacementBox,
  isLightBackgroundHex,
  resolveSafeTextColorHex,
  type SlideLineSpec,
} from './slideDeckEngine';
import { resolveEffectiveSlideConfig } from './slideCommandEngine';

export { formatOptionTag, formatQuestionPrefix };

const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';

const MIME_BY_EXT: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  bmp: 'image/bmp',
};

function findFirstByLocalName(
  root: Element | Document,
  localName: string,
): Element | null {
  const list = root.getElementsByTagNameNS('*', localName);
  return list.length > 0 ? list[0] : null;
}

function findAllByLocalName(
  root: Element | Document,
  localName: string,
): Element[] {
  return Array.from(root.getElementsByTagNameNS('*', localName));
}

function resolveZipPath(baseDir: string, relativeTarget: string): string {
  if (relativeTarget.startsWith('/')) {
    return relativeTarget.replace(/^\/+/, '');
  }
  const parts = baseDir.split('/').filter(Boolean);
  for (const seg of relativeTarget.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') {
      parts.pop();
    } else {
      parts.push(seg);
    }
  }
  return parts.join('/');
}

async function parseRelsMap(
  zip: JSZip,
  relsPath: string,
): Promise<Map<string, { target: string; type: string }>> {
  const map = new Map<string, { target: string; type: string }>();
  const relsXml = await zip.file(relsPath)?.async('string');
  if (!relsXml) return map;
  const doc = new DOMParser().parseFromString(relsXml, 'application/xml');
  for (const rel of findAllByLocalName(doc, 'Relationship')) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    const type = rel.getAttribute('Type') ?? '';
    if (id && target) {
      map.set(id, { target, type });
    }
  }
  return map;
}

async function getMediaDataUrl(
  zip: JSZip,
  zipPath: string,
  cache: Map<string, string>,
): Promise<string | null> {
  if (cache.has(zipPath)) return cache.get(zipPath)!;
  const entry = zip.file(zipPath);
  if (!entry) return null;
  const ext = zipPath.split('.').pop()?.toLowerCase() ?? 'png';
  const mime = MIME_BY_EXT[ext];
  if (!mime) return null;
  const base64 = await entry.async('base64');
  const url = `data:${mime};base64,${base64}`;
  cache.set(zipPath, url);
  return url;
}

async function parseThemeColorMap(zip: JSZip): Promise<Map<string, string>> {
  const map = new Map<string, string>();
  const themeEntry = Object.keys(zip.files).find((k) =>
    /^ppt\/theme\/theme\d*\.xml$/i.test(k),
  );
  if (!themeEntry) return map;
  const themeXml = await zip.file(themeEntry)?.async('string');
  if (!themeXml) return map;

  const doc = new DOMParser().parseFromString(themeXml, 'application/xml');
  const clrScheme = findFirstByLocalName(doc, 'clrScheme');
  if (!clrScheme) return map;

  for (const child of Array.from(clrScheme.children)) {
    const key = child.localName;
    const srgb = findFirstByLocalName(child, 'srgbClr');
    const sys = findFirstByLocalName(child, 'sysClr');
    const val =
      srgb?.getAttribute('val') ??
      sys?.getAttribute('lastClr') ??
      undefined;
    if (val && /^[0-9A-Fa-f]{6}$/.test(val)) {
      map.set(key, `#${val.toUpperCase()}`);
    }
  }
  return map;
}

function extractColorHex(
  el: Element | null,
  themeColors?: Map<string, string>,
): string | undefined {
  if (!el) return undefined;
  const srgb = findFirstByLocalName(el, 'srgbClr');
  if (srgb) {
    const val = srgb.getAttribute('val');
    if (val && /^[0-9A-Fa-f]{6}$/.test(val)) return `#${val.toUpperCase()}`;
  }
  const scheme = findFirstByLocalName(el, 'schemeClr');
  if (scheme) {
    const val = scheme.getAttribute('val');
    if (val && themeColors) {
      const mappedKey =
        val === 'bg1'
          ? 'lt1'
          : val === 'tx1'
            ? 'dk1'
            : val === 'bg2'
              ? 'lt2'
              : val === 'tx2'
                ? 'dk2'
                : val;
      const fromTheme = themeColors.get(mappedKey) ?? themeColors.get(val);
      if (fromTheme) return fromTheme;
    }
    if (val === 'bg1' || val === 'lt1') return '#FFFFFF';
    if (val === 'tx1' || val === 'dk1') return '#111111';
    if (val === 'bg2' || val === 'lt2') return '#F5F5F5';
    if (val === 'tx2' || val === 'dk2') return '#222222';
  }
  return undefined;
}

function extractBgHexFromDoc(
  doc: Document,
  themeColors?: Map<string, string>,
): string | undefined {
  const bg = findFirstByLocalName(doc, 'bg');
  if (!bg) return undefined;
  // If background uses an image fill (<a:blipFill>), solid color is not authoritative
  if (findFirstByLocalName(bg, 'blipFill')) return undefined;
  const solidFill = findFirstByLocalName(bg, 'solidFill');
  if (solidFill) return extractColorHex(solidFill, themeColors);
  const gradFill = findFirstByLocalName(bg, 'gradFill');
  if (gradFill) {
    const firstStop = findFirstByLocalName(gradFill, 'gs');
    const c = extractColorHex(firstStop, themeColors);
    if (c) return c;
  }
  const bgRef = findFirstByLocalName(bg, 'bgRef');
  if (bgRef) return extractColorHex(bgRef, themeColors);
  return undefined;
}

/**
 * Checks if a slide has a full-bleed background rectangle shape (common in custom coaching/dark templates
 * where a black rectangle is placed behind text instead of using <p:bg>).
 */
function extractFullBleedShapeBgHex(
  doc: Document,
  slideW: number,
  slideH: number,
  themeColors?: Map<string, string>,
): string | undefined {
  for (const sp of findAllByLocalName(doc, 'sp')) {
    const xfrm = findFirstByLocalName(sp, 'xfrm');
    if (!xfrm) continue;
    const ext = findFirstByLocalName(xfrm, 'ext');
    const cx = Number(ext?.getAttribute('cx') ?? 0);
    const cy = Number(ext?.getAttribute('cy') ?? 0);
    if (cx >= slideW * 0.85 && cy >= slideH * 0.85) {
      const spPr = findFirstByLocalName(sp, 'spPr');
      const solidFill = spPr ? findFirstByLocalName(spPr, 'solidFill') : null;
      const hex = extractColorHex(solidFill, themeColors);
      if (hex) return hex;
    }
  }
  return undefined;
}

function classifyPictureRole(params: {
  name: string;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  isBackground?: boolean;
  hasAlphaTransparency?: boolean;
  placeholderType?: string;
}): SlideElementRole {
  const {
    name,
    xPct,
    yPct,
    wPct,
    hPct,
    isBackground,
    hasAlphaTransparency,
    placeholderType,
  } = params;
  const lower = name.toLowerCase();

  if (placeholderType === 'pic') return 'image';
  if (isBackground || lower.includes('watermark') || hasAlphaTransparency) {
    return 'watermark';
  }
  if (lower.includes('logo') || lower.includes('brand') || lower.includes('badge')) {
    return 'logo';
  }
  if (yPct <= 8 && wPct >= 55 && hPct <= 20) return 'header';
  if (yPct >= 80 && wPct >= 55 && hPct <= 22) return 'footer';
  if (wPct >= 88 && hPct >= 88) return 'watermark';

  const isNearCorner =
    (xPct <= 15 || xPct + wPct >= 85) && (yPct <= 18 || yPct + hPct >= 82);
  if (isNearCorner && wPct <= 26 && hPct <= 24) return 'logo';

  // Centered medium/large graphic inside body is often a watermark
  const centerX = xPct + wPct / 2;
  const centerY = yPct + hPct / 2;
  if (
    Math.abs(centerX - 50) < 16 &&
    Math.abs(centerY - 50) < 16 &&
    wPct >= 25 &&
    hPct >= 25
  ) {
    return 'watermark';
  }

  return 'image';
}

async function extractImagesFromPart(params: {
  zip: JSZip;
  partDoc: Document;
  partDir: string;
  rels: Map<string, { target: string; type: string }>;
  slideW: number;
  slideH: number;
  mediaCache: Map<string, string>;
  elementsOut?: TemplateSlideElement[];
  sourceLabel?: string;
}): Promise<TemplateSlideImage[]> {
  const {
    zip,
    partDoc,
    partDir,
    rels,
    slideW,
    slideH,
    mediaCache,
    elementsOut,
    sourceLabel,
  } = params;
  const images: TemplateSlideImage[] = [];

  // 1) Background blipFill (<p:bg> -> <a:blip r:embed="..."/>)
  const bg = findFirstByLocalName(partDoc, 'bg');
  if (bg) {
    const blip = findFirstByLocalName(bg, 'blip');
    const rId =
      blip?.getAttributeNS(NS_R, 'embed') ?? blip?.getAttribute('r:embed');
    if (rId && rels.has(rId)) {
      const targetPath = resolveZipPath(partDir, rels.get(rId)!.target);
      const src = await getMediaDataUrl(zip, targetPath, mediaCache);
      if (src) {
        images.push({
          src,
          xPct: 0,
          yPct: 0,
          wPct: 100,
          hPct: 100,
          isBackground: true,
          role: 'watermark',
          name: `${sourceLabel ?? 'Slide'} Background`,
        });
      }
    }
  }

  // 2) Picture shapes (<p:pic>)
  const picList = findAllByLocalName(partDoc, 'pic');
  for (let pIdx = 0; pIdx < picList.length; pIdx++) {
    const pic = picList[pIdx];
    const blip = findFirstByLocalName(pic, 'blip');
    const rId =
      blip?.getAttributeNS(NS_R, 'embed') ?? blip?.getAttribute('r:embed');
    if (!rId || !rels.has(rId)) continue;
    const targetPath = resolveZipPath(partDir, rels.get(rId)!.target);
    const src = await getMediaDataUrl(zip, targetPath, mediaCache);
    if (!src) continue;

    const cNvPr = findFirstByLocalName(pic, 'cNvPr');
    const picName = cNvPr?.getAttribute('name') || `Picture ${pIdx + 1}`;
    const ph = findFirstByLocalName(pic, 'ph');
    const placeholderType = ph?.getAttribute('type') || undefined;
    const alphaMod = findFirstByLocalName(pic, 'alphaModFix');
    const amt = Number(alphaMod?.getAttribute('amt') ?? 100000);
    const hasAlphaTransparency = Boolean(alphaMod) && amt < 92000;

    const xfrm = findFirstByLocalName(pic, 'xfrm');
    const off = xfrm ? findFirstByLocalName(xfrm, 'off') : null;
    const ext = xfrm ? findFirstByLocalName(xfrm, 'ext') : null;
    const x = Number(off?.getAttribute('x') ?? 0);
    const y = Number(off?.getAttribute('y') ?? 0);
    const cx = Number(ext?.getAttribute('cx') ?? slideW);
    const cy = Number(ext?.getAttribute('cy') ?? slideH);

    const xPct = (x / slideW) * 100;
    const yPct = (y / slideH) * 100;
    const wPct = (cx / slideW) * 100;
    const hPct = (cy / slideH) * 100;

    const role = classifyPictureRole({
      name: picName,
      xPct,
      yPct,
      wPct,
      hPct,
      hasAlphaTransparency,
      placeholderType,
    });

    images.push({
      src,
      xPct,
      yPct,
      wPct,
      hPct,
      role,
      name: picName,
    });

    if (elementsOut) {
      elementsOut.push({
        id: `pic-${sourceLabel ?? 's'}-${pIdx}`,
        shapeIndex: pIdx,
        kind: 'picture',
        role,
        name: picName,
        placeholderType,
        xPct: Math.max(0, Math.min(100, xPct)),
        yPct: Math.max(0, Math.min(100, yPct)),
        wPct: Math.max(1, Math.min(100, wPct)),
        hPct: Math.max(1, Math.min(100, hPct)),
        protected: role !== 'image',
      });
    }
  }

  return images;
}

function classifyTextBoxRole(params: {
  name: string;
  placeholderType?: string;
  sampleText: string;
  yPct: number;
  wPct: number;
  hPct: number;
  fontSizePt?: number;
}): SlideElementRole {
  const { name, placeholderType, sampleText, yPct, wPct, hPct, fontSizePt } =
    params;
  const lowerName = name.toLowerCase();
  const ph = (placeholderType ?? '').toLowerCase();

  if (ph === 'pic') return 'image';
  if (ph === 'hdr') return 'header';
  if (ph === 'ftr' || ph === 'sldnum' || ph === 'dt') return 'footer';
  if (ph === 'title' || ph === 'ctrtitle' || ph === 'subtitle') return 'title';

  if (lowerName.includes('header') || (yPct < 9 && hPct <= 14)) return 'header';
  if (
    lowerName.includes('footer') ||
    lowerName.includes('slide number') ||
    (yPct > 85 && hPct <= 14)
  ) {
    return 'footer';
  }
  if (lowerName.includes('watermark')) return 'watermark';
  if (lowerName.includes('logo')) return 'logo';
  if (lowerName.includes('image') || lowerName.includes('diagram') || lowerName.includes('figure')) {
    return 'image';
  }
  if (lowerName.includes('option') || lowerName.includes('choice')) {
    return 'options';
  }
  if (lowerName.includes('question') || lowerName.includes('stem')) {
    return 'question';
  }
  if (lowerName.includes('title') && yPct < 25 && hPct <= 22) {
    return 'title';
  }

  const looksOnlyOptions =
    /^\s*(?:\(A\)|A[\.\)])/i.test(sampleText) &&
    /(?:\(B\)|B[\.\)])/i.test(sampleText) &&
    !/^(?:Q\.?\s*\d|\d+[\.\)])/i.test(sampleText);
  if (looksOnlyOptions) return 'options';

  if (
    yPct < 18 &&
    hPct <= 18 &&
    wPct >= 35 &&
    ((fontSizePt ?? 0) >= 24 || sampleText.length < 70) &&
    !/(?:Q\.?\s*\d|\(A\))/i.test(sampleText)
  ) {
    return 'title';
  }

  return 'question';
}

function analyzeSlideShapes(
  slideDoc: Document,
  slideW: number,
  slideH: number,
): {
  textBoxes: TemplateTextBox[];
  shapeElements: TemplateSlideElement[];
} {
  const textBoxes: TemplateTextBox[] = [];
  const shapeElements: TemplateSlideElement[] = [];
  const spList = findAllByLocalName(slideDoc, 'sp');

  spList.forEach((sp, shapeIndex) => {
    const cNvPr = findFirstByLocalName(sp, 'cNvPr');
    const name = cNvPr?.getAttribute('name') || `Shape ${shapeIndex + 1}`;
    const ph = findFirstByLocalName(sp, 'ph');
    const placeholderType = ph?.getAttribute('type') || undefined;

    const spPr = findFirstByLocalName(sp, 'spPr');
    const xfrm = spPr ? findFirstByLocalName(spPr, 'xfrm') : null;
    const off = xfrm ? findFirstByLocalName(xfrm, 'off') : null;
    const ext = xfrm ? findFirstByLocalName(xfrm, 'ext') : null;

    const x = Number(off?.getAttribute('x') ?? Math.round(slideW * 0.08));
    const y = Number(ext ? off?.getAttribute('y') ?? 0 : Math.round(slideH * 0.14));
    const cx = Number(ext?.getAttribute('cx') ?? Math.round(slideW * 0.84));
    const cy = Number(ext?.getAttribute('cy') ?? Math.round(slideH * 0.7));

    const xPct = Math.max(0, Math.min(96, (x / slideW) * 100));
    const yPct = Math.max(0, Math.min(94, (y / slideH) * 100));
    const wPct = Math.max(4, Math.min(100, (cx / slideW) * 100));
    const hPct = Math.max(3, Math.min(100, (cy / slideH) * 100));

    const txBody = findFirstByLocalName(sp, 'txBody');
    const sampleText = txBody
      ? findAllByLocalName(txBody, 'p')
          .map((p) =>
            findAllByLocalName(p, 't')
              .map((t) => t.textContent ?? '')
              .join(''),
          )
          .filter(Boolean)
          .join(' ')
          .trim()
      : '';

    const cNvSpPr = findFirstByLocalName(sp, 'cNvSpPr');
    const isTxBox = cNvSpPr?.getAttribute('txBox') === '1';

    // Non-text pure decorative shapes (bars, cards, dividers)
    if (!txBody || (!isTxBox && !placeholderType && !sampleText)) {
      const role: SlideElementRole =
        placeholderType === 'pic'
          ? 'image'
          : yPct < 10 && wPct > 55 && hPct <= 16
            ? 'header'
            : yPct > 84 && wPct > 55 && hPct <= 16
              ? 'footer'
              : 'decorative';
      shapeElements.push({
        id: `sp-${shapeIndex}`,
        shapeIndex,
        kind: 'shape',
        role,
        name,
        placeholderType,
        xPct,
        yPct,
        wPct,
        hPct,
        protected: role !== 'image',
      });
      return;
    }

    const firstRPr =
      findFirstByLocalName(txBody, 'rPr') ??
      findFirstByLocalName(txBody, 'defRPr');
    const szAttr = firstRPr?.getAttribute('sz');
    const fontSizePt = szAttr ? Math.round(Number(szAttr) / 100) : undefined;
    const latin = firstRPr ? findFirstByLocalName(firstRPr, 'latin') : null;
    const fontFamily = latin?.getAttribute('typeface') || undefined;
    const solidFill = firstRPr
      ? findFirstByLocalName(firstRPr, 'solidFill')
      : null;
    const colorHex = extractColorHex(solidFill);
    const bold = firstRPr?.getAttribute('b') === '1';
    const italic = firstRPr?.getAttribute('i') === '1';

    const firstPPr = findFirstByLocalName(txBody, 'pPr');
    const algn = firstPPr?.getAttribute('algn');
    const align: 'left' | 'center' | 'right' =
      algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left';

    const role = classifyTextBoxRole({
      name,
      placeholderType,
      sampleText,
      yPct,
      wPct,
      hPct,
      fontSizePt,
    });

    textBoxes.push({
      id: `tb-${shapeIndex}`,
      shapeIndex,
      name,
      sampleText: sampleText.slice(0, 140),
      xPct,
      yPct,
      wPct,
      hPct,
      fontSizePt,
      fontFamily,
      colorHex,
      bold,
      italic,
      align,
      role,
      placeholderType,
    });

    shapeElements.push({
      id: `tb-${shapeIndex}`,
      shapeIndex,
      kind: 'textbox',
      role,
      name,
      placeholderType,
      sampleText: sampleText.slice(0, 80),
      xPct,
      yPct,
      wPct,
      hPct,
      protected: role === 'header' || role === 'footer' || role === 'logo' || role === 'watermark',
    });
  });

  return { textBoxes, shapeElements };
}

function buildSuggestedMapping(
  textBoxes: TemplateTextBox[],
  elements: TemplateSlideElement[],
): {
  defaultTextBoxIndex?: number;
  suggestedMapping: SlidePlaceholderMapping;
  safeContentZone: CustomBoxRect;
} {
  const titleBox = textBoxes.find((b) => b.role === 'title');
  const optionsBox = textBoxes.find((b) => b.role === 'options');
  const imageEl = elements.find((e) => e.role === 'image');

  // Choose primary question box: prefer largest non-header/footer/title box or one with question hints
  let bestQ: TemplateTextBox | undefined;
  let bestScore = -10000;
  for (const box of textBoxes) {
    if (box.role === 'header' || box.role === 'footer') continue;
    const area = box.wPct * box.hPct;
    const hasQuestionHints =
      /(?:^|\s)(?:Q\.?\s*\d|\d+\.|question|\(A\)|\(B\))/i.test(box.sampleText);
    let score = area;
    if (box.role === 'question') score += 2000;
    if (hasQuestionHints) score += 4000;
    if (box.role === 'title') score -= 1800;
    if (box.role === 'options') score -= 1200;

    if (score > bestScore) {
      bestScore = score;
      bestQ = box;
    }
  }

  // Compute safe content zone avoiding detected top headers and bottom footers
  let safeTop = 9;
  let safeBottom = 91;
  for (const el of elements) {
    if (el.role === 'header' && el.yPct + el.hPct < 35) {
      safeTop = Math.max(safeTop, Math.ceil(el.yPct + el.hPct + 1.5));
    }
    if (el.role === 'footer' && el.yPct > 65) {
      safeBottom = Math.min(safeBottom, Math.floor(el.yPct - 1.5));
    }
  }
  const safeContentZone: CustomBoxRect = {
    xPct: 3,
    yPct: Math.min(26, safeTop),
    wPct: 94,
    hPct: Math.max(48, safeBottom - Math.min(26, safeTop)),
  };

  return {
    defaultTextBoxIndex: bestQ?.shapeIndex,
    suggestedMapping: {
      titleBoxIndex:
        titleBox && titleBox.shapeIndex !== bestQ?.shapeIndex
          ? titleBox.shapeIndex
          : undefined,
      questionBoxIndex: bestQ?.shapeIndex,
      optionsBoxIndex:
        optionsBox && optionsBox.shapeIndex !== bestQ?.shapeIndex
          ? optionsBox.shapeIndex
          : undefined,
      imageBoxIndex: imageEl?.shapeIndex,
    },
    safeContentZone,
  };
}

/**
 * Inspects an uploaded .pptx file deeply: preserves raw binary buffer,
 * extracts slide order, backgrounds, banners/logos/watermarks, and classifies
 * every shape & placeholder into structured academic layout roles.
 */
export async function inspectUploadedPptxTemplate(
  file: File,
): Promise<PptxTemplate> {
  const rawBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(rawBuffer);

  const presXml = await zip.file('ppt/presentation.xml')?.async('string');
  const presRels = await parseRelsMap(zip, 'ppt/_rels/presentation.xml.rels');

  let slideW = 12192000; // 16:9 default (13.333 in)
  let slideH = 6858000; // 7.5 in
  const orderedSlidePaths: string[] = [];

  if (presXml) {
    const presDoc = new DOMParser().parseFromString(presXml, 'application/xml');
    const sldSz = findFirstByLocalName(presDoc, 'sldSz');
    if (sldSz) {
      const cx = Number(sldSz.getAttribute('cx'));
      const cy = Number(sldSz.getAttribute('cy'));
      if (cx > 0 && cy > 0) {
        slideW = cx;
        slideH = cy;
      }
    }

    for (const sldId of findAllByLocalName(presDoc, 'sldId')) {
      const rId =
        sldId.getAttributeNS(NS_R, 'id') ?? sldId.getAttribute('r:id');
      if (rId && presRels.has(rId)) {
        const target = resolveZipPath('ppt', presRels.get(rId)!.target);
        if (zip.file(target)) {
          orderedSlidePaths.push(target);
        }
      }
    }
  }

  if (orderedSlidePaths.length === 0) {
    const fallbackPaths = Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
      .sort((a, b) => {
        const na = parseInt(a.match(/\d+/)?.[0] ?? '0', 10);
        const nb = parseInt(b.match(/\d+/)?.[0] ?? '0', 10);
        return na - nb;
      });
    orderedSlidePaths.push(...fallbackPaths);
  }

  const themeColors = await parseThemeColorMap(zip);
  const mediaCache = new Map<string, string>();
  const slides: TemplateSlide[] = [];

  for (let i = 0; i < orderedSlidePaths.length; i++) {
    const xmlPath = orderedSlidePaths[i];
    const xmlStr = await zip.file(xmlPath)?.async('string');
    if (!xmlStr) continue;

    const slideDoc = new DOMParser().parseFromString(xmlStr, 'application/xml');
    const fileName = xmlPath.split('/').pop()!;
    const slideRelsPath = `ppt/slides/_rels/${fileName}.rels`;
    const slideRels = await parseRelsMap(zip, slideRelsPath);

    const slideOwnSolidBg =
      extractBgHexFromDoc(slideDoc, themeColors) ??
      extractFullBleedShapeBgHex(slideDoc, slideW, slideH, themeColors);
    let masterOrLayoutBg: string | undefined;
    const images: TemplateSlideImage[] = [];
    const elements: TemplateSlideElement[] = [];

    // Pull images & background from SlideMaster & SlideLayout
    for (const rel of slideRels.values()) {
      if (rel.type.endsWith('/slideLayout')) {
        const layoutPath = resolveZipPath('ppt/slides', rel.target);
        const layoutXml = await zip.file(layoutPath)?.async('string');
        if (layoutXml) {
          const layoutDoc = new DOMParser().parseFromString(
            layoutXml,
            'application/xml',
          );
          const layoutFile = layoutPath.split('/').pop()!;
          const layoutRels = await parseRelsMap(
            zip,
            `ppt/slideLayouts/_rels/${layoutFile}.rels`,
          );

          for (const lRel of layoutRels.values()) {
            if (lRel.type.endsWith('/slideMaster')) {
              const masterPath = resolveZipPath('ppt/slideLayouts', lRel.target);
              const masterXml = await zip.file(masterPath)?.async('string');
              if (masterXml) {
                const masterDoc = new DOMParser().parseFromString(
                  masterXml,
                  'application/xml',
                );
                const masterFile = masterPath.split('/').pop()!;
                const masterRels = await parseRelsMap(
                  zip,
                  `ppt/slideMasters/_rels/${masterFile}.rels`,
                );
                if (!masterOrLayoutBg) {
                  masterOrLayoutBg =
                    extractBgHexFromDoc(masterDoc, themeColors) ??
                    extractFullBleedShapeBgHex(
                      masterDoc,
                      slideW,
                      slideH,
                      themeColors,
                    );
                }
                images.push(
                  ...(await extractImagesFromPart({
                    zip,
                    partDoc: masterDoc,
                    partDir: 'ppt/slideMasters',
                    rels: masterRels,
                    slideW,
                    slideH,
                    mediaCache,
                    elementsOut: elements,
                    sourceLabel: 'Master',
                  })),
                );
              }
            }
          }

          const layoutSolid =
            extractBgHexFromDoc(layoutDoc, themeColors) ??
            extractFullBleedShapeBgHex(layoutDoc, slideW, slideH, themeColors);
          if (layoutSolid) masterOrLayoutBg = layoutSolid;
          images.push(
            ...(await extractImagesFromPart({
              zip,
              partDoc: layoutDoc,
              partDir: 'ppt/slideLayouts',
              rels: layoutRels,
              slideW,
              slideH,
              mediaCache,
              elementsOut: elements,
              sourceLabel: 'Layout',
            })),
          );
        }
      }
    }

    // Slide's own images
    images.push(
      ...(await extractImagesFromPart({
        zip,
        partDoc: slideDoc,
        partDir: 'ppt/slides',
        rels: slideRels,
        slideW,
        slideH,
        mediaCache,
        elementsOut: elements,
        sourceLabel: `Slide${i + 1}`,
      })),
    );

    const { textBoxes, shapeElements } = analyzeSlideShapes(
      slideDoc,
      slideW,
      slideH,
    );
    elements.push(...shapeElements);

    const { defaultTextBoxIndex, suggestedMapping, safeContentZone } =
      buildSuggestedMapping(textBoxes, elements);

    const hasFullBleedImage = images.some(
      (img) => img.isBackground || (img.wPct >= 85 && img.hPct >= 85),
    );
    const defaultBoxSampleColor = textBoxes.find(
      (tb) => tb.shapeIndex === defaultTextBoxIndex,
    )?.colorHex;

    // Resolve true effective background color:
    // Never let default SlideMaster white (#FFFFFF) override a full-bleed dark/black background image!
    let bgColorHex = slideOwnSolidBg;
    if (!bgColorHex) {
      if (hasFullBleedImage) {
        bgColorHex =
          defaultBoxSampleColor && !isLightBackgroundHex(defaultBoxSampleColor)
            ? '#FFFFFF'
            : '#000000';
      } else if (
        defaultBoxSampleColor &&
        isLightBackgroundHex(defaultBoxSampleColor) &&
        (!masterOrLayoutBg || isLightBackgroundHex(masterOrLayoutBg))
      ) {
        // Template placeholder explicitly uses light/white text -> slide visual canvas is dark
        bgColorHex = '#000000';
      } else {
        bgColorHex = masterOrLayoutBg ?? '#000000';
      }
    }

    const previewSnippet =
      textBoxes.find((tb) => tb.shapeIndex === defaultTextBoxIndex)
        ?.sampleText || '';
    const shortTag = previewSnippet
      ? previewSnippet.slice(0, 14).trim()
      : textBoxes.length > 0
        ? 'Template'
        : 'Master Board';

    slides.push({
      index: i + 1,
      xmlPath,
      label: `Slide ${i + 1} · ${shortTag}`,
      kind: textBoxes.length > 0 ? 'qa' : 'diagram',
      accentHex: '#094cb2',
      bgColorHex,
      images,
      textBoxes,
      elements,
      defaultTextBoxIndex,
      suggestedMapping,
      safeContentZone,
    });
  }

  const ratio = slideW / slideH;
  const aspect =
    Math.abs(ratio - 16 / 9) < 0.1
      ? '16:9 Widescreen'
      : Math.abs(ratio - 4 / 3) < 0.1
        ? '4:3 Standard'
        : `${ratio.toFixed(2)}:1 Custom`;

  return {
    id: `tpl-${Date.now()}`,
    fileName: file.name,
    slideCount: slides.length || 1,
    aspect,
    slideWidthEmu: slideW,
    slideHeightEmu: slideH,
    rawBuffer,
    isUploadedMaster: true,
    slides:
      slides.length > 0
        ? slides
        : [
            {
              index: 1,
              label: 'Slide 1 · Master',
              kind: 'qa',
              accentHex: '#094cb2',
              bgColorHex: '#000000',
              images: [],
              textBoxes: [],
              elements: [],
            },
          ],
  };
}

function normalizeHex6(hex?: string): string | undefined {
  if (!hex) return undefined;
  const clean = hex.replace('#', '').trim().toUpperCase();
  return /^[0-9A-F]{6}$/.test(clean) ? clean : undefined;
}

function verticalAlignToAnchor(v?: VerticalAlignMode): 't' | 'ctr' | 'b' {
  if (v === 'middle') return 'ctr';
  if (v === 'bottom') return 'b';
  return 't';
}

function applyBodyFormatting(params: {
  doc: Document;
  bodyPr: Element;
  customStyle?: SlideCustomStyle;
  autoFit: boolean;
}) {
  const { doc, bodyPr, customStyle, autoFit } = params;
  bodyPr.setAttribute('wrap', 'square');
  bodyPr.setAttribute('anchor', verticalAlignToAnchor(customStyle?.verticalAlign));

  const ptToEmu = (pt: number) => String(Math.max(0, Math.round(pt * 12700)));
  if (customStyle?.marginLeftPt !== undefined) {
    bodyPr.setAttribute('lIns', ptToEmu(customStyle.marginLeftPt));
  }
  if (customStyle?.marginRightPt !== undefined) {
    bodyPr.setAttribute('rIns', ptToEmu(customStyle.marginRightPt));
  }
  if (customStyle?.marginTopPt !== undefined) {
    bodyPr.setAttribute('tIns', ptToEmu(customStyle.marginTopPt));
  }
  if (customStyle?.marginBottomPt !== undefined) {
    bodyPr.setAttribute('bIns', ptToEmu(customStyle.marginBottomPt));
  }

  if (autoFit && !findFirstByLocalName(bodyPr, 'normAutofit')) {
    findAllByLocalName(bodyPr, 'noAutofit').forEach((n) => n.remove());
    findAllByLocalName(bodyPr, 'spAutoFit').forEach((n) => n.remove());
    bodyPr.appendChild(doc.createElementNS(NS_A, 'a:normAutofit'));
  }
}

function createParagraphEl(params: {
  doc: Document;
  text: string;
  templatePPr: Element | null;
  templateRPr: Element | null;
  fontSizeHundredths: number;
  fallbackColorHex: string;
  overrideColorHex?: string;
  overrideFontFamily?: string;
  overrideAlign?: TextAlignMode;
  lineSpacingPct?: number;
  paragraphSpacingPt?: number;
  bold?: boolean;
  italic?: boolean;
}): Element {
  const {
    doc,
    text,
    templatePPr,
    templateRPr,
    fontSizeHundredths,
    fallbackColorHex,
    overrideColorHex,
    overrideFontFamily,
    overrideAlign,
    lineSpacingPct,
    paragraphSpacingPt,
    bold,
    italic,
  } = params;

  const p = doc.createElementNS(NS_A, 'a:p');

  let pPr: Element;
  if (templatePPr) {
    pPr = templatePPr.cloneNode(true) as Element;
    for (const stripTag of [
      'buChar',
      'buAutoNum',
      'buBlip',
      'buNone',
      'defRPr',
      'spcBef',
      'spcAft',
      'lnSpc',
    ]) {
      findAllByLocalName(pPr, stripTag).forEach((el) => el.remove());
    }
    // Strip forced justification ('dist') or unintended alignment if no override is specified
    if (!overrideAlign) {
      pPr.setAttribute('algn', 'l');
    }
  } else {
    pPr = doc.createElementNS(NS_A, 'a:pPr');
    pPr.setAttribute('algn', 'l');
  }

  if (overrideAlign) {
    // 'just' = standard PowerPoint justification (left-aligned last line, never forced 'dist')
    pPr.setAttribute(
      'algn',
      overrideAlign === 'center'
        ? 'ctr'
        : overrideAlign === 'right'
          ? 'r'
          : overrideAlign === 'justify'
            ? 'just'
            : 'l',
    );
  }

  // Always suppress inherited master/layout bullets so options/questions stay clean
  pPr.setAttribute('marL', '0');
  pPr.setAttribute('indent', '0');

  const targetLineSpacing =
    lineSpacingPct && lineSpacingPct >= 80 && lineSpacingPct <= 250
      ? Math.round(lineSpacingPct * 1000)
      : DEFAULT_LINE_SPACING_PCT * 1000;

  const lnSpc = doc.createElementNS(NS_A, 'a:lnSpc');
  const spcPct = doc.createElementNS(NS_A, 'a:spcPct');
  spcPct.setAttribute('val', String(targetLineSpacing));
  lnSpc.appendChild(spcPct);
  pPr.appendChild(lnSpc);

  const spcBef = doc.createElementNS(NS_A, 'a:spcBef');
  const spcBefPts = doc.createElementNS(NS_A, 'a:spcPts');
  spcBefPts.setAttribute('val', '0');
  spcBef.appendChild(spcBefPts);
  pPr.appendChild(spcBef);

  if (paragraphSpacingPt !== undefined && paragraphSpacingPt >= 0) {
    const spcAft = doc.createElementNS(NS_A, 'a:spcAft');
    const spcPts = doc.createElementNS(NS_A, 'a:spcPts');
    spcPts.setAttribute('val', String(Math.round(paragraphSpacingPt * 100)));
    spcAft.appendChild(spcPts);
    pPr.appendChild(spcAft);
  }

  pPr.appendChild(doc.createElementNS(NS_A, 'a:buNone'));
  p.appendChild(pPr);

  // ALWAYS resolve an explicit 6-digit sRGB colour — NEVER rely on PowerPoint theme/placeholder inheritance!
  const resolvedColorHex =
    normalizeHex6(overrideColorHex) ??
    normalizeHex6(fallbackColorHex) ??
    'FFFFFF';
  const resolvedFont = overrideFontFamily?.trim() || DEFAULT_FONT_FAMILY;
  const isBold = Boolean(bold);
  const isItalic = Boolean(italic);

  const applyExplicitRunStyling = (targetRPr: Element) => {
    targetRPr.setAttribute('lang', 'en-US');
    targetRPr.setAttribute('sz', String(fontSizeHundredths));
    targetRPr.setAttribute('b', isBold ? '1' : '0');
    targetRPr.setAttribute('i', isItalic ? '1' : '0');
    targetRPr.setAttribute('dirty', '0');

    // Remove ALL inherited or conflicting fills before inserting explicit sRGB solidFill
    for (const fillTag of ['solidFill', 'noFill', 'gradFill', 'pattFill']) {
      findAllByLocalName(targetRPr, fillTag).forEach((el) => el.remove());
    }
    const solidFill = doc.createElementNS(NS_A, 'a:solidFill');
    const srgbClr = doc.createElementNS(NS_A, 'a:srgbClr');
    srgbClr.setAttribute('val', resolvedColorHex);
    solidFill.appendChild(srgbClr);
    targetRPr.insertBefore(solidFill, targetRPr.firstChild);

    // Explicitly set Latin, East Asian, and Complex Script font family so Arial/chosen font renders reliably
    for (const fontTag of ['latin', 'ea', 'cs']) {
      findAllByLocalName(targetRPr, fontTag).forEach((el) => el.remove());
    }
    const latin = doc.createElementNS(NS_A, 'a:latin');
    latin.setAttribute('typeface', resolvedFont);
    const ea = doc.createElementNS(NS_A, 'a:ea');
    ea.setAttribute('typeface', resolvedFont);
    const cs = doc.createElementNS(NS_A, 'a:cs');
    cs.setAttribute('typeface', resolvedFont);
    targetRPr.appendChild(latin);
    targetRPr.appendChild(ea);
    targetRPr.appendChild(cs);
  };

  const segments = splitScriptSegments(text);

  for (const seg of segments) {
    const r = doc.createElementNS(NS_A, 'a:r');
    const rPr: Element = templateRPr
      ? (templateRPr.cloneNode(true) as Element)
      : doc.createElementNS(NS_A, 'a:rPr');

    applyExplicitRunStyling(rPr);

    if (seg.mode === 'sup') {
      rPr.setAttribute('baseline', '30000');
    } else if (seg.mode === 'sub') {
      rPr.setAttribute('baseline', '-25000');
    } else {
      rPr.removeAttribute('baseline');
    }

    const t = doc.createElementNS(NS_A, 'a:t');
    t.textContent = seg.text;

    r.appendChild(rPr);
    r.appendChild(t);
    p.appendChild(r);
  }

  // Explicitly set <a:endParaRPr> so editing inside PowerPoint preserves exact white/configured colour & Arial font
  const endParaRPr = doc.createElementNS(NS_A, 'a:endParaRPr');
  applyExplicitRunStyling(endParaRPr);
  p.appendChild(endParaRPr);

  return p;
}

function buildInjectedTextBoxShape(params: {
  doc: Document;
  shapeId: number;
  name?: string;
  xEmu: number;
  yEmu: number;
  cxEmu: number;
  cyEmu: number;
  autoFit: boolean;
  customStyle?: SlideCustomStyle;
}): { sp: Element; txBody: Element } {
  const {
    doc,
    shapeId,
    name = 'Alexandria Question Box',
    xEmu,
    yEmu,
    cxEmu,
    cyEmu,
    autoFit,
    customStyle,
  } = params;
  const sp = doc.createElementNS(NS_P, 'p:sp');

  const nvSpPr = doc.createElementNS(NS_P, 'p:nvSpPr');
  const cNvPr = doc.createElementNS(NS_P, 'p:cNvPr');
  cNvPr.setAttribute('id', String(shapeId));
  cNvPr.setAttribute('name', name);
  const cNvSpPr = doc.createElementNS(NS_P, 'p:cNvSpPr');
  cNvSpPr.setAttribute('txBox', '1');
  const nvPr = doc.createElementNS(NS_P, 'p:nvPr');
  nvSpPr.appendChild(cNvPr);
  nvSpPr.appendChild(cNvSpPr);
  nvSpPr.appendChild(nvPr);

  const spPr = doc.createElementNS(NS_P, 'p:spPr');
  const xfrm = doc.createElementNS(NS_A, 'a:xfrm');
  const off = doc.createElementNS(NS_A, 'a:off');
  off.setAttribute('x', String(Math.round(xEmu)));
  off.setAttribute('y', String(Math.round(yEmu)));
  const ext = doc.createElementNS(NS_A, 'a:ext');
  ext.setAttribute('cx', String(Math.round(cxEmu)));
  ext.setAttribute('cy', String(Math.round(cyEmu)));
  xfrm.appendChild(off);
  xfrm.appendChild(ext);
  const prstGeom = doc.createElementNS(NS_A, 'a:prstGeom');
  prstGeom.setAttribute('prst', 'rect');
  prstGeom.appendChild(doc.createElementNS(NS_A, 'a:avLst'));
  const noFill = doc.createElementNS(NS_A, 'a:noFill');
  spPr.appendChild(xfrm);
  spPr.appendChild(prstGeom);
  spPr.appendChild(noFill);

  const txBody = doc.createElementNS(NS_P, 'p:txBody');
  const bodyPr = doc.createElementNS(NS_A, 'a:bodyPr');
  bodyPr.setAttribute('lIns', String(Math.round((customStyle?.marginLeftPt ?? 8) * 12700)));
  bodyPr.setAttribute('rIns', String(Math.round((customStyle?.marginRightPt ?? 8) * 12700)));
  bodyPr.setAttribute('tIns', String(Math.round((customStyle?.marginTopPt ?? 6) * 12700)));
  bodyPr.setAttribute('bIns', String(Math.round((customStyle?.marginBottomPt ?? 6) * 12700)));
  applyBodyFormatting({ doc, bodyPr, customStyle, autoFit });
  const lstStyle = doc.createElementNS(NS_A, 'a:lstStyle');
  txBody.appendChild(bodyPr);
  txBody.appendChild(lstStyle);

  sp.appendChild(nvSpPr);
  sp.appendChild(spPr);
  sp.appendChild(txBody);
  return { sp, txBody };
}

function getMaxShapeId(doc: Document): number {
  let maxShapeId = 10;
  for (const cNvPr of findAllByLocalName(doc, 'cNvPr')) {
    const idNum = Number(cNvPr.getAttribute('id') ?? 0);
    if (idNum > maxShapeId) maxShapeId = idNum;
  }
  return maxShapeId;
}

function appendSlideNumberBox(params: {
  doc: Document;
  slideW: number;
  slideH: number;
  displayText: string;
  fallbackColorHex: string;
  customStyle?: SlideCustomStyle;
}) {
  const { doc, slideW, slideH, displayText, fallbackColorHex, customStyle } =
    params;
  const spTree = findFirstByLocalName(doc, 'spTree');
  if (!spTree) return;
  const maxId = getMaxShapeId(doc);
  const injected = buildInjectedTextBoxShape({
    doc,
    shapeId: maxId + 1,
    name: 'Alexandria Slide Number',
    xEmu: slideW * 0.8,
    yEmu: slideH * 0.92,
    cxEmu: slideW * 0.17,
    cyEmu: slideH * 0.06,
    autoFit: false,
  });
  const pEl = createParagraphEl({
    doc,
    text: displayText,
    templatePPr: null,
    templateRPr: null,
    fontSizeHundredths: 1100,
    fallbackColorHex,
    overrideColorHex: customStyle?.textColorHex,
    overrideFontFamily: customStyle?.fontFamily,
    overrideAlign: 'right',
    bold: true,
  });
  injected.txBody.appendChild(pEl);
  spTree.appendChild(injected.sp);
}

function writeLinesIntoTextBody(params: {
  doc: Document;
  txBody: Element;
  lines: SlideLineSpec[];
  templatePPr: Element | null;
  templateRPr: Element | null;
  fittedQuestionPt: number;
  fittedOptionPt: number;
  fittedLineSpacingPct: number;
  fittedParagraphSpacingPt: number;
  fallbackTextColor: string;
  customStyle?: SlideCustomStyle;
}) {
  const {
    doc,
    txBody,
    lines,
    templatePPr,
    templateRPr,
    fittedQuestionPt,
    fittedOptionPt,
    fittedLineSpacingPct,
    fittedParagraphSpacingPt,
    fallbackTextColor,
    customStyle,
  } = params;

  lines.forEach((spec, idx) => {
    const isOpt = spec.kind === 'option' || spec.kind === 'body';
    const isMeta =
      spec.kind === 'passage' ||
      spec.kind === 'diagram' ||
      spec.kind === 'table';
    const pt =
      spec.kind === 'heading'
        ? Math.max(12, Math.round(fittedQuestionPt * 0.78))
        : isOpt
          ? fittedOptionPt
          : isMeta
            ? Math.max(12, Math.round(fittedOptionPt * 0.88))
            : fittedQuestionPt;
    const colorForLine =
      spec.kind === 'option'
        ? customStyle?.optionColorHex ?? customStyle?.textColorHex
        : customStyle?.textColorHex;
    const boldForLine =
      spec.kind === 'heading' || spec.kind === 'title'
        ? true
        : spec.kind === 'stem'
          ? customStyle?.boldStem
          : spec.kind === 'option'
            ? customStyle?.boldOptions
            : undefined;
    const italicForLine =
      spec.kind === 'stem' || spec.kind === 'title'
        ? customStyle?.italicStem
        : spec.kind === 'option'
          ? customStyle?.italicOptions
          : spec.kind === 'passage' || spec.kind === 'diagram'
            ? true
            : undefined;

    const lineGapPt =
      idx < lines.length - 1
        ? spec.kind === 'option' && customStyle?.optionSpacingPt !== undefined
          ? customStyle.optionSpacingPt
          : fittedParagraphSpacingPt
        : 0;

    // Never force-justify short options; keep justify cleanly on stem/passage paragraphs
    const alignForLine: TextAlignMode | undefined =
      customStyle?.align === 'justify' &&
      spec.kind !== 'stem' &&
      spec.kind !== 'passage' &&
      spec.kind !== 'body'
        ? 'left'
        : customStyle?.align;

    const pEl = createParagraphEl({
      doc,
      text: spec.text,
      templatePPr,
      templateRPr,
      fontSizeHundredths: Math.round(pt * 100),
      fallbackColorHex: fallbackTextColor,
      overrideColorHex: colorForLine,
      overrideFontFamily: customStyle?.fontFamily,
      overrideAlign: alignForLine,
      lineSpacingPct: fittedLineSpacingPct,
      paragraphSpacingPt: lineGapPt,
      bold: boldForLine,
      italic: italicForLine,
    });
    txBody.appendChild(pEl);
  });
}

/**
 * Generates an editable .pptx file by cloning the selected slide directly inside the
 * uploaded .pptx template ZIP archive — preserving 100% of theme, master layout,
 * backgrounds, logos, watermarks, banners, and decorative shapes.
 */
export async function generatePptxFromUploadedTemplate(params: {
  template: PptxTemplate;
  selectedSlideIndex: number;
  targetTextBoxIndex?: number;
  placeholderMapping?: SlidePlaceholderMapping;
  placementMode: TextBoxPlacementMode;
  optionLayout: OptionLayoutMode;
  customStyle?: SlideCustomStyle;
  slideOverrides?: Record<number, SlideOverridePatch>;
  questionOverrides?: Record<number, SlideOverridePatch>;
  questions: ExtractedQuestion[];
  subjectLabel?: string;
  fontSizePt: number;
  optionFontSizePt?: number;
  autoFit: boolean;
  includePassages: boolean;
  includeAnswerKeySlide?: boolean;
  bulkConfig?: BulkGenerationConfig;
  onProgress?: (current: number, total: number) => void;
}): Promise<Blob> {
  const {
    template,
    selectedSlideIndex,
    targetTextBoxIndex,
    placeholderMapping,
    placementMode,
    optionLayout,
    customStyle,
    slideOverrides,
    questionOverrides,
    questions,
    subjectLabel = 'Question Set',
    fontSizePt,
    optionFontSizePt,
    autoFit,
    includePassages,
    includeAnswerKeySlide,
    bulkConfig,
    onProgress,
  } = params;

  if (!template.rawBuffer) {
    throw new Error('Uploaded PPTX binary buffer is missing.');
  }

  const zip = await JSZip.loadAsync(template.rawBuffer);
  const slideMeta =
    template.slides.find((s) => s.index === selectedSlideIndex) ??
    template.slides[0];

  const sourceSlidePath = slideMeta?.xmlPath ?? 'ppt/slides/slide1.xml';
  const sourceSlideFile = sourceSlidePath.split('/').pop()!;
  const sourceRelsPath = `ppt/slides/_rels/${sourceSlideFile}.rels`;

  const sourceSlideXml = await zip.file(sourceSlidePath)?.async('string');
  if (!sourceSlideXml) {
    throw new Error(`Could not read ${sourceSlidePath} from template.`);
  }
  const sourceRelsXml = await zip.file(sourceRelsPath)?.async('string');

  const slideW = template.slideWidthEmu ?? 12192000;
  const slideH = template.slideHeightEmu ?? 6858000;
  const slideWidthPt = slideW / 12700;
  const slideHeightPt = slideH / 12700;

  const effectiveBulk: BulkGenerationConfig = {
    ...DEFAULT_BULK_CONFIG,
    ...bulkConfig,
    includeAnswerSlides:
      bulkConfig?.includeAnswerSlides ?? Boolean(includeAnswerKeySlide),
  };

  const deckPlan = buildSlideDeckPlan({
    questions,
    subjectLabel,
    bulkConfig: effectiveBulk,
    questionPrefix: customStyle?.questionPrefix,
  });

  const effectiveQuestionPt =
    customStyle?.questionFontSizePt ?? fontSizePt ?? DEFAULT_QUESTION_FONT_PT;
  const effectiveOptionPt =
    customStyle?.optionFontSizePt ??
    optionFontSizePt ??
    DEFAULT_OPTION_FONT_PT;
  const baseLineSpacingPct =
    customStyle?.lineSpacingPct ?? DEFAULT_LINE_SPACING_PCT;
  const baseParagraphSpacingPt =
    customStyle?.paragraphSpacingPt ?? DEFAULT_PARAGRAPH_SPACING_PT;
  const marginLeftPt = customStyle?.marginLeftPt ?? 8;
  const marginRightPt = customStyle?.marginRightPt ?? 8;
  const marginTopPt = customStyle?.marginTopPt ?? 6;
  const marginBottomPt = customStyle?.marginBottomPt ?? 6;

  // Clean slide rels (strip notesSlide / comments links to avoid broken part IDs)
  let cleanSlideRelsXml: string | null = null;
  if (sourceRelsXml) {
    const relsDoc = new DOMParser().parseFromString(
      sourceRelsXml,
      'application/xml',
    );
    for (const rel of findAllByLocalName(relsDoc, 'Relationship')) {
      const t = rel.getAttribute('Type') ?? '';
      if (t.endsWith('/notesSlide') || t.endsWith('/comments')) {
        rel.remove();
      }
    }
    cleanSlideRelsXml = new XMLSerializer().serializeToString(relsDoc);
  }

  // Remove old slide files and old slide rels from the zip
  for (const path of Object.keys(zip.files)) {
    if (
      /^ppt\/slides\/slide\d+\.xml$/i.test(path) ||
      /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(path)
    ) {
      zip.remove(path);
    }
  }

  const serializer = new XMLSerializer();
  const parser = new DOMParser();

  const hasFullBleedImageBg = (slideMeta?.images ?? []).some(
    (img) => img.isBackground || (img.wPct >= 85 && img.hPct >= 85),
  );
  const safeDefaultHex = resolveSafeTextColorHex({
    bgHex: slideMeta?.bgColorHex,
    hasFullBleedImageBg,
  });
  const fallbackTextColor = safeDefaultHex.replace('#', '').toUpperCase();

  const mappedQuestionIdx =
    placeholderMapping?.questionBoxIndex ?? targetTextBoxIndex;
  const mappedTitleIdx = placeholderMapping?.titleBoxIndex;
  const mappedOptionsIdx =
    placeholderMapping?.optionsBoxIndex !== undefined &&
    placeholderMapping.optionsBoxIndex !== mappedQuestionIdx
      ? placeholderMapping.optionsBoxIndex
      : undefined;

  const totalGeneratedSlides = Math.max(1, deckPlan.length);

  for (let i = 0; i < deckPlan.length; i++) {
    const planItem = deckPlan[i];
    const slideNum = i + 1;
    const slideDoc = parser.parseFromString(sourceSlideXml, 'application/xml');
    const spList = findAllByLocalName(slideDoc, 'sp');
    const spTree = findFirstByLocalName(slideDoc, 'spTree');

    if (planItem.kind === 'question') {
      const resolved = resolveEffectiveSlideConfig({
        slideIndex: planItem.slideIndex,
        questions: planItem.questions,
        basePlacementMode: placementMode,
        baseOptionLayout: optionLayout,
        baseCustomStyle: customStyle,
        slideOverrides,
        questionOverrides,
      });
      const slideStyle = resolved.customStyle;
      const slidePlacement = resolved.placementMode;
      const slideOptLayout = resolved.optionLayout;
      const slideQPt =
        slideStyle.questionFontSizePt ?? effectiveQuestionPt;
      const slideOPt =
        slideStyle.optionFontSizePt ?? effectiveOptionPt;
      const slideLineSpc = slideStyle.lineSpacingPct ?? baseLineSpacingPct;
      const slideParaSpc =
        slideStyle.paragraphSpacingPt ?? baseParagraphSpacingPt;
      const slideOptSpc = slideStyle.optionSpacingPt;
      const slideML = slideStyle.marginLeftPt ?? marginLeftPt;
      const slideMR = slideStyle.marginRightPt ?? marginRightPt;
      const slideMT = slideStyle.marginTopPt ?? marginTopPt;
      const slideMB = slideStyle.marginBottomPt ?? marginBottomPt;

      const { combined, stemOnly, optionsOnly } = buildQuestionSlideLines({
        questions: planItem.questions,
        optionLayout: slideOptLayout,
        includePassages,
        customStyle: slideStyle,
      });

      const hasCustomBox = Boolean(slideStyle.customBox);
      const useExistingBox =
        !hasCustomBox &&
        slidePlacement === 'template' &&
        mappedQuestionIdx !== undefined &&
        spList[mappedQuestionIdx] !== undefined;

      if (useExistingBox) {
        // 1) Optional mapped Title placeholder
        if (
          mappedTitleIdx !== undefined &&
          mappedTitleIdx !== mappedQuestionIdx &&
          spList[mappedTitleIdx]
        ) {
          const titleTx = findFirstByLocalName(spList[mappedTitleIdx], 'txBody');
          if (titleTx) {
            const tPPr = findFirstByLocalName(titleTx, 'pPr');
            const tRPr =
              findFirstByLocalName(titleTx, 'rPr') ??
              findFirstByLocalName(titleTx, 'defRPr');
            findAllByLocalName(titleTx, 'p').forEach((p) => p.remove());
            titleTx.appendChild(
              createParagraphEl({
                doc: slideDoc,
                text: planItem.subtitle || planItem.title,
                templatePPr: tPPr,
                templateRPr: tRPr,
                fontSizeHundredths: Math.round(Math.max(18, slideQPt) * 100),
                fallbackColorHex: fallbackTextColor,
                overrideColorHex: slideStyle.textColorHex,
                overrideFontFamily: slideStyle.fontFamily,
                bold: true,
              }),
            );
          }
        }

        // 2) Mapped Question placeholder
        const targetSp = spList[mappedQuestionIdx!];
        const txBody = findFirstByLocalName(targetSp, 'txBody')!;
        const templatePPr = findFirstByLocalName(txBody, 'pPr');
        const templateRPr =
          findFirstByLocalName(txBody, 'rPr') ??
          findFirstByLocalName(txBody, 'defRPr');
        const bodyPr = findFirstByLocalName(txBody, 'bodyPr');
        if (bodyPr) {
          applyBodyFormatting({
            doc: slideDoc,
            bodyPr,
            customStyle: slideStyle,
            autoFit,
          });
        }
        findAllByLocalName(txBody, 'p').forEach((p) => p.remove());

        const matchedMeta = slideMeta?.textBoxes?.find(
          (b) => b.shapeIndex === mappedQuestionIdx,
        );
        const qBoxRect: CustomBoxRect = matchedMeta
          ? {
              xPct: matchedMeta.xPct,
              yPct: matchedMeta.yPct,
              wPct: matchedMeta.wPct,
              hPct: matchedMeta.hPct,
            }
          : { xPct: 8, yPct: 14, wPct: 84, hPct: 70 };

        const hasSeparateOptionsBox =
          mappedOptionsIdx !== undefined && spList[mappedOptionsIdx] !== undefined;

        const mainFit = computeIntelligentTextFit({
          lines: hasSeparateOptionsBox ? stemOnly : combined,
          baseQuestionPt: slideQPt,
          baseOptionPt: slideOPt,
          baseLineSpacingPct: slideLineSpc,
          baseParagraphSpacingPt: slideParaSpc,
          baseOptionSpacingPt: slideOptSpc,
          marginLeftPt: slideML,
          marginRightPt: slideMR,
          marginTopPt: slideMT,
          marginBottomPt: slideMB,
          box: qBoxRect,
          safeZone: slideMeta?.safeContentZone,
          autoFit,
          allowBoxExpansion: false,
          boldStem: slideStyle.boldStem,
          boldOptions: slideStyle.boldOptions,
          slideWidthPt,
          slideHeightPt,
        });

        writeLinesIntoTextBody({
          doc: slideDoc,
          txBody,
          lines: hasSeparateOptionsBox ? stemOnly : combined,
          templatePPr,
          templateRPr,
          fittedQuestionPt: mainFit.fittedQuestionPt,
          fittedOptionPt: mainFit.fittedOptionPt,
          fittedLineSpacingPct: mainFit.fittedLineSpacingPct,
          fittedParagraphSpacingPt: mainFit.fittedParagraphSpacingPt,
          fallbackTextColor,
          customStyle: slideStyle,
        });

        // 3) Optional separate mapped Options placeholder
        if (hasSeparateOptionsBox) {
          const optSp = spList[mappedOptionsIdx!];
          const optTx = findFirstByLocalName(optSp, 'txBody');
          if (optTx) {
            const oPPr = findFirstByLocalName(optTx, 'pPr');
            const oRPr =
              findFirstByLocalName(optTx, 'rPr') ??
              findFirstByLocalName(optTx, 'defRPr');
            const optBodyPr = findFirstByLocalName(optTx, 'bodyPr');
            if (optBodyPr) {
              applyBodyFormatting({
                doc: slideDoc,
                bodyPr: optBodyPr,
                customStyle: slideStyle,
                autoFit,
              });
            }
            findAllByLocalName(optTx, 'p').forEach((p) => p.remove());

            const optMeta = slideMeta?.textBoxes?.find(
              (b) => b.shapeIndex === mappedOptionsIdx,
            );
            const optFit = computeIntelligentTextFit({
              lines: optionsOnly,
              baseQuestionPt: slideQPt,
              baseOptionPt: slideOPt,
              baseLineSpacingPct: slideLineSpc,
              baseParagraphSpacingPt: slideParaSpc,
              baseOptionSpacingPt: slideOptSpc,
              marginLeftPt: slideML,
              marginRightPt: slideMR,
              marginTopPt: slideMT,
              marginBottomPt: slideMB,
              box: optMeta
                ? {
                    xPct: optMeta.xPct,
                    yPct: optMeta.yPct,
                    wPct: optMeta.wPct,
                    hPct: optMeta.hPct,
                  }
                : { xPct: 8, yPct: 48, wPct: 84, hPct: 38 },
              safeZone: slideMeta?.safeContentZone,
              autoFit,
              allowBoxExpansion: false,
              boldStem: slideStyle.boldStem,
              boldOptions: slideStyle.boldOptions,
              slideWidthPt,
              slideHeightPt,
            });

            writeLinesIntoTextBody({
              doc: slideDoc,
              txBody: optTx,
              lines: optionsOnly,
              templatePPr: oPPr,
              templateRPr: oRPr,
              fittedQuestionPt: optFit.fittedQuestionPt,
              fittedOptionPt: optFit.fittedOptionPt,
              fittedLineSpacingPct: optFit.fittedLineSpacingPct,
              fittedParagraphSpacingPt: optFit.fittedParagraphSpacingPt,
              fallbackTextColor,
              customStyle: slideStyle,
            });
          }
        }
      } else {
        // Repositioned / Smartboard box mode — remove only the sample question/options placeholders (never protected elements!)
        let templatePPr: Element | null = null;
        let templateRPr: Element | null = null;
        if (
          mappedQuestionIdx !== undefined &&
          spList[mappedQuestionIdx] !== undefined
        ) {
          const oldTx = findFirstByLocalName(spList[mappedQuestionIdx], 'txBody');
          if (oldTx) {
            templatePPr = findFirstByLocalName(oldTx, 'pPr');
            templateRPr =
              findFirstByLocalName(oldTx, 'rPr') ??
              findFirstByLocalName(oldTx, 'defRPr');
          }
          spList[mappedQuestionIdx].remove();
        }
        if (
          mappedOptionsIdx !== undefined &&
          spList[mappedOptionsIdx] !== undefined
        ) {
          spList[mappedOptionsIdx].remove();
        }

        if (!spTree) {
          throw new Error('Template slide is missing <p:spTree>.');
        }

        const effectivePlacement: TextBoxPlacementMode =
          slidePlacement === 'template' ? 'right-half' : slidePlacement;
        const baseBox: CustomBoxRect = slideStyle.customBox
          ? {
              xPct: Math.max(0, Math.min(90, slideStyle.customBox.xPct)),
              yPct: Math.max(0, Math.min(90, slideStyle.customBox.yPct)),
              wPct: Math.max(10, Math.min(100, slideStyle.customBox.wPct)),
              hPct: Math.max(10, Math.min(100, slideStyle.customBox.hPct)),
            }
          : getPresetPlacementBox(effectivePlacement);

        const fit = computeIntelligentTextFit({
          lines: combined,
          baseQuestionPt: slideQPt,
          baseOptionPt: slideOPt,
          baseLineSpacingPct: slideLineSpc,
          baseParagraphSpacingPt: slideParaSpc,
          baseOptionSpacingPt: slideOptSpc,
          marginLeftPt: slideML,
          marginRightPt: slideMR,
          marginTopPt: slideMT,
          marginBottomPt: slideMB,
          box: baseBox,
          safeZone: slideMeta?.safeContentZone,
          autoFit,
          allowBoxExpansion: !slideStyle.customBox,
          boldStem: slideStyle.boldStem,
          boldOptions: slideStyle.boldOptions,
          slideWidthPt,
          slideHeightPt,
        });

        // Clamp injected text box strictly within slide boundaries so content never overflows off-slide
        const clampedXPct = Math.max(1, Math.min(92, fit.fittedBox.xPct));
        const clampedYPct = Math.max(1, Math.min(92, fit.fittedBox.yPct));
        const clampedWPct = Math.max(
          10,
          Math.min(100 - clampedXPct - 1, fit.fittedBox.wPct),
        );
        const clampedHPct = Math.max(
          10,
          Math.min(100 - clampedYPct - 1, fit.fittedBox.hPct),
        );

        const injected = buildInjectedTextBoxShape({
          doc: slideDoc,
          shapeId: getMaxShapeId(slideDoc) + 1,
          xEmu: (clampedXPct / 100) * slideW,
          yEmu: (clampedYPct / 100) * slideH,
          cxEmu: (clampedWPct / 100) * slideW,
          cyEmu: (clampedHPct / 100) * slideH,
          autoFit,
          customStyle: slideStyle,
        });
        spTree.appendChild(injected.sp);

        writeLinesIntoTextBody({
          doc: slideDoc,
          txBody: injected.txBody,
          lines: combined,
          templatePPr,
          templateRPr,
          fittedQuestionPt: fit.fittedQuestionPt,
          fittedOptionPt: fit.fittedOptionPt,
          fittedLineSpacingPct: fit.fittedLineSpacingPct,
          fittedParagraphSpacingPt: fit.fittedParagraphSpacingPt,
          fallbackTextColor,
          customStyle: slideStyle,
        });
      }
    } else {
      // Section, Answer Key, or Detailed Explanation slide on cloned master!
      if (
        mappedQuestionIdx !== undefined &&
        spList[mappedQuestionIdx] !== undefined
      ) {
        spList[mappedQuestionIdx].remove();
      }
      if (
        mappedOptionsIdx !== undefined &&
        spList[mappedOptionsIdx] !== undefined
      ) {
        spList[mappedOptionsIdx].remove();
      }

      if (spTree) {
        const isSection = planItem.kind === 'section';
        const box = isSection
          ? { xPct: 8, yPct: 30, wPct: 84, hPct: 40 }
          : slideMeta?.safeContentZone ?? {
              xPct: 6,
              yPct: 12,
              wPct: 88,
              hPct: 76,
            };

        const injected = buildInjectedTextBoxShape({
          doc: slideDoc,
          shapeId: getMaxShapeId(slideDoc) + 1,
          name: `Alexandria ${planItem.kind} Box`,
          xEmu: (box.xPct / 100) * slideW,
          yEmu: (box.yPct / 100) * slideH,
          cxEmu: (box.wPct / 100) * slideW,
          cyEmu: (box.hPct / 100) * slideH,
          autoFit: true,
          customStyle: {
            ...customStyle,
            verticalAlign: isSection ? 'middle' : 'top',
          },
        });
        spTree.appendChild(injected.sp);

        const titleP = createParagraphEl({
          doc: slideDoc,
          text: planItem.title,
          templatePPr: null,
          templateRPr: null,
          fontSizeHundredths: Math.round((isSection ? 32 : 24) * 100),
          fallbackColorHex: fallbackTextColor,
          overrideColorHex: customStyle?.textColorHex,
          overrideFontFamily: customStyle?.fontFamily,
          overrideAlign: isSection ? 'center' : 'left',
          paragraphSpacingPt: isSection ? 12 : 10,
          bold: true,
        });
        injected.txBody.appendChild(titleP);

        if (isSection && planItem.subtitle) {
          injected.txBody.appendChild(
            createParagraphEl({
              doc: slideDoc,
              text: planItem.subtitle,
              templatePPr: null,
              templateRPr: null,
              fontSizeHundredths: 1800,
              fallbackColorHex: fallbackTextColor,
              overrideColorHex:
                customStyle?.optionColorHex ?? customStyle?.textColorHex,
              overrideFontFamily: customStyle?.fontFamily,
              overrideAlign: 'center',
            }),
          );
        } else {
          const bodyLines = (planItem.lines ?? []).map((line) => ({
            text: line,
            kind: 'body' as const,
          }));
          const bodyFit = computeIntelligentTextFit({
            lines: bodyLines,
            baseQuestionPt: 18,
            baseOptionPt: planItem.kind === 'answer' ? 16 : 15,
            baseLineSpacingPct: 120,
            baseParagraphSpacingPt: 6,
            marginLeftPt,
            marginRightPt,
            marginTopPt,
            marginBottomPt,
            box: { ...box, hPct: Math.max(40, box.hPct - 10) },
            safeZone: slideMeta?.safeContentZone,
            autoFit: true,
            allowBoxExpansion: false,
            slideWidthPt,
            slideHeightPt,
          });

          writeLinesIntoTextBody({
            doc: slideDoc,
            txBody: injected.txBody,
            lines: bodyLines,
            templatePPr: null,
            templateRPr: null,
            fittedQuestionPt: bodyFit.fittedQuestionPt,
            fittedOptionPt: bodyFit.fittedOptionPt,
            fittedLineSpacingPct: bodyFit.fittedLineSpacingPct,
            fittedParagraphSpacingPt: bodyFit.fittedParagraphSpacingPt,
            fallbackTextColor,
            customStyle: {
              ...customStyle,
              align: 'left',
            },
          });
        }
      }
    }

    if (effectiveBulk.customSlideNumbering) {
      appendSlideNumberBox({
        doc: slideDoc,
        slideW,
        slideH,
        displayText: planItem.displaySlideNumber,
        fallbackColorHex: fallbackTextColor,
        customStyle,
      });
    }

    zip.file(
      `ppt/slides/slide${slideNum}.xml`,
      serializer.serializeToString(slideDoc),
    );
    if (cleanSlideRelsXml) {
      zip.file(`ppt/slides/_rels/slide${slideNum}.xml.rels`, cleanSlideRelsXml);
    }
    onProgress?.(slideNum, totalGeneratedSlides);
  }

  // Update ppt/_rels/presentation.xml.rels
  const presRelsStr = await zip
    .file('ppt/_rels/presentation.xml.rels')
    ?.async('string');
  if (!presRelsStr) {
    throw new Error('Template missing ppt/_rels/presentation.xml.rels');
  }
  const presRelsDoc = parser.parseFromString(presRelsStr, 'application/xml');
  const presRelsRoot = presRelsDoc.documentElement;

  let maxRId = 0;
  for (const rel of findAllByLocalName(presRelsDoc, 'Relationship')) {
    const id = rel.getAttribute('Id') ?? '';
    const num = parseInt(id.replace(/^rId/i, ''), 10);
    if (!Number.isNaN(num) && num > maxRId) maxRId = num;

    const type = rel.getAttribute('Type') ?? '';
    const target = rel.getAttribute('Target') ?? '';
    if (type.endsWith('/slide') || /^slides\/slide\d+\.xml$/i.test(target)) {
      rel.remove();
    }
  }

  const newSlideRIds: string[] = [];
  for (let i = 1; i <= totalGeneratedSlides; i++) {
    const rId = `rId${maxRId + i}`;
    newSlideRIds.push(rId);
    const relEl = presRelsDoc.createElementNS(NS_REL, 'Relationship');
    relEl.setAttribute('Id', rId);
    relEl.setAttribute(
      'Type',
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
    );
    relEl.setAttribute('Target', `slides/slide${i}.xml`);
    presRelsRoot.appendChild(relEl);
  }
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    serializer.serializeToString(presRelsDoc),
  );

  // Update ppt/presentation.xml <p:sldIdLst>
  const presXmlStr = await zip.file('ppt/presentation.xml')?.async('string');
  if (!presXmlStr) {
    throw new Error('Template missing ppt/presentation.xml');
  }
  const presDoc = parser.parseFromString(presXmlStr, 'application/xml');
  let sldIdLst = findFirstByLocalName(presDoc, 'sldIdLst');
  if (!sldIdLst) {
    sldIdLst = presDoc.createElementNS(NS_P, 'p:sldIdLst');
    presDoc.documentElement.appendChild(sldIdLst);
  } else {
    while (sldIdLst.firstChild) {
      sldIdLst.removeChild(sldIdLst.firstChild);
    }
  }

  newSlideRIds.forEach((rId, idx) => {
    const sldId = presDoc.createElementNS(NS_P, 'p:sldId');
    sldId.setAttribute('id', String(256 + idx));
    sldId.setAttributeNS(NS_R, 'r:id', rId);
    sldIdLst!.appendChild(sldId);
  });
  zip.file('ppt/presentation.xml', serializer.serializeToString(presDoc));

  // Update [Content_Types].xml
  const ctStr = await zip.file('[Content_Types].xml')?.async('string');
  if (ctStr) {
    const ctDoc = parser.parseFromString(ctStr, 'application/xml');
    const ctRoot = ctDoc.documentElement;
    for (const ov of findAllByLocalName(ctDoc, 'Override')) {
      const pn = ov.getAttribute('PartName') ?? '';
      if (/^\/ppt\/slides\/slide\d+\.xml$/i.test(pn)) {
        ov.remove();
      }
    }
    for (let i = 1; i <= totalGeneratedSlides; i++) {
      const ov = ctDoc.createElementNS(NS_CT, 'Override');
      ov.setAttribute('PartName', `/ppt/slides/slide${i}.xml`);
      ov.setAttribute(
        'ContentType',
        'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
      );
      ctRoot.appendChild(ov);
    }
    zip.file('[Content_Types].xml', serializer.serializeToString(ctDoc));
  }

  return zip.generateAsync({
    type: 'blob',
    mimeType:
      'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    compression: 'DEFLATE',
  });
}

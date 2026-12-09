import JSZip from 'jszip';
import type {
  ExtractedQuestion,
  OptionLabelStyle,
  OptionLayoutMode,
  PptxTemplate,
  SlideCustomStyle,
  TemplateSlide,
  TemplateSlideImage,
  TemplateTextBox,
  TextBoxPlacementMode,
} from '../types';

const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';

const SUPERSCRIPT_MAP: Record<string, string> = {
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
  'ⁿ': 'n',
  'ⁱ': 'i',
};

const SUBSCRIPT_MAP: Record<string, string> = {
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
};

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

function extractColorHex(el: Element | null): string | undefined {
  if (!el) return undefined;
  const srgb = findFirstByLocalName(el, 'srgbClr');
  if (srgb) {
    const val = srgb.getAttribute('val');
    if (val && /^[0-9A-Fa-f]{6}$/.test(val)) return `#${val}`;
  }
  const scheme = findFirstByLocalName(el, 'schemeClr');
  if (scheme) {
    const val = scheme.getAttribute('val');
    if (val === 'bg1' || val === 'lt1') return '#ffffff';
    if (val === 'tx1' || val === 'dk1') return '#111111';
    if (val === 'bg2' || val === 'lt2') return '#f5f5f5';
    if (val === 'tx2' || val === 'dk2') return '#222222';
  }
  return undefined;
}

function extractBgHexFromDoc(doc: Document): string | undefined {
  const bg = findFirstByLocalName(doc, 'bg');
  if (!bg) return undefined;
  const solidFill = findFirstByLocalName(bg, 'solidFill');
  if (solidFill) return extractColorHex(solidFill);
  const bgRef = findFirstByLocalName(bg, 'bgRef');
  if (bgRef) return extractColorHex(bgRef);
  return undefined;
}

async function extractImagesFromPart(params: {
  zip: JSZip;
  partDoc: Document;
  partDir: string;
  rels: Map<string, { target: string; type: string }>;
  slideW: number;
  slideH: number;
  mediaCache: Map<string, string>;
}): Promise<TemplateSlideImage[]> {
  const { zip, partDoc, partDir, rels, slideW, slideH, mediaCache } = params;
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
        });
      }
    }
  }

  // 2) Picture shapes (<p:pic>)
  for (const pic of findAllByLocalName(partDoc, 'pic')) {
    const blip = findFirstByLocalName(pic, 'blip');
    const rId =
      blip?.getAttributeNS(NS_R, 'embed') ?? blip?.getAttribute('r:embed');
    if (!rId || !rels.has(rId)) continue;
    const targetPath = resolveZipPath(partDir, rels.get(rId)!.target);
    const src = await getMediaDataUrl(zip, targetPath, mediaCache);
    if (!src) continue;

    const xfrm = findFirstByLocalName(pic, 'xfrm');
    const off = xfrm ? findFirstByLocalName(xfrm, 'off') : null;
    const ext = xfrm ? findFirstByLocalName(xfrm, 'ext') : null;
    const x = Number(off?.getAttribute('x') ?? 0);
    const y = Number(off?.getAttribute('y') ?? 0);
    const cx = Number(ext?.getAttribute('cx') ?? slideW);
    const cy = Number(ext?.getAttribute('cy') ?? slideH);

    images.push({
      src,
      xPct: (x / slideW) * 100,
      yPct: (y / slideH) * 100,
      wPct: (cx / slideW) * 100,
      hPct: (cy / slideH) * 100,
    });
  }

  return images;
}

function extractTextBoxesFromSlide(
  slideDoc: Document,
  slideW: number,
  slideH: number,
): TemplateTextBox[] {
  const boxes: TemplateTextBox[] = [];
  const spList = findAllByLocalName(slideDoc, 'sp');

  spList.forEach((sp, shapeIndex) => {
    const txBody = findFirstByLocalName(sp, 'txBody');
    if (!txBody) return;

    const cNvPr = findFirstByLocalName(sp, 'cNvPr');
    const name = cNvPr?.getAttribute('name') || `Text Box ${shapeIndex + 1}`;
    const spPr = findFirstByLocalName(sp, 'spPr');
    const xfrm = spPr ? findFirstByLocalName(spPr, 'xfrm') : null;
    const off = xfrm ? findFirstByLocalName(xfrm, 'off') : null;
    const ext = xfrm ? findFirstByLocalName(xfrm, 'ext') : null;

    const x = Number(off?.getAttribute('x') ?? Math.round(slideW * 0.08));
    const y = Number(ext ? off?.getAttribute('y') ?? 0 : Math.round(slideH * 0.14));
    const cx = Number(ext?.getAttribute('cx') ?? Math.round(slideW * 0.84));
    const cy = Number(ext?.getAttribute('cy') ?? Math.round(slideH * 0.7));

    const sampleText = findAllByLocalName(txBody, 'p')
      .map((p) =>
        findAllByLocalName(p, 't')
          .map((t) => t.textContent ?? '')
          .join(''),
      )
      .filter(Boolean)
      .join(' ')
      .trim();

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

    const firstPPr = findFirstByLocalName(txBody, 'pPr');
    const algn = firstPPr?.getAttribute('algn');
    const align: 'left' | 'center' | 'right' =
      algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left';

    boxes.push({
      id: `tb-${shapeIndex}`,
      shapeIndex,
      name,
      sampleText: sampleText.slice(0, 120),
      xPct: Math.max(0, Math.min(95, (x / slideW) * 100)),
      yPct: Math.max(0, Math.min(92, (y / slideH) * 100)),
      wPct: Math.max(8, Math.min(100, (cx / slideW) * 100)),
      hPct: Math.max(8, Math.min(100, (cy / slideH) * 100)),
      fontSizePt,
      fontFamily,
      colorHex,
      bold,
      align,
    });
  });

  return boxes;
}

function chooseDefaultTextBoxIndex(boxes: TemplateTextBox[]): number | undefined {
  if (boxes.length === 0) return undefined;
  // Prefer the largest non-banner box in the main slide body, or one containing question text
  let best = boxes[0];
  let bestScore = -1;

  for (const box of boxes) {
    const area = box.wPct * box.hPct;
    const isLikelyHeaderOrFooter =
      (box.yPct < 9 && box.hPct < 14) || (box.yPct > 86 && box.hPct < 14);
    const hasQuestionHints =
      /(?:^|\s)(?:Q\.?\s*\d|\d+\.|question|\(A\)|\(B\))/i.test(box.sampleText);

    let score = area;
    if (hasQuestionHints) score += 4000;
    if (isLikelyHeaderOrFooter) score -= 2500;

    if (score > bestScore) {
      bestScore = score;
      best = box;
    }
  }
  return best.shapeIndex;
}

/**
 * Inspects an uploaded .pptx file deeply: preserves raw binary buffer,
 * extracts slide order from presentation.xml, parses background colors,
 * embedded banner/watermark images, and exact text-box coordinates.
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

    let bgColorHex = extractBgHexFromDoc(slideDoc);
    const images: TemplateSlideImage[] = [];

    // Also pull images & background from the slide's SlideLayout & SlideMaster (many templates put banners/watermarks on Layout/Master!)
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

          // Check slideMaster first (bottom layer)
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
                if (!bgColorHex) bgColorHex = extractBgHexFromDoc(masterDoc);
                images.push(
                  ...(await extractImagesFromPart({
                    zip,
                    partDoc: masterDoc,
                    partDir: 'ppt/slideMasters',
                    rels: masterRels,
                    slideW,
                    slideH,
                    mediaCache,
                  })),
                );
              }
            }
          }

          if (!bgColorHex) bgColorHex = extractBgHexFromDoc(layoutDoc);
          images.push(
            ...(await extractImagesFromPart({
              zip,
              partDoc: layoutDoc,
              partDir: 'ppt/slideLayouts',
              rels: layoutRels,
              slideW,
              slideH,
              mediaCache,
            })),
          );
        }
      }
    }

    // Finally slide's own background & pictures (top visual layer)
    images.push(
      ...(await extractImagesFromPart({
        zip,
        partDoc: slideDoc,
        partDir: 'ppt/slides',
        rels: slideRels,
        slideW,
        slideH,
        mediaCache,
      })),
    );

    const textBoxes = extractTextBoxesFromSlide(slideDoc, slideW, slideH);
    const defaultTextBoxIndex = chooseDefaultTextBoxIndex(textBoxes);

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
      bgColorHex: bgColorHex ?? '#000000',
      images,
      textBoxes,
      defaultTextBoxIndex,
    });
  }

  const ratio = slideW / slideH;
  const aspect =
    Math.abs(ratio - 16 / 9) < 0.1
      ? '16:9 Widescreen'
      : Math.abs(ratio - 4 / 3) < 0.1
        ? '4:3 Standard'
        : `${(ratio).toFixed(2)}:1 Custom`;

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
            },
          ],
  };
}

interface TextSegment {
  text: string;
  script: 'normal' | 'super' | 'sub';
}

function splitSuperSubSegments(input: string): TextSegment[] {
  const segments: TextSegment[] = [];
  let currentText = '';
  let currentScript: 'normal' | 'super' | 'sub' = 'normal';

  const flush = () => {
    if (currentText.length > 0) {
      segments.push({ text: currentText, script: currentScript });
      currentText = '';
    }
  };

  for (const ch of input) {
    if (SUPERSCRIPT_MAP[ch]) {
      if (currentScript !== 'super') {
        flush();
        currentScript = 'super';
      }
      currentText += SUPERSCRIPT_MAP[ch];
    } else if (SUBSCRIPT_MAP[ch]) {
      if (currentScript !== 'sub') {
        flush();
        currentScript = 'sub';
      }
      currentText += SUBSCRIPT_MAP[ch];
    } else {
      if (currentScript !== 'normal') {
        flush();
        currentScript = 'normal';
      }
      currentText += ch;
    }
  }
  flush();
  return segments;
}

export function formatQuestionPrefix(
  number: number,
  prefixTemplate?: string,
): string {
  const tpl = prefixTemplate && prefixTemplate.trim().length > 0 ? prefixTemplate : '{n}. ';
  if (tpl.includes('{n}')) {
    return tpl.replace(/\{n\}/g, String(number));
  }
  return `${tpl}${number}. `;
}

export function formatOptionTag(
  idx: number,
  style?: OptionLabelStyle,
): string {
  const upper = ['A', 'B', 'C', 'D'][idx] ?? 'A';
  const lower = upper.toLowerCase();
  if (style === 'paren-lower') return `(${lower})`;
  if (style === 'dot-upper') return `${upper}.`;
  if (style === 'dot-lower') return `${lower}.`;
  return `(${upper})`;
}

function normalizeHex6(hex?: string): string | undefined {
  if (!hex) return undefined;
  const clean = hex.replace('#', '').trim().toUpperCase();
  return /^[0-9A-F]{6}$/.test(clean) ? clean : undefined;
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
  overrideAlign?: 'left' | 'center' | 'right';
  lineSpacingPct?: number;
  bold?: boolean;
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
    bold,
  } = params;

  const p = doc.createElementNS(NS_A, 'a:p');

  let pPr: Element;
  if (templatePPr) {
    pPr = templatePPr.cloneNode(true) as Element;
    for (const buTag of ['buChar', 'buAutoNum', 'buBlip']) {
      findAllByLocalName(pPr, buTag).forEach((el) => el.remove());
    }
  } else {
    pPr = doc.createElementNS(NS_A, 'a:pPr');
    pPr.setAttribute('algn', 'l');
  }

  if (overrideAlign) {
    pPr.setAttribute(
      'algn',
      overrideAlign === 'center' ? 'ctr' : overrideAlign === 'right' ? 'r' : 'l',
    );
  }

  const targetLineSpacing =
    lineSpacingPct && lineSpacingPct >= 80 && lineSpacingPct <= 250
      ? Math.round(lineSpacingPct * 1000)
      : !templatePPr
        ? 112000
        : undefined;

  if (targetLineSpacing) {
    findAllByLocalName(pPr, 'lnSpc').forEach((el) => el.remove());
    const lnSpc = doc.createElementNS(NS_A, 'a:lnSpc');
    const spcPct = doc.createElementNS(NS_A, 'a:spcPct');
    spcPct.setAttribute('val', String(targetLineSpacing));
    lnSpc.appendChild(spcPct);
    pPr.appendChild(lnSpc);
  }

  p.appendChild(pPr);

  const normalizedOverrideHex = normalizeHex6(overrideColorHex);
  const segments = splitSuperSubSegments(text);
  for (const seg of segments) {
    const r = doc.createElementNS(NS_A, 'a:r');
    let rPr: Element;
    if (templateRPr) {
      rPr = templateRPr.cloneNode(true) as Element;
      rPr.setAttribute('sz', String(fontSizeHundredths));
      if (bold !== undefined) {
        rPr.setAttribute('b', bold ? '1' : '0');
      }
      if (normalizedOverrideHex) {
        findAllByLocalName(rPr, 'solidFill').forEach((el) => el.remove());
        const solidFill = doc.createElementNS(NS_A, 'a:solidFill');
        const srgbClr = doc.createElementNS(NS_A, 'a:srgbClr');
        srgbClr.setAttribute('val', normalizedOverrideHex);
        solidFill.appendChild(srgbClr);
        rPr.insertBefore(solidFill, rPr.firstChild);
      }
      if (overrideFontFamily) {
        findAllByLocalName(rPr, 'latin').forEach((el) => el.remove());
        const latin = doc.createElementNS(NS_A, 'a:latin');
        latin.setAttribute('typeface', overrideFontFamily);
        rPr.appendChild(latin);
      }
    } else {
      rPr = doc.createElementNS(NS_A, 'a:rPr');
      rPr.setAttribute('lang', 'en-US');
      rPr.setAttribute('sz', String(fontSizeHundredths));
      rPr.setAttribute('dirty', '0');
      if (bold) rPr.setAttribute('b', '1');

      const solidFill = doc.createElementNS(NS_A, 'a:solidFill');
      const srgbClr = doc.createElementNS(NS_A, 'a:srgbClr');
      srgbClr.setAttribute(
        'val',
        normalizedOverrideHex ??
          fallbackColorHex.replace('#', '').toUpperCase(),
      );
      solidFill.appendChild(srgbClr);
      rPr.appendChild(solidFill);

      const latin = doc.createElementNS(NS_A, 'a:latin');
      latin.setAttribute('typeface', overrideFontFamily || 'Arial');
      rPr.appendChild(latin);
    }

    if (seg.script === 'super') {
      rPr.setAttribute('baseline', '30000');
    } else if (seg.script === 'sub') {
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

  return p;
}

function buildInjectedTextBoxShape(params: {
  doc: Document;
  shapeId: number;
  xEmu: number;
  yEmu: number;
  cxEmu: number;
  cyEmu: number;
  autoFit: boolean;
}): { sp: Element; txBody: Element } {
  const { doc, shapeId, xEmu, yEmu, cxEmu, cyEmu, autoFit } = params;
  const sp = doc.createElementNS(NS_P, 'p:sp');

  const nvSpPr = doc.createElementNS(NS_P, 'p:nvSpPr');
  const cNvPr = doc.createElementNS(NS_P, 'p:cNvPr');
  cNvPr.setAttribute('id', String(shapeId));
  cNvPr.setAttribute('name', 'Alexandria Question Box');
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
  bodyPr.setAttribute('wrap', 'square');
  bodyPr.setAttribute('anchor', 't');
  bodyPr.setAttribute('lIns', '91440');
  bodyPr.setAttribute('tIns', '45720');
  bodyPr.setAttribute('rIns', '91440');
  bodyPr.setAttribute('bIns', '45720');
  if (autoFit) {
    bodyPr.appendChild(doc.createElementNS(NS_A, 'a:normAutofit'));
  }
  const lstStyle = doc.createElementNS(NS_A, 'a:lstStyle');
  txBody.appendChild(bodyPr);
  txBody.appendChild(lstStyle);

  sp.appendChild(nvSpPr);
  sp.appendChild(spPr);
  sp.appendChild(txBody);
  return { sp, txBody };
}

function getBoxPlacementEmu(
  placement: TextBoxPlacementMode,
  slideW: number,
  slideH: number,
): { x: number; y: number; cx: number; cy: number } {
  if (placement === 'left-half') {
    return {
      x: slideW * 0.04,
      y: slideH * 0.11,
      cx: slideW * 0.45,
      cy: slideH * 0.76,
    };
  }
  if (placement === 'full-width') {
    return {
      x: slideW * 0.06,
      y: slideH * 0.12,
      cx: slideW * 0.88,
      cy: slideH * 0.74,
    };
  }
  // right-half (Smartboard teaching layout matching user's screenshots!)
  return {
    x: slideW * 0.5,
    y: slideH * 0.11,
    cx: slideW * 0.47,
    cy: slideH * 0.76,
  };
}

function computeAutoFitFontPt(
  basePt: number,
  lines: string[],
  boxWPct: number,
  boxHPct: number,
  autoFit: boolean,
): number {
  if (!autoFit) return basePt;
  const approxCharsPerLine = Math.max(20, Math.floor((boxWPct / 100) * 95 * (18 / basePt)));
  let totalVisualLines = 0;
  for (const line of lines) {
    totalVisualLines += Math.max(1, Math.ceil(line.length / approxCharsPerLine));
  }
  const maxLinesAtBase = Math.max(6, Math.floor((boxHPct / 100) * 20 * (18 / basePt)));
  if (totalVisualLines <= maxLinesAtBase) return basePt;
  const scale = Math.sqrt(maxLinesAtBase / totalVisualLines);
  return Math.max(11, Math.floor(basePt * scale));
}

function isLightHex(hex?: string): boolean {
  if (!hex || !/^#[0-9A-Fa-f]{6}$/.test(hex)) return false;
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
  return lum > 0.6;
}

/**
 * Generates a real .pptx file by cloning the selected slide directly inside the
 * uploaded .pptx template ZIP archive — preserving 100% of banners, backgrounds,
 * watermarks, media images, theme, fonts, colors, and exact text box geometry.
 */
export async function generatePptxFromUploadedTemplate(params: {
  template: PptxTemplate;
  selectedSlideIndex: number;
  targetTextBoxIndex?: number;
  placementMode: TextBoxPlacementMode;
  optionLayout: OptionLayoutMode;
  customStyle?: SlideCustomStyle;
  questions: ExtractedQuestion[];
  fontSizePt: number;
  autoFit: boolean;
  includePassages: boolean;
  includeAnswerKeySlide?: boolean;
  onProgress?: (current: number, total: number) => void;
}): Promise<Blob> {
  const {
    template,
    selectedSlideIndex,
    targetTextBoxIndex,
    placementMode,
    optionLayout,
    customStyle,
    questions,
    fontSizePt,
    autoFit,
    includePassages,
    includeAnswerKeySlide,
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

  const fallbackTextColor = isLightHex(slideMeta?.bgColorHex)
    ? '1B1C1D'
    : 'FFFFFF';

  // Generate one cloned slide per question
  for (let i = 0; i < questions.length; i++) {
    const q = questions[i];
    const slideNum = i + 1;
    const slideDoc = parser.parseFromString(sourceSlideXml, 'application/xml');

    const spList = findAllByLocalName(slideDoc, 'sp');
    const hasCustomBox = Boolean(customStyle?.customBox);
    const useExistingBox =
      !hasCustomBox &&
      placementMode === 'template' &&
      targetTextBoxIndex !== undefined &&
      spList[targetTextBoxIndex] !== undefined;

    let txBody: Element;
    let templatePPr: Element | null = null;
    let templateRPr: Element | null = null;
    let boxWPct = 47;
    let boxHPct = 76;

    if (useExistingBox) {
      const targetSp = spList[targetTextBoxIndex!];
      txBody = findFirstByLocalName(targetSp, 'txBody')!;
      templatePPr = findFirstByLocalName(txBody, 'pPr');
      templateRPr =
        findFirstByLocalName(txBody, 'rPr') ??
        findFirstByLocalName(txBody, 'defRPr');

      const matchedMeta = slideMeta?.textBoxes?.find(
        (b) => b.shapeIndex === targetTextBoxIndex,
      );
      if (matchedMeta) {
        boxWPct = matchedMeta.wPct;
        boxHPct = matchedMeta.hPct;
      }

      // Ensure normAutofit on bodyPr if requested
      const bodyPr = findFirstByLocalName(txBody, 'bodyPr');
      if (bodyPr && autoFit && !findFirstByLocalName(bodyPr, 'normAutofit')) {
        findAllByLocalName(bodyPr, 'noAutofit').forEach((n) => n.remove());
        findAllByLocalName(bodyPr, 'spAutoFit').forEach((n) => n.remove());
        bodyPr.appendChild(slideDoc.createElementNS(NS_A, 'a:normAutofit'));
      }

      // Remove existing paragraphs from the target text box
      findAllByLocalName(txBody, 'p').forEach((p) => p.remove());
    } else {
      // Remove the old sample question text box if we're repositioning it, so sample text doesn't remain behind
      if (
        targetTextBoxIndex !== undefined &&
        spList[targetTextBoxIndex] !== undefined
      ) {
        const oldTx = findFirstByLocalName(spList[targetTextBoxIndex], 'txBody');
        if (oldTx) {
          templatePPr = findFirstByLocalName(oldTx, 'pPr');
          templateRPr =
            findFirstByLocalName(oldTx, 'rPr') ??
            findFirstByLocalName(oldTx, 'defRPr');
        }
        spList[targetTextBoxIndex].remove();
      }

      const spTree = findFirstByLocalName(slideDoc, 'spTree');
      if (!spTree) {
        throw new Error('Template slide is missing <p:spTree>.');
      }

      // Find max cNvPr id to avoid collisions
      let maxShapeId = 10;
      for (const cNvPr of findAllByLocalName(slideDoc, 'cNvPr')) {
        const idNum = Number(cNvPr.getAttribute('id') ?? 0);
        if (idNum > maxShapeId) maxShapeId = idNum;
      }

      const effectivePlacement: TextBoxPlacementMode =
        placementMode === 'template' ? 'right-half' : placementMode;
      const box = customStyle?.customBox
        ? {
            x: (Math.max(0, Math.min(90, customStyle.customBox.xPct)) / 100) * slideW,
            y: (Math.max(0, Math.min(90, customStyle.customBox.yPct)) / 100) * slideH,
            cx: (Math.max(10, Math.min(100, customStyle.customBox.wPct)) / 100) * slideW,
            cy: (Math.max(10, Math.min(100, customStyle.customBox.hPct)) / 100) * slideH,
          }
        : getBoxPlacementEmu(effectivePlacement, slideW, slideH);
      boxWPct = (box.cx / slideW) * 100;
      boxHPct = (box.cy / slideH) * 100;

      const injected = buildInjectedTextBoxShape({
        doc: slideDoc,
        shapeId: maxShapeId + 1,
        xEmu: box.x,
        yEmu: box.y,
        cxEmu: box.cx,
        cyEmu: box.cy,
        autoFit,
      });
      spTree.appendChild(injected.sp);
      txBody = injected.txBody;
    }

    const lineSpecs: Array<{
      text: string;
      kind: 'passage' | 'stem' | 'option';
    }> = [];
    if (includePassages && q.passageText) {
      lineSpecs.push({
        text: `${q.passageTitle ?? 'Passage'}: ${q.passageText}`,
        kind: 'passage',
      });
    }
    lineSpecs.push({
      text: `${formatQuestionPrefix(q.number, customStyle?.questionPrefix)}${q.stem}`,
      kind: 'stem',
    });

    if (optionLayout === 'grid') {
      lineSpecs.push({
        text: `${formatOptionTag(0, customStyle?.optionStyle)} ${q.options[0] || ''}      ${formatOptionTag(1, customStyle?.optionStyle)} ${q.options[1] || ''}`,
        kind: 'option',
      });
      lineSpecs.push({
        text: `${formatOptionTag(2, customStyle?.optionStyle)} ${q.options[2] || ''}      ${formatOptionTag(3, customStyle?.optionStyle)} ${q.options[3] || ''}`,
        kind: 'option',
      });
    } else {
      q.options.forEach((opt, optIdx) => {
        lineSpecs.push({
          text: `${formatOptionTag(optIdx, customStyle?.optionStyle)} ${opt || ''}`,
          kind: 'option',
        });
      });
    }

    const effectivePt = computeAutoFitFontPt(
      fontSizePt,
      lineSpecs.map((l) => l.text),
      boxWPct,
      boxHPct,
      autoFit,
    );
    const fontSizeHundredths = Math.round(effectivePt * 100);

    lineSpecs.forEach((spec) => {
      const colorForLine =
        spec.kind === 'option'
          ? customStyle?.optionColorHex ?? customStyle?.textColorHex
          : customStyle?.textColorHex;
      const boldForLine =
        spec.kind === 'stem'
          ? customStyle?.boldStem
          : spec.kind === 'option'
            ? customStyle?.boldOptions
            : undefined;

      const pEl = createParagraphEl({
        doc: slideDoc,
        text: spec.text,
        templatePPr,
        templateRPr,
        fontSizeHundredths,
        fallbackColorHex: fallbackTextColor,
        overrideColorHex: colorForLine,
        overrideFontFamily: customStyle?.fontFamily,
        overrideAlign: customStyle?.align,
        lineSpacingPct: customStyle?.lineSpacingPct,
        bold: boldForLine,
      });
      txBody.appendChild(pEl);
    });

    zip.file(
      `ppt/slides/slide${slideNum}.xml`,
      serializer.serializeToString(slideDoc),
    );
    if (cleanSlideRelsXml) {
      zip.file(`ppt/slides/_rels/slide${slideNum}.xml.rels`, cleanSlideRelsXml);
    }
    onProgress?.(slideNum, questions.length + (includeAnswerKeySlide ? 1 : 0));
  }

  const answerItems = questions.filter((q) => Boolean(q.explanation?.trim()));
  const shouldAddAnswerSlide =
    Boolean(includeAnswerKeySlide) && answerItems.length > 0;
  const totalGeneratedSlides = questions.length + (shouldAddAnswerSlide ? 1 : 0);

  if (shouldAddAnswerSlide) {
    const answerSlideNum = totalGeneratedSlides;
    const answerDoc = parser.parseFromString(sourceSlideXml, 'application/xml');
    const spList = findAllByLocalName(answerDoc, 'sp');
    if (
      targetTextBoxIndex !== undefined &&
      spList[targetTextBoxIndex] !== undefined
    ) {
      spList[targetTextBoxIndex].remove();
    }
    const spTree = findFirstByLocalName(answerDoc, 'spTree');
    if (spTree) {
      let maxShapeId = 10;
      for (const cNvPr of findAllByLocalName(answerDoc, 'cNvPr')) {
        const idNum = Number(cNvPr.getAttribute('id') ?? 0);
        if (idNum > maxShapeId) maxShapeId = idNum;
      }
      const box = getBoxPlacementEmu('full-width', slideW, slideH);
      const injected = buildInjectedTextBoxShape({
        doc: answerDoc,
        shapeId: maxShapeId + 1,
        xEmu: box.x,
        yEmu: box.y,
        cxEmu: box.cx,
        cyEmu: box.cy,
        autoFit: true,
      });
      spTree.appendChild(injected.sp);

      const headerP = createParagraphEl({
        doc: answerDoc,
        text: 'Answer Key & Explanations',
        templatePPr: null,
        templateRPr: null,
        fontSizeHundredths: Math.round(Math.min(fontSizePt + 2, 22) * 100),
        fallbackColorHex: fallbackTextColor,
        overrideColorHex: customStyle?.textColorHex,
        overrideFontFamily: customStyle?.fontFamily,
        bold: true,
      });
      injected.txBody.appendChild(headerP);

      const answerFontPt = Math.max(11, Math.min(15, fontSizePt - 3));
      answerItems.slice(0, 12).forEach((q) => {
        const pEl = createParagraphEl({
          doc: answerDoc,
          text: `${formatQuestionPrefix(q.number, customStyle?.questionPrefix)}${q.explanation ?? ''}`,
          templatePPr: null,
          templateRPr: null,
          fontSizeHundredths: Math.round(answerFontPt * 100),
          fallbackColorHex: fallbackTextColor,
          overrideColorHex: customStyle?.optionColorHex ?? customStyle?.textColorHex,
          overrideFontFamily: customStyle?.fontFamily,
          lineSpacingPct: 115,
        });
        injected.txBody.appendChild(pEl);
      });
    }

    zip.file(
      `ppt/slides/slide${answerSlideNum}.xml`,
      serializer.serializeToString(answerDoc),
    );
    if (cleanSlideRelsXml) {
      zip.file(
        `ppt/slides/_rels/slide${answerSlideNum}.xml.rels`,
        cleanSlideRelsXml,
      );
    }
    onProgress?.(answerSlideNum, totalGeneratedSlides);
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

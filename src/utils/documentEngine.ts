import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import type {
  ExtractedQuestion,
  ExtractionOptions,
  PptxTemplate,
  TemplateSlide,
} from '../types';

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

function cleanText(raw: string, options: ExtractionOptions): string {
  let out = raw;
  if (options.excludeHindi) {
    // Strip Devanagari script block when Exclude Hindi Text is enabled
    out = out.replace(/[\u0900-\u097F]+/g, ' ');
  }
  return out.replace(/\s+/g, ' ').trim();
}

function parseQuestionsFromRawText(
  rawText: string,
  sourceName: string,
  options: ExtractionOptions,
): ExtractedQuestion[] {
  const cleaned = options.excludeHindi
    ? rawText.replace(/[\u0900-\u097F]+/g, ' ')
    : rawText;

  const lines = cleaned
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  const questions: ExtractedQuestion[] = [];
  let current: {
    number: number;
    stemLines: string[];
    options: string[];
  } | null = null;

  const qStartRegex = /^(?:Q\.?\s*)?(\d{1,3})[\.\)]\s+(.+)$/i;
  const optRegex = /^(?:\(([A-D])\)|([A-D])[\.\)])\s*(.+)$/i;

  for (const line of lines) {
    const qMatch = line.match(qStartRegex);
    if (qMatch) {
      if (current) {
        questions.push(finalizeParsedQuestion(current, sourceName, questions.length + 1));
      }
      current = {
        number: parseInt(qMatch[1], 10),
        stemLines: [qMatch[2]],
        options: [],
      };
      continue;
    }

    const optMatch = line.match(optRegex);
    if (optMatch && current) {
      current.options.push(optMatch[3].trim());
      continue;
    }

    if (current) {
      if (current.options.length === 0) {
        current.stemLines.push(line);
      } else {
        current.options[current.options.length - 1] += ` ${line}`;
      }
    }
  }

  if (current) {
    questions.push(finalizeParsedQuestion(current, sourceName, questions.length + 1));
  }

  if (questions.length > 0) {
    return questions;
  }

  // Fallback: segment paragraphs into structured editable question cards
  const blocks = lines.filter((l) => l.length > 18).slice(0, 8);
  if (blocks.length === 0) {
    return [
      {
        id: `parsed-${Date.now()}-1`,
        number: 1,
        stem: `Extracted content from ${sourceName} (scanned or image-only layout — click here to enter or refine question stem).`,
        options: ['Option A', 'Option B', 'Option C', ''],
        confidence: 82,
        missingOptionIndex: 3,
        ocrCheckNote: `Check OCR: Verify extracted text from ${sourceName}.`,
        sourceSetName: sourceName.replace(/\.[^.]+$/, ''),
        sourceQuestionLabel: `${sourceName} · Q.01`,
      },
    ];
  }

  return blocks.map((block, idx) => ({
    id: `parsed-${Date.now()}-${idx + 1}`,
    number: idx + 1,
    stem: cleanText(block, options),
    options: ['Option A', 'Option B', 'Option C', 'Option D'],
    confidence: 92,
    sourceSetName: sourceName.replace(/\.[^.]+$/, ''),
    sourceQuestionLabel: `${sourceName} · Q.${String(idx + 1).padStart(2, '0')}`,
  }));
}

function finalizeParsedQuestion(
  raw: { number: number; stemLines: string[]; options: string[] },
  sourceName: string,
  seq: number,
): ExtractedQuestion {
  const opts: [string, string, string, string] = [
    raw.options[0] ?? '',
    raw.options[1] ?? '',
    raw.options[2] ?? '',
    raw.options[3] ?? '',
  ];
  const missingIdx = opts.findIndex((o) => !o);
  return {
    id: `parsed-${Date.now()}-${seq}`,
    number: raw.number || seq,
    stem: raw.stemLines.join(' ').trim(),
    options: opts,
    confidence: missingIdx >= 0 ? 84 : 96,
    missingOptionIndex: missingIdx >= 0 ? missingIdx : undefined,
    sourceSetName: sourceName.replace(/\.[^.]+$/, ''),
    sourceQuestionLabel: `${sourceName} · Q.${String(raw.number || seq).padStart(2, '0')}`,
  };
}

export async function parseUploadedQuestionFile(
  file: File,
  options: ExtractionOptions,
): Promise<{
  questions: ExtractedQuestion[];
  pageCount: number;
  fileType: 'PDF' | 'DOCX' | 'TXT';
  rawTextPreview: string;
}> {
  const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
  let rawText = '';
  let pageCount = Math.max(1, Math.round(file.size / 45000));
  let fileType: 'PDF' | 'DOCX' | 'TXT' = 'PDF';

  if (ext === 'docx') {
    fileType = 'DOCX';
    try {
      const zip = await JSZip.loadAsync(await file.arrayBuffer());
      const docXml = await zip.file('word/document.xml')?.async('string');
      if (docXml) {
        const parser = new DOMParser();
        const xmlDoc = parser.parseFromString(docXml, 'application/xml');
        const paragraphs = Array.from(xmlDoc.getElementsByTagName('w:p'));
        rawText = paragraphs
          .map((p) =>
            Array.from(p.getElementsByTagName('w:t'))
              .map((t) => t.textContent ?? '')
              .join(''),
          )
          .filter(Boolean)
          .join('\n');
        pageCount = Math.max(1, Math.ceil(paragraphs.length / 22));
      }
    } catch {
      rawText = '';
    }
  } else if (ext === 'txt' || ext === 'md') {
    fileType = 'TXT';
    rawText = await file.text();
    pageCount = Math.max(1, Math.ceil(rawText.split('\n').length / 35));
  } else {
    fileType = 'PDF';
    const buf = await file.arrayBuffer();
    const decoder = new TextDecoder('latin1');
    const pdfRaw = decoder.decode(buf.slice(0, Math.min(buf.byteLength, 250000)));
    const pageMatches = pdfRaw.match(/\/Type\s*\/Page\b/g);
    if (pageMatches && pageMatches.length > 0) {
      pageCount = pageMatches.length;
    }
    const textChunks: string[] = [];
    const parensRegex = /\(([^()\\]{4,180})\)/g;
    let m: RegExpExecArray | null;
    while ((m = parensRegex.exec(pdfRaw)) !== null) {
      const candidate = m[1].replace(/[^\x20-\x7E]/g, ' ').trim();
      if (/[a-zA-Z]{3,}/.test(candidate)) {
        textChunks.push(candidate);
      }
    }
    rawText = textChunks.join('\n');
  }

  const questions = parseQuestionsFromRawText(rawText, file.name, options);
  return {
    questions,
    pageCount,
    fileType,
    rawTextPreview: rawText.slice(0, 800),
  };
}

export async function parseUploadedPptxTemplate(file: File): Promise<PptxTemplate> {
  let slideCount = 6;
  const slides: TemplateSlide[] = [];

  try {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const slideFiles = Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
      .sort((a, b) => {
        const na = parseInt(a.match(/\d+/)?.[0] ?? '0', 10);
        const nb = parseInt(b.match(/\d+/)?.[0] ?? '0', 10);
        return na - nb;
      });

    if (slideFiles.length > 0) {
      slideCount = slideFiles.length;
      const kinds: TemplateSlide['kind'][] = ['title', 'section', 'qa', 'diagram', 'passage'];
      const accents = ['#094cb2', '#3366cc', '#094cb2', '#45dfa4', '#f9bd22'];
      slideFiles.slice(0, 5).forEach((_, idx) => {
        const k = kinds[idx] ?? 'qa';
        const labelMap: Record<TemplateSlide['kind'], string> = {
          title: `Slide ${idx + 1} · Title`,
          section: `Slide ${idx + 1} · Section`,
          qa: `Slide ${idx + 1} · Q&A`,
          diagram: `Slide ${idx + 1} · Diagram`,
          passage: `Slide ${idx + 1} · Passage`,
          extra: `Slide ${idx + 1}`,
        };
        slides.push({
          index: idx + 1,
          label: labelMap[k],
          kind: k,
          accentHex: accents[idx] ?? '#094cb2',
        });
      });

      if (slideCount > 5) {
        slides.push({
          index: 6,
          label: `Slides 6–${slideCount}`,
          kind: 'extra',
          accentHex: '#737784',
        });
      }
    }
  } catch {
    // Fallback to standard 6-slide master preview
  }

  if (slides.length === 0) {
    return {
      id: `tpl-${Date.now()}`,
      fileName: file.name,
      slideCount,
      aspect: '16:9 Widescreen',
      slides: [
        { index: 1, label: 'Slide 1 · Title', kind: 'title', accentHex: '#094cb2' },
        { index: 2, label: 'Slide 2 · Section', kind: 'section', accentHex: '#3366cc' },
        { index: 3, label: 'Slide 3 · Q&A', kind: 'qa', accentHex: '#094cb2' },
        { index: 4, label: 'Slide 4 · Diagram', kind: 'diagram', accentHex: '#45dfa4' },
        { index: 5, label: 'Slide 5 · Passage', kind: 'passage', accentHex: '#f9bd22' },
      ],
    };
  }

  return {
    id: `tpl-${Date.now()}`,
    fileName: file.name,
    slideCount,
    aspect: '16:9 Widescreen',
    slides,
  };
}

export async function exportToPptx(params: {
  deckName: string;
  templateName: string;
  slideLayoutIndex: number;
  subjectLabel: string;
  questions: ExtractedQuestion[];
  fontSizePt: number;
  autoFit: boolean;
  includePassages: boolean;
  darkTheme: boolean;
}) {
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_16x9';
  pptx.author = 'Alexandria Studio';
  pptx.title = params.deckName;

  const bgHex = params.darkTheme ? '10131F' : 'FFFFFF';
  const cardHex = params.darkTheme ? '181B27' : 'F5F3F4';
  const textHex = params.darkTheme ? 'E0E1F3' : '1B1C1D';
  const mutedHex = params.darkTheme ? 'C6C5D5' : '434653';
  const accentHex = params.darkTheme ? '818CF8' : '094CB2';
  const badgeBg = params.darkTheme ? '262936' : 'D9E2FF';
  const badgeText = params.darkTheme ? 'BDC2FF' : '001946';

  const effectiveSize = params.autoFit
    ? Math.min(params.fontSizePt, 19)
    : params.fontSizePt;

  params.questions.forEach((q, idx) => {
    const slide = pptx.addSlide();
    slide.background = { color: bgHex };

    // Top accent stripe matching Slide 3 template
    slide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: 10,
      h: 0.08,
      fill: { color: accentHex },
    });

    // Header row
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

    slide.addText(`Question ${idx + 1} of ${params.questions.length} · Layout ${params.slideLayoutIndex}`, {
      x: 6.2,
      y: 0.35,
      w: 3.2,
      h: 0.3,
      fontSize: 10,
      align: 'right',
      color: mutedHex,
      fontFace: 'Public Sans',
    });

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

    // Question stem
    slide.addText(`${q.number}. ${q.stem}`, {
      x: 0.6,
      y: stemY,
      w: 8.8,
      h: 1.45,
      fontSize: effectiveSize,
      bold: true,
      color: textHex,
      fontFace: 'Noto Serif',
      valign: 'top',
    });

    // Options 2x2 grid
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

      slide.addText(opt || '[Missing Option]', {
        x: x + 0.56,
        y: y + 0.1,
        w: 3.6,
        h: 0.42,
        fontSize: 12.5,
        color: textHex,
        fontFace: 'DM Sans',
        valign: 'middle',
      });
    });

    // Footer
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
  });

  const outBlob = (await pptx.write({ outputType: 'blob' })) as Blob;
  const safeName = params.deckName.endsWith('.pptx')
    ? params.deckName
    : `${params.deckName}.pptx`;
  triggerDownload(outBlob, safeName);
}

export async function exportToDocx(params: {
  title: string;
  questions: ExtractedQuestion[];
  includeOptionE: boolean;
  includeExplanations: boolean;
  maintainOriginalNumbering: boolean;
  removeHindi: boolean;
}) {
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
    const stem = params.removeHindi ? q.stem.replace(/[\u0900-\u097F]+/g, '') : q.stem;

    children.push(
      new Paragraph({
        children: [
          new TextRun({ text: `${num}. `, bold: true, size: 24 }),
          new TextRun({ text: stem, size: 24 }),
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
            new TextRun({ text: opt || '[Empty]', size: 22 }),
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
            new TextRun({ text: q.optionE, size: 22 }),
          ],
          spacing: { after: 60 },
        }),
      );
    }

    if (params.includeExplanations && q.explanation) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({ text: 'Answer Explanation: ', bold: true, italics: true, size: 20 }),
            new TextRun({ text: q.explanation, italics: true, size: 20 }),
          ],
          spacing: { after: 160 },
        }),
      );
    }
  });

  const doc = new Document({
    sections: [{ children }],
  });

  const blob = await Packer.toBlob(doc);
  triggerDownload(blob, 'Combined_Science_Bank_2024.docx');
}

export function exportToTxt(params: {
  title: string;
  questions: ExtractedQuestion[];
  includeOptionE: boolean;
  includeExplanations: boolean;
  maintainOriginalNumbering: boolean;
  removeHindi: boolean;
  filename?: string;
}) {
  const lines: string[] = [
    params.title,
    `Generated by Alexandria Studio · ${params.questions.length} Questions`,
    '='.repeat(64),
    '',
  ];

  params.questions.forEach((q, idx) => {
    const num = params.maintainOriginalNumbering ? q.number : idx + 1;
    const stem = params.removeHindi ? q.stem.replace(/[\u0900-\u097F]+/g, '') : q.stem;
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

  const blob = new Blob([lines.join('\n')], { type: 'text/plain;charset=utf-8' });
  triggerDownload(blob, params.filename ?? 'Compiled_Question_Bank.txt');
}

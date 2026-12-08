export type StudioView =
  | 'landing'
  | 'extractor'
  | 'inserter'
  | 'compilation'
  | 'history';

export type ThemeMode = 'dark' | 'light';

export interface ExtractionOptions {
  excludeHindi: boolean;
  ignoreHandwritten: boolean;
  preserveMath: boolean;
  detectPassages: boolean;
}

export interface ExtractedQuestion {
  id: string;
  number: number;
  stem: string;
  options: [string, string, string, string];
  optionE?: string;
  passageId?: string;
  passageTitle?: string;
  passageText?: string;
  confidence: number;
  ocrCheckNote?: string;
  ocrVerified?: boolean;
  missingOptionIndex?: number; // 0..3 if an option is smudged/missing
  explanation?: string;
  sourceSetName: string;
  sourceQuestionLabel?: string;
  marks?: string;
}

export interface QuestionSet {
  id: string;
  name: string;
  subject: string;
  sourceFileName: string;
  fileType: 'PDF' | 'DOCX' | 'TXT';
  pageCount: number;
  totalCount: number;
  questions: ExtractedQuestion[];
  createdAt: string;
}

export interface QueuedDocument {
  id: string;
  name: string;
  fileType: 'PDF' | 'DOCX' | 'TXT';
  pageCount: number;
  sizeLabel: string;
  status: 'Processing' | 'Queued' | 'Completed';
  progress: number;
  rawTextPreview?: string;
}

export interface TemplateSlide {
  index: number;
  label: string;
  kind: 'title' | 'section' | 'qa' | 'diagram' | 'passage' | 'extra';
  accentHex: string;
}

export interface PptxTemplate {
  id: string;
  fileName: string;
  slideCount: number;
  aspect: string;
  slides: TemplateSlide[];
}

export interface HistoryEntry {
  id: string;
  name: string;
  type: 'Extraction' | 'PPTX' | 'Compilation';
  countLabel: string;
  subMeta: string;
  hasWarning?: boolean;
  timestamp: string;
  status: 'Needs Review' | 'Completed';
  sizeMB: number;
  linkedSetId?: string;
}

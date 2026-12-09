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

export type QuestionType =
  | 'mcq'
  | 'multi-correct'
  | 'assertion-reason'
  | 'match-following'
  | 'true-false'
  | 'statement-based'
  | 'passage-based'
  | 'numerical'
  | 'diagram';

export type QualityFlagType =
  | 'missing-option'
  | 'uncertain-math'
  | 'unreadable-text'
  | 'duplicate'
  | 'unclear-numbering'
  | 'diagram-detected'
  | 'multi-page-span';

export type ExtractionStage =
  | 'idle'
  | 'reading-file'
  | 'extracting-pages'
  | 'detecting-boundaries'
  | 'analyzing-math'
  | 'running-qc'
  | 'completed'
  | 'failed';

export interface ExtractionProgressInfo {
  stage: ExtractionStage;
  stageLabel: string;
  pagesProcessed: number;
  totalPages: number;
  questionsDetected: number;
  failedPages: number[];
  percent: number;
}

export interface ExtractedQuestion {
  id: string;
  number: number;
  stem: string;
  options: [string, string, string, string];
  optionE?: string;
  questionType?: QuestionType;
  passageId?: string;
  passageTitle?: string;
  passageText?: string;
  confidence: number;
  ocrCheckNote?: string;
  ocrVerified?: boolean;
  missingOptionIndex?: number;
  explanation?: string;
  sourceSetName: string;
  sourceQuestionLabel?: string;
  marks?: string;
  sourcePage?: number;
  sourceEndPage?: number;
  sourceSnippet?: string;
  hasDiagram?: boolean;
  diagramNote?: string;
  mathExpressions?: string[];
  uncertainMath?: string[];
  unreadableFragments?: string[];
  duplicateOfId?: string;
  duplicateOfNumber?: number;
  unclearNumbering?: boolean;
  numericalAnswer?: string;
  tableData?: string[][];
  qualityFlags?: QualityFlagType[];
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
  status: 'Processing' | 'Queued' | 'Completed' | 'Failed';
  progress: number;
  rawTextPreview?: string;
  rawFullText?: string;
  pageTexts?: string[];
  pageImages?: string[];
  failedPages?: number[];
  questionsDetected?: number;
  extractionStats?: ExtractionProgressInfo;
}

export interface TemplateSlideImage {
  src: string;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  isBackground?: boolean;
}

export interface TemplateTextBox {
  id: string;
  shapeIndex: number;
  name: string;
  sampleText: string;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  fontSizePt?: number;
  fontFamily?: string;
  colorHex?: string;
  bold?: boolean;
  align?: 'left' | 'center' | 'right';
}

export interface TemplateSlide {
  index: number;
  xmlPath?: string;
  label: string;
  kind: 'title' | 'section' | 'qa' | 'diagram' | 'passage' | 'extra';
  accentHex: string;
  bgColorHex?: string;
  images?: TemplateSlideImage[];
  textBoxes?: TemplateTextBox[];
  defaultTextBoxIndex?: number;
}

export interface PptxTemplate {
  id: string;
  fileName: string;
  slideCount: number;
  aspect: string;
  slideWidthEmu?: number;
  slideHeightEmu?: number;
  /** Original uploaded .pptx binary so generation clones the real template XML 1:1 */
  rawBuffer?: ArrayBuffer;
  isUploadedMaster?: boolean;
  slides: TemplateSlide[];
}

export type OptionLayoutMode = 'stacked' | 'grid';
export type TextBoxPlacementMode = 'template' | 'right-half' | 'full-width' | 'left-half';
export type OptionLabelStyle =
  | 'paren-upper'
  | 'paren-lower'
  | 'dot-upper'
  | 'dot-lower';

export interface CustomBoxRect {
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
}

export interface SlideCustomStyle {
  textColorHex?: string;
  optionColorHex?: string;
  fontFamily?: string;
  boldStem?: boolean;
  boldOptions?: boolean;
  align?: 'left' | 'center' | 'right';
  lineSpacingPct?: number;
  questionPrefix?: string;
  optionStyle?: OptionLabelStyle;
  customBox?: CustomBoxRect;
}

export interface PptCommandResponse {
  summary: string;
  autoDownload?: boolean;
  settingsPatch?: {
    placementMode?: TextBoxPlacementMode;
    optionLayout?: OptionLayoutMode;
    fontSizePt?: number;
    autoFit?: boolean;
    includePassages?: boolean;
    fromNum?: number;
    toNum?: number;
    selectedSlideIdx?: number;
    customStyle?: SlideCustomStyle;
  };
  modifyQuestions?: boolean;
  updatedQuestions?: Array<{
    id?: string;
    number: number;
    stem: string;
    options: string[];
  }>;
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
  sizeBytes?: number;
  linkedSetId?: string;
}

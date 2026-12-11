export type StudioView =
  | 'landing'
  | 'workspace'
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
  diagramImageDataUrl?: string;
  sourceFileName?: string;
  topic?: string;
  year?: string;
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
  topic?: string;
  year?: string;
  sourceFileName: string;
  fileType: 'PDF' | 'DOCX' | 'TXT';
  pageCount: number;
  totalCount: number;
  questions: ExtractedQuestion[];
  createdAt: string;
  createdAtIso?: string;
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

export type SlideElementRole =
  | 'title'
  | 'question'
  | 'options'
  | 'image'
  | 'header'
  | 'footer'
  | 'logo'
  | 'watermark'
  | 'decorative';

export interface TemplateSlideElement {
  id: string;
  shapeIndex: number;
  kind: 'textbox' | 'picture' | 'shape';
  role: SlideElementRole;
  name: string;
  placeholderType?: string;
  sampleText?: string;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  protected: boolean;
}

export interface SlidePlaceholderMapping {
  titleBoxIndex?: number;
  questionBoxIndex?: number;
  optionsBoxIndex?: number;
  imageBoxIndex?: number;
}

export interface TemplateSlideImage {
  src: string;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  isBackground?: boolean;
  role?: SlideElementRole;
  name?: string;
}

export type TextAlignMode = 'left' | 'center' | 'right' | 'justify';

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
  italic?: boolean;
  align?: TextAlignMode;
  role?: SlideElementRole;
  placeholderType?: string;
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
  elements?: TemplateSlideElement[];
  defaultTextBoxIndex?: number;
  suggestedMapping?: SlidePlaceholderMapping;
  safeContentZone?: CustomBoxRect;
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
export type VerticalAlignMode = 'top' | 'middle' | 'bottom';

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
  questionFontSizePt?: number;
  optionFontSizePt?: number;
  boldStem?: boolean;
  boldOptions?: boolean;
  italicStem?: boolean;
  italicOptions?: boolean;
  align?: TextAlignMode;
  verticalAlign?: VerticalAlignMode;
  lineSpacingPct?: number;
  paragraphSpacingPt?: number;
  optionSpacingPt?: number;
  marginLeftPt?: number;
  marginRightPt?: number;
  marginTopPt?: number;
  marginBottomPt?: number;
  questionPrefix?: string;
  questionHeading?: string;
  maintainOriginalNumbering?: boolean;
  preserveTemplateElements?: boolean;
  optionStyle?: OptionLabelStyle;
  customBox?: CustomBoxRect;
}

export interface SlideOverridePatch {
  placementMode?: TextBoxPlacementMode;
  optionLayout?: OptionLayoutMode;
  customStyle?: SlideCustomStyle;
}

export type CommandTargetScope =
  | { type: 'all' }
  | { type: 'current-slide'; slideIndex: number }
  | { type: 'slide-range'; fromSlide: number; toSlide: number }
  | { type: 'questions'; questionNumbers: number[] };

export interface PlannedSlideOperation {
  id: string;
  targetElement: string;
  action: string;
  detail: string;
}

export interface RelativeBoxOffset {
  offsetXPx?: number;
  offsetYPx?: number;
  placeBelowBanner?: boolean;
}

export interface SavedCustomCommand {
  id: string;
  name: string;
  prompt: string;
  createdAt: string;
}

export interface CommandHistoryEntry {
  id: string;
  prompt: string;
  summary: string;
  scopeLabel: string;
  operationCount: number;
  timestamp: string;
  engine: 'gemini' | 'local' | 'preset';
}

export interface BulkGenerationConfig {
  questionsPerSlide: 1 | 2 | 3;
  includeSectionSlides: boolean;
  sectionTitle: string;
  includeAnswerSlides: boolean;
  includeExplanationSlides: boolean;
  customSlideNumbering: boolean;
  slideNumberStart: number;
  slideNumberFormat: string;
}

export type DeckSlideKind = 'section' | 'question' | 'answer' | 'explanation';

export interface SlidePlanItem {
  id: string;
  kind: DeckSlideKind;
  slideIndex: number;
  displaySlideNumber: string;
  title: string;
  subtitle?: string;
  questions: ExtractedQuestion[];
  lines?: string[];
}

export type SlideQualityIssueCategory =
  | 'overflow'
  | 'missing-options'
  | 'missing-image'
  | 'overlap'
  | 'empty-slide'
  | 'numbering'
  | 'contrast'
  | 'duplicate';

export interface SlideQualityIssue {
  id: string;
  slideIndex: number;
  slideLabel: string;
  severity: 'error' | 'warning';
  category: SlideQualityIssueCategory;
  message: string;
}

export interface PptValidationFlaggedItem {
  id: string;
  questionNumber: number;
  slideIndex: number;
  slideLabel: string;
  stemPreview: string;
  severity: 'error' | 'warning';
  reasons: string[];
}

export interface PptValidationReport {
  totalQuestions: number;
  completeQuestions: number;
  reviewRequiredCount: number;
  duplicateQuestions: number;
  expectedQuestionSlides: number;
  auxiliarySlides: number;
  totalExpectedSlides: number;
  missingOptionsCount: number;
  overflowCount: number;
  contrastIssuesCount: number;
  sequenceIssuesCount: number;
  effectiveBgHex: string;
  effectiveTextHex: string;
  effectiveOptionHex: string;
  contrastRatio: number;
  flaggedItems: PptValidationFlaggedItem[];
  allIssues: SlideQualityIssue[];
}

export interface PptCommandResponse {
  summary: string;
  ambiguous?: boolean;
  clarificationMessage?: string;
  autoDownload?: boolean;
  sourceEngine?: 'gemini' | 'local' | 'preset';
  targetScope?: CommandTargetScope;
  operations?: PlannedSlideOperation[];
  relativeOffset?: RelativeBoxOffset;
  preservesTemplateElements?: boolean;
  preservesQuestionWording?: boolean;
  settingsPatch?: {
    placementMode?: TextBoxPlacementMode;
    optionLayout?: OptionLayoutMode;
    fontSizePt?: number;
    optionFontSizePt?: number;
    autoFit?: boolean;
    includePassages?: boolean;
    fromNum?: number;
    toNum?: number;
    selectedSlideIdx?: number;
    questionsPerSlide?: 1 | 2 | 3;
    includeSectionSlides?: boolean;
    includeAnswerSlides?: boolean;
    includeExplanationSlides?: boolean;
    customSlideNumbering?: boolean;
    slideNumberStart?: number;
    maintainOriginalNumbering?: boolean;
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

export type CompilationNumberingMode = 'original' | 'sequential' | 'per-set';
export type CompilationExportFormat = 'DOCX' | 'PDF' | 'TXT' | 'XLSX';
export type CompilationOptionLayout = 'stacked' | 'two-column';

export interface CompilationTitlePageConfig {
  enabled: boolean;
  subtitle: string;
  institution: string;
  dateLabel: string;
  instructions: string;
}

export interface CompilationHeaderFooterConfig {
  includeHeader: boolean;
  headerText: string;
  includeFooter: boolean;
  footerText: string;
  includePageNumbers: boolean;
}

export interface CompilationSnapshot {
  projectId?: string;
  title: string;
  orderedSetIds: string[];
  selectedSetIds: string[];
  deselectedQuestionIds: string[];
  customSectionHeadings: Record<string, string>;
  includeSectionHeadings: boolean;
  pageBreaksBetweenSets: boolean;
  includeSourceReferences: boolean;
  numberingMode: CompilationNumberingMode;
  customStartNumber: number;
  customNumberPrefix: string;
  optionFormat: 'ABCD' | 'AE';
  optionLayout: CompilationOptionLayout;
  paragraphSpacingPt: number;
  removeHindi: boolean;
  includeExplanations: boolean;
  includePassages: boolean;
  titlePage: CompilationTitlePageConfig;
  headerFooter: CompilationHeaderFooterConfig;
  mergedQuestionOverrides: Record<string, ExtractedQuestion>;
  subjectFilter: string;
  topicFilter: string;
  yearFilter: string;
  savedAtIso?: string;
}

export type HistoryFileType = 'PDF' | 'DOCX' | 'PPTX' | 'TXT' | 'XLSX';

export interface ProjectVersion {
  id: string;
  versionNumber: number;
  name: string;
  timestamp: string;
  createdAtIso: string;
  note: string;
  sizeBytes: number;
  questionCount?: number;
  slideCount?: number;
  fileType: HistoryFileType;
  artifactId?: string;
  questionsSnapshot?: ExtractedQuestion[];
  compilationSnapshot?: CompilationSnapshot;
}

export interface HistoryEntry {
  id: string;
  name: string;
  type: 'Extraction' | 'PPTX' | 'Compilation';
  fileType?: HistoryFileType;
  sourceFileName?: string;
  sourceFileNames?: string[];
  countLabel: string;
  questionCount?: number;
  slideCount?: number;
  subMeta: string;
  hasWarning?: boolean;
  timestamp: string;
  createdAtIso?: string;
  updatedAtIso?: string;
  status: 'Needs Review' | 'Completed';
  sizeMB: number;
  sizeBytes?: number;
  linkedSetId?: string;
  artifactId?: string;
  compilationSnapshot?: CompilationSnapshot;
  versions?: ProjectVersion[];
  currentVersion?: number;
}

export interface StudioStorageMetrics {
  localStorageBytes: number;
  indexedDbBytes: number;
  indexedDbArtifactCount: number;
  browserUsageBytes: number | null;
  browserQuotaBytes: number | null;
  measuredAtIso: string;
}

export interface StudioBackupPayload {
  schemaVersion: 1;
  exportedAtIso: string;
  appName: 'Alexandria Studio';
  questionSets: QuestionSet[];
  historyEntries: HistoryEntry[];
  compilationDraft?: CompilationSnapshot | null;
  savedCommands?: SavedCustomCommand[];
  commandHistory?: CommandHistoryEntry[];
}

export type WorkspaceFileRole =
  | 'source'
  | 'question-paper'
  | 'reference'
  | 'master-pptx'
  | 'output-target'
  | 'supporting'
  | 'other';

export type WorkspaceFileFormat =
  | 'PDF'
  | 'DOC'
  | 'DOCX'
  | 'PPT'
  | 'PPTX'
  | 'TXT'
  | 'PNG'
  | 'JPG'
  | 'JPEG';

export interface WorkspaceUploadedFile {
  id: string;
  name: string;
  format: WorkspaceFileFormat;
  mimeType: string;
  sizeBytes: number;
  uploadedAt: string;
  status: 'parsing' | 'analyzing' | 'ready' | 'error';
  errorMessage?: string;
  role: WorkspaceFileRole;
  detectedRole?: WorkspaceFileRole;
  roleLockedByUser: boolean;
  aiSummary?: string;
  detectedSubjects: string[];
  hasHindiContent?: boolean;
  hasMathNotation?: boolean;
  isAnswerKey?: boolean;
  pageCount?: number;
  slideCount?: number;
  rawText: string;
  textExcerpt: string;
  parsedQuestions: ExtractedQuestion[];
  pageImages?: string[];
  imageDataUrl?: string;
  pptxTemplate?: PptxTemplate;
  templateSummary?: string;
}

export interface WorkspaceTaskStep {
  id: string;
  label: string;
  operationType:
    | 'read'
    | 'extract'
    | 'filter'
    | 'merge'
    | 'dedupe'
    | 'template'
    | 'format'
    | 'validate'
    | 'export'
    | 'analyze';
  status?: 'pending' | 'running' | 'completed' | 'failed' | 'cancelled';
  detail?: string;
}

export type WorkspaceOutputFormat = 'DOCX' | 'PPTX' | 'PDF' | 'TXT' | 'XLSX';

export interface WorkspaceOutputSpec {
  format: WorkspaceOutputFormat;
  fileName: string;
  title: string;
}

export interface WorkspacePptxConfig {
  placementMode: TextBoxPlacementMode;
  optionLayout: OptionLayoutMode;
  fontFamily: string;
  questionFontSizePt: number;
  optionFontSizePt: number;
  textColorHex?: string;
  optionColorHex?: string;
  boldStem?: boolean;
  boldOptions?: boolean;
  italicStem?: boolean;
  align?: TextAlignMode;
  lineSpacingPct?: number;
  paragraphSpacingPt?: number;
  questionsPerSlide: 1 | 2 | 3;
  includeSectionSlides: boolean;
  includeAnswerSlides: boolean;
  includeExplanationSlides: boolean;
  questionHeading?: string;
  preserveTemplateElements: boolean;
  selectedSlideIdx: number;
  autoFit: boolean;
}

export interface AiWorkspaceTaskPlan {
  intent:
    | 'extract'
    | 'generate-pptx'
    | 'modify-pptx'
    | 'compile-merge'
    | 'compare-duplicates'
    | 'multi-output'
    | 'filter-export'
    | 'analyze-qa';
  isSimpleDirectExecution: boolean;
  needsClarification: boolean;
  clarificationQuestion?: string;
  summary: string;
  directAnswer?: string;
  useActiveSessionQuestions: boolean;
  relevantFileIds: string[];
  templateFileId?: string;
  referenceFileIds?: string[];
  steps: WorkspaceTaskStep[];
  operations: {
    subjectFilter: string[];
    excludeHindi: boolean;
    preserveOriginalNumbering: boolean;
    continuousNumbering: boolean;
    preserveUploadedOrder: boolean;
    deduplicateMode: 'none' | 'report-only' | 'remove-exact';
    includeExplanations: boolean;
    includePassages: boolean;
    pageBreaksBetweenFiles?: boolean;
    includeSectionHeadings?: boolean;
    includeSourceReferences?: boolean;
    rangeFrom?: number;
    rangeTo?: number;
    outputs: WorkspaceOutputSpec[];
    pptxFormatting?: Partial<WorkspacePptxConfig>;
  };
}

export interface WorkspaceQualityWarning {
  id: string;
  severity: 'error' | 'warning';
  category: string;
  message: string;
  questionNumber?: number;
  slideIndex?: number;
}

export interface WorkspaceOutputArtifact {
  id: string;
  fileName: string;
  format: WorkspaceOutputFormat;
  mimeType: string;
  sizeBytes: number;
  blob: Blob;
  createdAt: string;
  questionCount: number;
  slideCount?: number;
  status: 'ready' | 'review-recommended';
  qcWarnings: WorkspaceQualityWarning[];
  qcSummary?: string;
  questions: ExtractedQuestion[];
  template?: PptxTemplate;
  pptxConfig?: WorkspacePptxConfig;
  slidePlan?: SlidePlanItem[];
  validationReport?: PptValidationReport;
  sourceFileNames: string[];
}

export interface WorkspaceDuplicateReportData {
  exactCount: number;
  similarCount: number;
  pairs: Array<{
    id: string;
    kind: 'exact' | 'similar';
    similarityPct: number;
    reason: string;
    leftFile: string;
    leftNumber: number;
    leftStem: string;
    rightFile: string;
    rightNumber: number;
    rightStem: string;
  }>;
}

export interface WorkspaceConversationMessage {
  id: string;
  role: 'user' | 'assistant';
  text: string;
  timestamp: string;
  plan?: AiWorkspaceTaskPlan;
  planStatus?: 'awaiting-confirmation' | 'running' | 'completed' | 'cancelled' | 'failed';
  clarificationQuestion?: string;
  outputs?: WorkspaceOutputArtifact[];
  duplicateReport?: WorkspaceDuplicateReportData;
  qcWarnings?: WorkspaceQualityWarning[];
  qcSummary?: string;
  extractedQuestions?: ExtractedQuestion[];
  error?: string;
}


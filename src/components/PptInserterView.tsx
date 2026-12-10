import {
  type KeyboardEvent,
  useEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import type {
  BulkGenerationConfig,
  CommandHistoryEntry,
  CommandTargetScope,
  CustomBoxRect,
  ExtractedQuestion,
  OptionLabelStyle,
  OptionLayoutMode,
  PptCommandResponse,
  PptxTemplate,
  QuestionSet,
  SavedCustomCommand,
  SlideCustomStyle,
  SlideElementRole,
  SlideOverridePatch,
  SlidePlaceholderMapping,
  SlideQualityIssueCategory,
  TextAlignMode,
  TextBoxPlacementMode,
  ThemeMode,
  VerticalAlignMode,
} from '../types';
import {
  buildPptxBlob,
  parseUploadedPptxTemplate,
} from '../utils/documentEngine';
import { triggerBlobDownload } from '../utils/compilationEngine';
import { buildApiUrl, hasBackendApi } from '../utils/apiConfig';
import { renderScriptedText } from '../utils/mathText';
import { parseLocalSlideCommand } from '../utils/localSlideCommandParser';
import {
  buildPreGenerationValidationReport,
  buildQuestionSlideLines,
  buildSlideDeckPlan,
  computeIntelligentTextFit,
  DEFAULT_BULK_CONFIG,
  DEFAULT_LINE_SPACING_PCT,
  DEFAULT_OPTION_FONT_PT,
  DEFAULT_PARAGRAPH_SPACING_PT,
  DEFAULT_QUESTION_FONT_PT,
  getPresetPlacementBox,
  resolveSafeTextColorHex,
  type SlideLineSpec,
} from '../utils/slideDeckEngine';
import { PptValidationModal } from './PptValidationModal';
import {
  applyCommandToEditorState,
  formatScopeLabel,
  resolveEffectiveSlideConfig,
  type CommandApplicationResult,
  type SlideEditorState,
} from '../utils/slideCommandEngine';

interface PptInserterViewProps {
  template: PptxTemplate;
  onUpdateTemplate: (tpl: PptxTemplate) => void;
  questionSets: QuestionSet[];
  selectedSetId: string;
  onSelectSetId: (id: string) => void;
  onUploadQuestionFile: (file: File) => Promise<void>;
  onUpdateSetQuestions: (setId: string, questions: ExtractedQuestion[]) => void;
  theme: ThemeMode;
  onOpenDriveTemplate: () => void;
  onSavePptxToDrive: (params: {
    blob: Blob;
    fileName: string;
    slideCount: number;
    setId: string;
  }) => void;
  onRecordHistory: (
    deckName: string,
    slideCount: number,
    setId: string,
    sizeBytes?: number,
    blob?: Blob,
  ) => void;
  onToast: (message: string) => void;
}

interface EditorUndoSnapshot {
  state: SlideEditorState;
  setId?: string;
  questions?: ExtractedQuestion[];
}

interface PendingCommandPlan {
  prompt: string;
  response: PptCommandResponse;
  result: CommandApplicationResult;
  nextQuestions?: ExtractedQuestion[];
}

type ControlPanelTab = 'layout' | 'typography' | 'bulk';
type AssistantDrawerTab = 'presets' | 'saved' | 'history';
type ScopePickerMode = 'all' | 'current' | 'slide-range' | 'questions';

const SAVED_COMMANDS_STORAGE_KEY = 'alexandria_saved_ppt_commands_v1';
const COMMAND_HISTORY_STORAGE_KEY = 'alexandria_ppt_command_history_v1';

const FONT_FAMILIES = [
  'Arial',
  'Calibri',
  'Times New Roman',
  'Georgia',
  'Verdana',
  'Cambria',
  'Segoe UI',
  'Tahoma',
];

const FORMATTING_PRESETS = [
  {
    label: 'Teaching Board · 24pt bold · yellow options',
    prompt:
      'Insert questions on the right half of the slide, keep the left side empty for diagrams, set question font to Arial 24 pt bold white, make options 20 pt yellow (#FACC15), and preserve all logos, images and watermarks.',
  },
  {
    label: 'Justified + 10pt spacing + Heading',
    prompt:
      'Justify question paragraphs without forced justification, add 10 pt paragraph spacing, add a heading above every question, and maintain original question numbering.',
  },
  {
    label: '2-Column options · tight gaps',
    prompt:
      'Switch to full width, arrange options in two columns, reduce excessive gaps between options, and insert questions below the existing banner.',
  },
  {
    label: 'Shift 20px downward below banner',
    prompt:
      'Move question content 20 pixels downward and preserve all logos, images and watermarks.',
  },
  {
    label: '2 Questions/Slide + Answer Key',
    prompt:
      'Place 2 questions per slide in full width, add section slides, append answer key slides, and enable custom slide numbering.',
  },
];

const ROLE_LABELS: Record<SlideElementRole, string> = {
  title: 'Title',
  question: 'Question',
  options: 'Options',
  image: 'Image',
  header: 'Header',
  footer: 'Footer',
  logo: 'Logo',
  watermark: 'Watermark',
  decorative: 'Decorative',
};

const QC_CATEGORY_LABELS: Record<SlideQualityIssueCategory, string> = {
  overflow: 'Overflow',
  'missing-options': 'Missing Options',
  'missing-image': 'Missing Image',
  overlap: 'Overlap',
  'empty-slide': 'Empty Slide',
  numbering: 'Numbering',
  contrast: 'Text Contrast',
  duplicate: 'Duplicates',
};

function loadJsonStorage<T>(key: string, fallback: T): T {
  try {
    const raw = window.localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

export function PptInserterView({
  template,
  onUpdateTemplate,
  questionSets,
  selectedSetId,
  onSelectSetId,
  onUploadQuestionFile,
  onUpdateSetQuestions,
  theme,
  onOpenDriveTemplate,
  onSavePptxToDrive,
  onRecordHistory,
  onToast,
}: PptInserterViewProps) {
  const tplInputRef = useRef<HTMLInputElement>(null);
  const docInputRef = useRef<HTMLInputElement>(null);
  const previewCanvasRef = useRef<HTMLDivElement>(null);
  const [previewWidthPx, setPreviewWidthPx] = useState(640);

  const [selectedSlideIdx, setSelectedSlideIdx] = useState(
    () => template.slides[Math.min(2, template.slides.length - 1)]?.index ?? 1,
  );
  const [placeholderMapping, setPlaceholderMapping] =
    useState<SlidePlaceholderMapping>({});
  const [placementMode, setPlacementMode] =
    useState<TextBoxPlacementMode>('right-half');
  const [optionLayout, setOptionLayout] = useState<OptionLayoutMode>('stacked');
  const [customStyle, setCustomStyle] = useState<SlideCustomStyle>({});
  const [slideOverrides, setSlideOverrides] = useState<
    Record<number, SlideOverridePatch>
  >({});
  const [questionOverrides, setQuestionOverrides] = useState<
    Record<number, SlideOverridePatch>
  >({});

  const [activeControlTab, setActiveControlTab] =
    useState<ControlPanelTab>('layout');
  const [showElementAudit, setShowElementAudit] = useState(false);
  const [showQcDetails, setShowQcDetails] = useState(false);

  // Command Prompt Box AI Assistant state
  const [commandInput, setCommandInput] = useState('');
  const [isRunningCommand, setIsRunningCommand] = useState(false);
  const [commandError, setCommandError] = useState<string | null>(null);
  const [ambiguousHint, setAmbiguousHint] = useState<string | null>(null);
  const [pendingPlan, setPendingPlan] = useState<PendingCommandPlan | null>(
    null,
  );
  const [isPreviewingPending, setIsPreviewingPending] = useState(true);
  const [scopePickerMode, setScopePickerMode] =
    useState<ScopePickerMode>('all');
  const [scopeRangeFrom, setScopeRangeFrom] = useState(1);
  const [scopeRangeTo, setScopeRangeTo] = useState(3);
  const [scopeQuestionsText, setScopeQuestionsText] = useState('1, 2');
  const [assistantTab, setAssistantTab] =
    useState<AssistantDrawerTab>('presets');

  // Save Custom Command inline prompt
  const [isSavingCommand, setIsSavingCommand] = useState(false);
  const [saveCommandName, setSaveCommandName] = useState('');
  const [savedCommands, setSavedCommands] = useState<SavedCustomCommand[]>(() =>
    loadJsonStorage<SavedCustomCommand[]>(SAVED_COMMANDS_STORAGE_KEY, []),
  );
  const [commandHistory, setCommandHistory] = useState<CommandHistoryEntry[]>(
    () => loadJsonStorage<CommandHistoryEntry[]>(COMMAND_HISTORY_STORAGE_KEY, []),
  );

  // Multi-step Undo & Redo stacks
  const [undoStack, setUndoStack] = useState<EditorUndoSnapshot[]>([]);
  const [redoStack, setRedoStack] = useState<EditorUndoSnapshot[]>([]);

  const [fromNum, setFromNum] = useState(1);
  const [toNum, setToNum] = useState(5);
  const [fontSizePt, setFontSizePt] = useState(DEFAULT_QUESTION_FONT_PT);
  const [optionFontSizePt, setOptionFontSizePt] = useState(
    DEFAULT_OPTION_FONT_PT,
  );
  const [autoFit, setAutoFit] = useState(true);
  const [includePassages, setIncludePassages] = useState(false);
  const [bulkConfig, setBulkConfig] = useState<BulkGenerationConfig>({
    ...DEFAULT_BULK_CONFIG,
  });

  const [currentSlide, setCurrentSlide] = useState(1);
  const [isGenerating, setIsGenerating] = useState(false);
  const [isUploadingDoc, setIsUploadingDoc] = useState(false);
  const [genProgress, setGenProgress] = useState(0);
  const [genStatusLabel, setGenStatusLabel] = useState('');
  const [pendingExportMode, setPendingExportMode] = useState<
    null | 'download' | 'generate' | 'drive'
  >(null);

  // Persist saved commands & recent history to localStorage
  useEffect(() => {
    try {
      window.localStorage.setItem(
        SAVED_COMMANDS_STORAGE_KEY,
        JSON.stringify(savedCommands),
      );
    } catch {
      // Ignore storage quota errors
    }
  }, [savedCommands]);

  useEffect(() => {
    try {
      window.localStorage.setItem(
        COMMAND_HISTORY_STORAGE_KEY,
        JSON.stringify(commandHistory),
      );
    } catch {
      // Ignore storage quota errors
    }
  }, [commandHistory]);

  const activeSet =
    questionSets.find((s) => s.id === selectedSetId) ?? questionSets[0];

  // Observe preview canvas width for true 1:1 PowerPoint point-to-pixel fidelity
  useEffect(() => {
    const el = previewCanvasRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver((entries) => {
      const w = entries[0]?.contentRect?.width;
      if (w && w > 120) {
        setPreviewWidthPx(w);
      }
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  // Sync selected slide index whenever a new template is uploaded (local or Google Drive)
  useEffect(() => {
    if (template.isUploadedMaster) {
      const preferred =
        template.slides.find((s) => (s.textBoxes?.length ?? 0) > 0) ??
        template.slides[0];
      const nextIdx = preferred?.index ?? 1;
      setSelectedSlideIdx(nextIdx);
      setPlaceholderMapping(
        preferred?.suggestedMapping ?? {
          questionBoxIndex: preferred?.defaultTextBoxIndex,
        },
      );
      setPlacementMode(
        (preferred?.textBoxes?.length ?? 0) > 0 ? 'template' : 'right-half',
      );
    } else {
      const fallbackIdx =
        template.slides[Math.min(2, template.slides.length - 1)]?.index ?? 1;
      setSelectedSlideIdx(fallbackIdx);
      setPlaceholderMapping({});
    }
  }, [template.id, template.isUploadedMaster, template.slides]);

  const selectedSlideMeta =
    template.slides.find((s) => s.index === selectedSlideIdx) ??
    template.slides[0];

  // Sync placeholder mapping when user switches slides within an uploaded template
  useEffect(() => {
    if (!template.isUploadedMaster) return;
    const boxes = selectedSlideMeta?.textBoxes ?? [];
    setPlaceholderMapping(
      selectedSlideMeta?.suggestedMapping ?? {
        questionBoxIndex: selectedSlideMeta?.defaultTextBoxIndex,
      },
    );
    if (boxes.length === 0 && placementMode === 'template') {
      setPlacementMode('right-half');
    }
  }, [
    selectedSlideIdx,
    template.isUploadedMaster,
    selectedSlideMeta,
    placementMode,
  ]);

  const sampleList = activeSet?.questions ?? [];
  const availableQuestionCount = Math.max(1, sampleList.length);

  useEffect(() => {
    setFromNum(1);
    setToNum(availableQuestionCount);
    setCurrentSlide(1);
  }, [activeSet?.id, availableQuestionCount]);

  // Snapshot of committed editor state
  const committedState: SlideEditorState = useMemo(
    () => ({
      placementMode,
      optionLayout,
      fontSizePt,
      optionFontSizePt,
      autoFit,
      includePassages,
      fromNum,
      toNum,
      selectedSlideIdx,
      customStyle,
      bulkConfig,
      slideOverrides,
      questionOverrides,
    }),
    [
      placementMode,
      optionLayout,
      fontSizePt,
      optionFontSizePt,
      autoFit,
      includePassages,
      fromNum,
      toNum,
      selectedSlideIdx,
      customStyle,
      bulkConfig,
      slideOverrides,
      questionOverrides,
    ],
  );

  // Active state shown in Live Preview (switches seamlessly to proposed plan when previewing!)
  const isShowingPendingPreview = Boolean(pendingPlan && isPreviewingPending);
  const displayState: SlideEditorState = isShowingPendingPreview
    ? pendingPlan!.result.nextState
    : committedState;

  const displayQuestionsSource =
    isShowingPendingPreview && pendingPlan?.nextQuestions
      ? pendingPlan.nextQuestions
      : sampleList;

  const displayAvailableCount = Math.max(1, displayQuestionsSource.length);
  const safeFrom = Math.max(
    1,
    Math.min(displayState.fromNum, displayAvailableCount),
  );
  const safeTo = Math.max(
    safeFrom,
    Math.min(displayState.toNum, displayAvailableCount),
  );

  const rangedQuestions = useMemo(
    () =>
      displayQuestionsSource.slice(safeFrom - 1, safeTo).map((base, idx) => ({
        ...base,
        number: base.number || safeFrom + idx,
      })),
    [displayQuestionsSource, safeFrom, safeTo],
  );

  const explanationsInRange = useMemo(
    () =>
      rangedQuestions.filter((q) => Boolean(q.explanation?.trim())).length,
    [rangedQuestions],
  );

  // Unified slide deck plan shared across Preview, QC, OOXML Export, and PptxGenJS Export
  const deckPlan = useMemo(
    () =>
      buildSlideDeckPlan({
        questions: rangedQuestions,
        subjectLabel: activeSet?.subject ?? 'Question Set',
        bulkConfig: displayState.bulkConfig,
        questionPrefix: displayState.customStyle.questionPrefix,
      }),
    [
      rangedQuestions,
      activeSet?.subject,
      displayState.bulkConfig,
      displayState.customStyle.questionPrefix,
    ],
  );

  const totalSlides = Math.max(1, deckPlan.length);
  const clampedCurrent = Math.max(1, Math.min(currentSlide, totalSlides));
  const activeSlidePlan = deckPlan[clampedCurrent - 1];

  useEffect(() => {
    if (currentSlide > totalSlides) {
      setCurrentSlide(totalSlides);
    }
  }, [currentSlide, totalSlides]);

  // Keyboard ArrowLeft / ArrowRight navigation for the live slide preview
  useEffect(() => {
    const onKeyDown = (e: globalThis.KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (
        target &&
        (target.tagName === 'INPUT' ||
          target.tagName === 'TEXTAREA' ||
          target.tagName === 'SELECT' ||
          target.isContentEditable)
      ) {
        return;
      }
      if (e.key === 'ArrowLeft') {
        setCurrentSlide((c) => Math.max(1, c - 1));
      } else if (e.key === 'ArrowRight') {
        setCurrentSlide((c) => Math.min(totalSlides, c + 1));
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [totalSlides]);

  const detectedBoxes = selectedSlideMeta?.textBoxes ?? [];
  const detectedElements = selectedSlideMeta?.elements ?? [];
  const protectedElements = detectedElements.filter((el) => el.protected);
  const detectedImagePlaceholders = detectedElements.filter(
    (el) => el.role === 'image',
  );

  const targetTextBoxIndex =
    placeholderMapping.questionBoxIndex ??
    selectedSlideMeta?.defaultTextBoxIndex;

  const selectedTextBox =
    detectedBoxes.find((b) => b.shapeIndex === targetTextBoxIndex) ??
    detectedBoxes[0];

  // Resolve active slide's effective merged style (global + slideOverrides + questionOverrides)
  const effectiveActiveSlide = useMemo(
    () =>
      resolveEffectiveSlideConfig({
        slideIndex: activeSlidePlan?.slideIndex ?? clampedCurrent,
        questions: activeSlidePlan?.questions ?? [],
        basePlacementMode: displayState.placementMode,
        baseOptionLayout: displayState.optionLayout,
        baseCustomStyle: displayState.customStyle,
        slideOverrides: displayState.slideOverrides,
        questionOverrides: displayState.questionOverrides,
      }),
    [activeSlidePlan, clampedCurrent, displayState],
  );

  const activePlacementMode = effectiveActiveSlide.placementMode;
  const activeOptionLayout = effectiveActiveSlide.optionLayout;
  const activeCustomStyle = effectiveActiveSlide.customStyle;

  const mappedOptionsBox =
    activePlacementMode === 'template' &&
    placeholderMapping.optionsBoxIndex !== undefined &&
    placeholderMapping.optionsBoxIndex !== targetTextBoxIndex
      ? detectedBoxes.find(
          (b) => b.shapeIndex === placeholderMapping.optionsBoxIndex,
        )
      : undefined;

  const mappedTitleBox =
    activePlacementMode === 'template' &&
    placeholderMapping.titleBoxIndex !== undefined &&
    placeholderMapping.titleBoxIndex !== targetTextBoxIndex &&
    placeholderMapping.titleBoxIndex !== placeholderMapping.optionsBoxIndex
      ? detectedBoxes.find(
          (b) => b.shapeIndex === placeholderMapping.titleBoxIndex,
        )
      : undefined;

  const slideWidthPt = template.slideWidthEmu
    ? template.slideWidthEmu / 12700
    : 960;
  const slideHeightPt = template.slideHeightEmu
    ? template.slideHeightEmu / 12700
    : 540;

  const effectiveQuestionPt =
    activeCustomStyle.questionFontSizePt ?? displayState.fontSizePt;
  const effectiveOptionPt =
    activeCustomStyle.optionFontSizePt ?? displayState.optionFontSizePt;
  const lineSpacingPct =
    activeCustomStyle.lineSpacingPct ?? DEFAULT_LINE_SPACING_PCT;
  const paragraphSpacingPt =
    activeCustomStyle.paragraphSpacingPt ?? DEFAULT_PARAGRAPH_SPACING_PT;
  const optionSpacingPt = activeCustomStyle.optionSpacingPt;
  const marginLeftPt = activeCustomStyle.marginLeftPt ?? 8;
  const marginRightPt = activeCustomStyle.marginRightPt ?? 8;
  const marginTopPt = activeCustomStyle.marginTopPt ?? 6;
  const marginBottomPt = activeCustomStyle.marginBottomPt ?? 6;
  const verticalAlign: VerticalAlignMode =
    activeCustomStyle.verticalAlign ?? 'top';

  const basePlacementBox: CustomBoxRect = useMemo(() => {
    if (activeCustomStyle.customBox) {
      return {
        xPct: Math.max(0, Math.min(90, activeCustomStyle.customBox.xPct)),
        yPct: Math.max(0, Math.min(90, activeCustomStyle.customBox.yPct)),
        wPct: Math.max(10, Math.min(100, activeCustomStyle.customBox.wPct)),
        hPct: Math.max(10, Math.min(100, activeCustomStyle.customBox.hPct)),
      };
    }
    if (activePlacementMode === 'template' && selectedTextBox) {
      return {
        xPct: selectedTextBox.xPct,
        yPct: selectedTextBox.yPct,
        wPct: selectedTextBox.wPct,
        hPct: selectedTextBox.hPct,
      };
    }
    return getPresetPlacementBox(activePlacementMode);
  }, [activeCustomStyle.customBox, activePlacementMode, selectedTextBox]);

  // Compute lines & intelligent fit for the active preview slide
  const activeSlidePreviewData = useMemo(() => {
    if (!activeSlidePlan) {
      const fallbackLines: SlideLineSpec[] = [
        {
          text: 'Upload a Word (.docx) or PDF file, or choose a question set to preview.',
          kind: 'stem',
        },
      ];
      const fit = computeIntelligentTextFit({
        lines: fallbackLines,
        baseQuestionPt: effectiveQuestionPt,
        baseOptionPt: effectiveOptionPt,
        baseLineSpacingPct: lineSpacingPct,
        baseParagraphSpacingPt: paragraphSpacingPt,
        baseOptionSpacingPt: optionSpacingPt,
        marginLeftPt,
        marginRightPt,
        marginTopPt,
        marginBottomPt,
        box: basePlacementBox,
        safeZone: selectedSlideMeta?.safeContentZone,
        autoFit: displayState.autoFit,
        allowBoxExpansion:
          activePlacementMode !== 'template' && !activeCustomStyle.customBox,
        boldStem: activeCustomStyle.boldStem,
        boldOptions: activeCustomStyle.boldOptions,
        slideWidthPt,
        slideHeightPt,
      });
      return {
        mainLines: fallbackLines,
        optionLines: [] as SlideLineSpec[],
        mainFit: fit,
        optFit: null as ReturnType<typeof computeIntelligentTextFit> | null,
      };
    }

    if (activeSlidePlan.kind === 'section') {
      const sectionLines: SlideLineSpec[] = [
        { text: activeSlidePlan.title, kind: 'title' },
        ...(activeSlidePlan.subtitle
          ? [{ text: activeSlidePlan.subtitle, kind: 'body' as const }]
          : []),
      ];
      const sectionBox: CustomBoxRect = selectedSlideMeta?.safeContentZone
        ? {
            xPct: selectedSlideMeta.safeContentZone.xPct + 4,
            yPct: Math.max(24, selectedSlideMeta.safeContentZone.yPct + 14),
            wPct: Math.max(40, selectedSlideMeta.safeContentZone.wPct - 8),
            hPct: Math.min(48, selectedSlideMeta.safeContentZone.hPct - 20),
          }
        : { xPct: 10, yPct: 30, wPct: 80, hPct: 40 };

      const fit = computeIntelligentTextFit({
        lines: sectionLines,
        baseQuestionPt: Math.min(36, effectiveQuestionPt + 6),
        baseOptionPt: effectiveOptionPt,
        baseLineSpacingPct: lineSpacingPct,
        baseParagraphSpacingPt: Math.max(8, paragraphSpacingPt),
        marginLeftPt,
        marginRightPt,
        marginTopPt,
        marginBottomPt,
        box: sectionBox,
        safeZone: selectedSlideMeta?.safeContentZone,
        autoFit: displayState.autoFit,
        allowBoxExpansion: false,
        boldStem: true,
        slideWidthPt,
        slideHeightPt,
      });
      return {
        mainLines: sectionLines,
        optionLines: [] as SlideLineSpec[],
        mainFit: fit,
        optFit: null,
      };
    }

    if (
      activeSlidePlan.kind === 'answer' ||
      activeSlidePlan.kind === 'explanation'
    ) {
      const auxLines: SlideLineSpec[] = [
        { text: activeSlidePlan.title, kind: 'title' },
        ...(activeSlidePlan.lines ?? []).map((line) => ({
          text: line,
          kind: 'body' as const,
        })),
      ];
      const auxBox: CustomBoxRect = selectedSlideMeta?.safeContentZone ?? {
        xPct: 6,
        yPct: 11,
        wPct: 88,
        hPct: 76,
      };
      const fit = computeIntelligentTextFit({
        lines: auxLines,
        baseQuestionPt: Math.min(26, effectiveQuestionPt),
        baseOptionPt: Math.max(13, effectiveOptionPt - 2),
        baseLineSpacingPct: lineSpacingPct,
        baseParagraphSpacingPt: paragraphSpacingPt,
        marginLeftPt,
        marginRightPt,
        marginTopPt,
        marginBottomPt,
        box: auxBox,
        safeZone: selectedSlideMeta?.safeContentZone,
        autoFit: displayState.autoFit,
        allowBoxExpansion: true,
        boldStem: true,
        slideWidthPt,
        slideHeightPt,
      });
      return {
        mainLines: auxLines,
        optionLines: [] as SlideLineSpec[],
        mainFit: fit,
        optFit: null,
      };
    }

    const { combined, stemOnly, optionsOnly } = buildQuestionSlideLines({
      questions: activeSlidePlan.questions,
      optionLayout: activeOptionLayout,
      includePassages: displayState.includePassages,
      customStyle: activeCustomStyle,
    });

    const hasSeparateOptions = Boolean(mappedOptionsBox);
    const mainLines = hasSeparateOptions ? stemOnly : combined;

    const mainFit = computeIntelligentTextFit({
      lines: mainLines,
      baseQuestionPt: effectiveQuestionPt,
      baseOptionPt: effectiveOptionPt,
      baseLineSpacingPct: lineSpacingPct,
      baseParagraphSpacingPt: paragraphSpacingPt,
      baseOptionSpacingPt: optionSpacingPt,
      marginLeftPt,
      marginRightPt,
      marginTopPt,
      marginBottomPt,
      box: basePlacementBox,
      safeZone: selectedSlideMeta?.safeContentZone,
      autoFit: displayState.autoFit,
      allowBoxExpansion:
        activePlacementMode !== 'template' && !activeCustomStyle.customBox,
      boldStem: activeCustomStyle.boldStem,
      boldOptions: activeCustomStyle.boldOptions,
      slideWidthPt,
      slideHeightPt,
    });

    const optFit =
      hasSeparateOptions && mappedOptionsBox
        ? computeIntelligentTextFit({
            lines: optionsOnly,
            baseQuestionPt: effectiveQuestionPt,
            baseOptionPt: effectiveOptionPt,
            baseLineSpacingPct: lineSpacingPct,
            baseParagraphSpacingPt: paragraphSpacingPt,
            baseOptionSpacingPt: optionSpacingPt,
            marginLeftPt,
            marginRightPt,
            marginTopPt,
            marginBottomPt,
            box: {
              xPct: mappedOptionsBox.xPct,
              yPct: mappedOptionsBox.yPct,
              wPct: mappedOptionsBox.wPct,
              hPct: mappedOptionsBox.hPct,
            },
            safeZone: selectedSlideMeta?.safeContentZone,
            autoFit: displayState.autoFit,
            allowBoxExpansion: false,
            boldStem: activeCustomStyle.boldStem,
            boldOptions: activeCustomStyle.boldOptions,
            slideWidthPt,
            slideHeightPt,
          })
        : null;

    return {
      mainLines,
      optionLines: hasSeparateOptions ? optionsOnly : [],
      mainFit,
      optFit,
    };
  }, [
    activeSlidePlan,
    activeOptionLayout,
    activePlacementMode,
    activeCustomStyle,
    displayState.includePassages,
    displayState.autoFit,
    mappedOptionsBox,
    effectiveQuestionPt,
    effectiveOptionPt,
    lineSpacingPct,
    paragraphSpacingPt,
    optionSpacingPt,
    marginLeftPt,
    marginRightPt,
    marginTopPt,
    marginBottomPt,
    basePlacementBox,
    selectedSlideMeta?.safeContentZone,
    slideWidthPt,
    slideHeightPt,
  ]);

  const slideBgHex = template.isUploadedMaster
    ? selectedSlideMeta?.bgColorHex ?? '#000000'
    : activePlacementMode === 'right-half' || activePlacementMode === 'left-half'
      ? '#000000'
      : theme === 'dark'
        ? '#0B0F1A'
        : '#FFFFFF';

  const hasFullBleedImageBg = Boolean(
    template.isUploadedMaster &&
      (selectedSlideMeta?.images ?? []).some(
        (img) => img.isBackground || (img.wPct >= 85 && img.hPct >= 85),
      ),
  );

  const defaultBoardTextColor = resolveSafeTextColorHex({
    bgHex: slideBgHex,
    templateSampleHex: template.isUploadedMaster
      ? selectedTextBox?.colorHex
      : undefined,
    hasFullBleedImageBg,
  });

  const stemTextColor = activeCustomStyle.textColorHex || defaultBoardTextColor;
  const optionTextColor =
    activeCustomStyle.optionColorHex ||
    activeCustomStyle.textColorHex ||
    defaultBoardTextColor;

  // Comprehensive Pre-Generation Validation Report across the ENTIRE deck plan
  const validationReport = useMemo(
    () =>
      buildPreGenerationValidationReport({
        questions: rangedQuestions,
        deckPlan,
        slideMeta: selectedSlideMeta,
        placementMode: displayState.placementMode,
        placeholderMapping,
        optionLayout: displayState.optionLayout,
        includePassages: displayState.includePassages,
        customStyle: displayState.customStyle,
        questionFontSizePt:
          displayState.customStyle.questionFontSizePt ?? displayState.fontSizePt,
        optionFontSizePt:
          displayState.customStyle.optionFontSizePt ??
          displayState.optionFontSizePt,
        autoFit: displayState.autoFit,
        effectiveBgHex: slideBgHex,
        effectiveTextHex: stemTextColor,
        effectiveOptionHex: optionTextColor,
        slideWidthEmu: template.slideWidthEmu,
        slideHeightEmu: template.slideHeightEmu,
      }),
    [
      rangedQuestions,
      deckPlan,
      selectedSlideMeta,
      displayState,
      placeholderMapping,
      slideBgHex,
      stemTextColor,
      optionTextColor,
      template.slideWidthEmu,
      template.slideHeightEmu,
    ],
  );

  const qualityIssues = validationReport.allIssues;

  const qcByCategory = useMemo(() => {
    const map = new Map<SlideQualityIssueCategory, number>();
    for (const iss of qualityIssues) {
      map.set(iss.category, (map.get(iss.category) ?? 0) + 1);
    }
    return map;
  }, [qualityIssues]);

  const deckCounts = useMemo(() => {
    let qSlides = 0;
    let secSlides = 0;
    let ansSlides = 0;
    let expSlides = 0;
    for (const s of deckPlan) {
      if (s.kind === 'question') qSlides++;
      else if (s.kind === 'section') secSlides++;
      else if (s.kind === 'answer') ansSlides++;
      else if (s.kind === 'explanation') expSlides++;
    }
    return { qSlides, secSlides, ansSlides, expSlides };
  }, [deckPlan]);

  const scopedOverrideCount =
    Object.keys(slideOverrides).length + Object.keys(questionOverrides).length;
  const hasCustomStyleOverrides =
    Object.keys(customStyle).length > 0 || scopedOverrideCount > 0;

  const commitEditorState = (
    next: SlideEditorState,
    options?: {
      pushHistory?: boolean;
      nextQuestions?: ExtractedQuestion[];
      clearPending?: boolean;
    },
  ) => {
    if (options?.pushHistory !== false) {
      const snap: EditorUndoSnapshot = {
        state: {
          ...committedState,
          customStyle: { ...committedState.customStyle },
          bulkConfig: { ...committedState.bulkConfig },
          slideOverrides: { ...committedState.slideOverrides },
          questionOverrides: { ...committedState.questionOverrides },
        },
        setId: activeSet?.id,
        questions: options?.nextQuestions
          ? sampleList.map((q) => ({ ...q }))
          : undefined,
      };
      setUndoStack((prev) => [...prev.slice(-24), snap]);
      setRedoStack([]);
    }

    setPlacementMode(next.placementMode);
    setOptionLayout(next.optionLayout);
    setFontSizePt(next.fontSizePt);
    setOptionFontSizePt(next.optionFontSizePt);
    setAutoFit(next.autoFit);
    setIncludePassages(next.includePassages);
    setFromNum(next.fromNum);
    setToNum(next.toNum);
    setSelectedSlideIdx(next.selectedSlideIdx);
    setCustomStyle(next.customStyle);
    setBulkConfig(next.bulkConfig);
    setSlideOverrides(next.slideOverrides);
    setQuestionOverrides(next.questionOverrides);

    if (options?.nextQuestions && activeSet) {
      onUpdateSetQuestions(activeSet.id, options.nextQuestions);
      setFromNum(1);
      setToNum(options.nextQuestions.length);
      setCurrentSlide(1);
    }

    if (options?.clearPending !== false) {
      setPendingPlan(null);
    }
  };

  const updateCustomStyle = (patch: Partial<SlideCustomStyle>) => {
    setCustomStyle((prev) => ({ ...prev, ...patch }));
  };

  const updateCustomBoxField = (field: keyof CustomBoxRect, value: number) => {
    const clamped = Math.max(0, Math.min(100, value));
    setCustomStyle((prev) => {
      const current = prev.customBox ?? basePlacementBox;
      return {
        ...prev,
        customBox: {
          ...current,
          [field]: clamped,
        },
      };
    });
  };

  const handleTemplateUpload = async (files: FileList | null) => {
    const file = files?.[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.pptx')) {
      onToast('Unsupported template file. Please upload a .pptx PowerPoint file.');
      return;
    }
    if (file.size === 0 || file.size > 50 * 1024 * 1024) {
      onToast('Template file must be non-empty and under 50 MB.');
      return;
    }
    try {
      const parsed = await parseUploadedPptxTemplate(file);
      onUpdateTemplate(parsed);
      const firstSlide = parsed.slides[0];
      const detectedCount = firstSlide?.elements?.length ?? 0;
      onToast(
        `Loaded master template: ${parsed.fileName} (${parsed.slideCount} slide${parsed.slideCount === 1 ? '' : 's'}, ${detectedCount} layout element${detectedCount === 1 ? '' : 's'} detected)`,
      );
    } catch {
      onToast('Could not read PPTX template. Please upload a valid .pptx file.');
    }
  };

  const handleQuestionFileUpload = async (files: FileList | null) => {
    const file = files?.[0];
    if (!file) return;
    const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
    if (!['docx', 'pdf', 'txt'].includes(ext)) {
      onToast('Unsupported question file. Please upload a .docx, .pdf, or .txt file.');
      return;
    }
    if (file.size === 0 || file.size > 50 * 1024 * 1024) {
      onToast('Question file must be non-empty and under 50 MB.');
      return;
    }
    setIsUploadingDoc(true);
    try {
      await onUploadQuestionFile(file);
    } finally {
      setIsUploadingDoc(false);
    }
  };

  const buildDeckQuestions = (
    overrideQuestions?: ExtractedQuestion[],
    overrideFrom?: number,
    overrideTo?: number,
  ) => {
    const src = overrideQuestions ?? sampleList;
    const totalAvailable = Math.max(1, src.length);
    const f = Math.max(1, Math.min(overrideFrom ?? safeFrom, totalAvailable));
    const t = Math.max(f, Math.min(overrideTo ?? safeTo, totalAvailable));
    const list = src.slice(f - 1, t).map((base, idx) => ({
      ...base,
      number: base.number || f + idx,
    }));
    return { list, rangeFrom: f, rangeTo: t };
  };

  const handleGenerateAndDownload = async (
    downloadImmediately: boolean,
    overrideState?: SlideEditorState,
    overrideQuestions?: ExtractedQuestion[],
  ) => {
    if (!activeSet) {
      onToast('Please select or upload a question set first.');
      return;
    }
    const st = overrideState ?? committedState;
    const {
      list: deckQuestions,
      rangeFrom,
      rangeTo,
    } = buildDeckQuestions(overrideQuestions, st.fromNum, st.toNum);
    if (deckQuestions.length === 0) {
      onToast('No questions available in selected set.');
      return;
    }

    const plannedDeck = buildSlideDeckPlan({
      questions: deckQuestions,
      subjectLabel: activeSet.subject ?? 'Question Set',
      bulkConfig: st.bulkConfig,
      questionPrefix: st.customStyle.questionPrefix,
    });
    const outputSlideCount = Math.max(1, plannedDeck.length);

    setIsGenerating(true);
    setGenProgress(5);
    setGenStatusLabel(
      `Preparing ${outputSlideCount} editable slide${outputSlideCount === 1 ? '' : 's'}...`,
    );

    const safeBaseName = (activeSet.sourceFileName || activeSet.name || 'Alexandria_Deck')
      .replace(/\.[^.]+$/, '');
    const deckName = `${safeBaseName}_Slides_Q${rangeFrom}-${rangeTo}.pptx`;

    try {
      const blob = await buildPptxBlob({
        deckName,
        templateName: template.fileName,
        template,
        slideLayoutIndex: st.selectedSlideIdx,
        targetTextBoxIndex,
        placeholderMapping,
        placementMode: st.placementMode,
        optionLayout: st.optionLayout,
        customStyle: st.customStyle,
        slideOverrides: st.slideOverrides,
        questionOverrides: st.questionOverrides,
        subjectLabel: activeSet.subject,
        questions: deckQuestions,
        fontSizePt: st.fontSizePt,
        optionFontSizePt: st.optionFontSizePt,
        autoFit: st.autoFit,
        includePassages: st.includePassages,
        includeAnswerKeySlide: st.bulkConfig.includeAnswerSlides,
        bulkConfig: st.bulkConfig,
        darkTheme: theme === 'dark',
        onProgress: (cur, tot) => {
          const pct = Math.max(
            5,
            Math.min(99, Math.round((cur / Math.max(1, tot)) * 100)),
          );
          setGenProgress(pct);
          setGenStatusLabel(`Building editable slide ${cur} of ${tot}...`);
        },
      });

      setGenProgress(100);
      if (downloadImmediately) {
        triggerBlobDownload(blob, deckName);
        onToast(
          `Downloaded ${deckName} (${outputSlideCount} editable slide${outputSlideCount === 1 ? '' : 's'})`,
        );
      } else {
        onToast(
          `Generated ${deckName} (${outputSlideCount} slides) and saved to History — click Download Final PPTX to save locally`,
        );
      }
      onRecordHistory(
        deckName,
        outputSlideCount,
        activeSet.id,
        blob.size,
        blob,
      );
    } catch {
      setGenProgress(0);
      onToast('Unable to generate PPTX file. Please try again.');
    } finally {
      setGenStatusLabel('');
      setIsGenerating(false);
    }
  };

  const handleSaveToDrive = async () => {
    if (!activeSet) {
      onToast('Please select or upload a question set first.');
      return;
    }
    const { list: deckQuestions, rangeFrom, rangeTo } = buildDeckQuestions();
    if (deckQuestions.length === 0) {
      onToast('No questions available in selected set.');
      return;
    }
    const outputSlideCount = Math.max(1, deckPlan.length);
    const safeBaseName = (activeSet.sourceFileName || activeSet.name || 'Alexandria_Deck')
      .replace(/\.[^.]+$/, '');
    const deckName = `${safeBaseName}_Slides_Q${rangeFrom}-${rangeTo}.pptx`;
    setIsGenerating(true);
    setGenProgress(5);
    setGenStatusLabel(
      `Preparing ${outputSlideCount} slide${outputSlideCount === 1 ? '' : 's'} for Drive...`,
    );
    try {
      const blob = await buildPptxBlob({
        deckName,
        templateName: template.fileName,
        template,
        slideLayoutIndex: committedState.selectedSlideIdx,
        targetTextBoxIndex,
        placeholderMapping,
        placementMode: committedState.placementMode,
        optionLayout: committedState.optionLayout,
        customStyle: committedState.customStyle,
        slideOverrides: committedState.slideOverrides,
        questionOverrides: committedState.questionOverrides,
        subjectLabel: activeSet.subject,
        questions: deckQuestions,
        fontSizePt: committedState.fontSizePt,
        optionFontSizePt: committedState.optionFontSizePt,
        autoFit: committedState.autoFit,
        includePassages: committedState.includePassages,
        includeAnswerKeySlide: committedState.bulkConfig.includeAnswerSlides,
        bulkConfig: committedState.bulkConfig,
        darkTheme: theme === 'dark',
        onProgress: (cur, tot) => {
          const pct = Math.max(
            5,
            Math.min(99, Math.round((cur / Math.max(1, tot)) * 100)),
          );
          setGenProgress(pct);
          setGenStatusLabel(`Building slide ${cur} of ${tot}...`);
        },
      });
      setGenProgress(100);
      onSavePptxToDrive({
        blob,
        fileName: deckName,
        slideCount: outputSlideCount,
        setId: activeSet.id,
      });
    } catch {
      setGenProgress(0);
      onToast('Unable to build PPTX deck for Google Drive.');
    } finally {
      setGenStatusLabel('');
      setIsGenerating(false);
    }
  };

  const buildManualScopeOverride = (): CommandTargetScope | undefined => {
    if (scopePickerMode === 'current') {
      return { type: 'current-slide', slideIndex: clampedCurrent };
    }
    if (scopePickerMode === 'slide-range') {
      const f = Math.max(1, Math.min(totalSlides, scopeRangeFrom));
      const t = Math.max(f, Math.min(totalSlides, scopeRangeTo));
      return { type: 'slide-range', fromSlide: f, toSlide: t };
    }
    if (scopePickerMode === 'questions') {
      const nums = Array.from(
        new Set(
          (scopeQuestionsText.match(/\d+/g) ?? [])
            .map((n) => Number(n))
            .filter((n) => n >= 1),
        ),
      );
      if (nums.length > 0) {
        return { type: 'questions', questionNumbers: nums };
      }
    }
    return undefined;
  };

  /**
   * Analyzes a natural-language prompt via Gemini API (/api/ppt-command) when available,
   * or deterministic local parser on static-only hosts (GitHub Pages).
   * In 'preview' mode, computes and displays the structured plan + live before/after preview.
   * In 'apply' mode, commits immediately if unambiguous and concrete changes were produced.
   */
  const handleAnalyzeCommand = async (
    mode: 'preview' | 'apply',
    overridePrompt?: string,
    engineHint?: 'preset',
  ) => {
    const promptText = (overridePrompt ?? commandInput).trim();
    if (!promptText || isRunningCommand) return;

    setIsRunningCommand(true);
    setCommandError(null);
    setAmbiguousHint(null);

    try {
      let data: PptCommandResponse & { error?: string };

      if (!hasBackendApi()) {
        // Static-only host (GitHub Pages without VITE_API_BASE_URL): route directly
        // to the deterministic client engine with zero 404 console errors.
        data = parseLocalSlideCommand(promptText, {
          currentSlideIndex: clampedCurrent,
        });
      } else {
        const res = await fetch(buildApiUrl('/api/ppt-command'), {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            prompt: promptText,
            currentSettings: {
              templateFileName: template.fileName,
              isUploadedMaster: Boolean(template.isUploadedMaster),
              selectedSlideIdx: committedState.selectedSlideIdx,
              currentSlideIndex: clampedCurrent,
              totalSlides,
              slideCount: template.slideCount,
              placementMode: committedState.placementMode,
              optionLayout: committedState.optionLayout,
              fontSizePt: committedState.fontSizePt,
              optionFontSizePt: committedState.optionFontSizePt,
              autoFit: committedState.autoFit,
              includePassages: committedState.includePassages,
              bulkConfig: committedState.bulkConfig,
              fromNum: safeFrom,
              toNum: safeTo,
              totalQuestions: activeSet?.totalCount ?? sampleList.length,
              safeContentZone: selectedSlideMeta?.safeContentZone,
              customStyle: committedState.customStyle,
            },
            questions: sampleList,
          }),
        });

        const contentType = res.headers.get('content-type') ?? '';

        if (
          (res.status === 404 || res.status === 405) &&
          !contentType.includes('application/json')
        ) {
          data = parseLocalSlideCommand(promptText, {
            currentSlideIndex: clampedCurrent,
          });
        } else if (!contentType.includes('application/json')) {
          data = parseLocalSlideCommand(promptText, {
            currentSlideIndex: clampedCurrent,
          });
        } else {
          data = (await res.json()) as PptCommandResponse & { error?: string };
          if (!res.ok) {
            throw new Error(data.error || 'Could not interpret prompt command.');
          }
        }
      }

      if (engineHint === 'preset' && !data.sourceEngine) {
        data.sourceEngine = 'preset';
      }

      if (data.ambiguous) {
        setPendingPlan(null);
        setAmbiguousHint(
          data.clarificationMessage ||
            data.summary ||
            'Please provide a more specific PowerPoint formatting instruction.',
        );
        return;
      }

      // Prepare optional content edit payload (ONLY if explicitly requested)
      let nextQuestions: ExtractedQuestion[] | undefined;
      if (
        data.modifyQuestions &&
        Array.isArray(data.updatedQuestions) &&
        data.updatedQuestions.length > 0 &&
        activeSet
      ) {
        nextQuestions = data.updatedQuestions.map((uq, idx) => {
          const existing =
            sampleList.find((q) => q.id === uq.id) ?? sampleList[idx];
          const opts: [string, string, string, string] = [
            uq.options?.[0] ?? existing?.options[0] ?? '',
            uq.options?.[1] ?? existing?.options[1] ?? '',
            uq.options?.[2] ?? existing?.options[2] ?? '',
            uq.options?.[3] ?? existing?.options[3] ?? '',
          ];
          return {
            ...(existing ?? {
              confidence: 98,
              sourceSetName: activeSet.sourceFileName.replace(/\.[^.]+$/, ''),
            }),
            id: uq.id || existing?.id || `cmd-q-${Date.now()}-${idx + 1}`,
            number: uq.number || idx + 1,
            stem: uq.stem,
            options: opts,
          };
        });
      }

      // Respect explicit prompt scope first; otherwise apply toolbar scope selector
      const manualScope =
        data.targetScope && data.targetScope.type !== 'all'
          ? undefined
          : buildManualScopeOverride();

      const appResult = applyCommandToEditorState(committedState, data, {
        currentSlideIndex: clampedCurrent,
        totalSlides,
        templateSlideCount: template.slides.length,
        safeContentZone: selectedSlideMeta?.safeContentZone,
        activeTemplateBox: selectedTextBox
          ? {
              xPct: selectedTextBox.xPct,
              yPct: selectedTextBox.yPct,
              wPct: selectedTextBox.wPct,
              hPct: selectedTextBox.hPct,
            }
          : undefined,
        deckPlan,
        overrideScope: manualScope,
      });

      if (!appResult.hasActualChanges && !data.autoDownload) {
        setPendingPlan(null);
        setAmbiguousHint(appResult.verifiedSummary);
        return;
      }

      const plan: PendingCommandPlan = {
        prompt: promptText,
        response: data,
        result: appResult,
        nextQuestions,
      };

      if (mode === 'preview' && !data.autoDownload) {
        setPendingPlan(plan);
        setIsPreviewingPending(true);
        return;
      }

      // Commit immediately in 'apply' mode (or when explicit download requested)
      await commitPendingPlan(plan);
    } catch (err) {
      const msg =
        err instanceof Error
          ? err.message
          : 'Could not interpret your prompt command.';
      setCommandError(msg);
    } finally {
      setIsRunningCommand(false);
    }
  };

  const commitPendingPlan = async (plan: PendingCommandPlan) => {
    if (!plan.result.hasActualChanges && !plan.response.autoDownload) {
      setAmbiguousHint(plan.result.verifiedSummary);
      setPendingPlan(null);
      return;
    }

    if (plan.result.hasActualChanges) {
      commitEditorState(plan.result.nextState, {
        pushHistory: true,
        nextQuestions: plan.nextQuestions,
        clearPending: true,
      });

      const entry: CommandHistoryEntry = {
        id: `cmd-${Date.now()}`,
        prompt: plan.prompt,
        summary: plan.result.verifiedSummary,
        scopeLabel: formatScopeLabel(plan.result.effectiveScope),
        operationCount: plan.result.appliedOperations.length,
        timestamp: new Date().toLocaleTimeString([], {
          hour: '2-digit',
          minute: '2-digit',
        }),
        engine: plan.response.sourceEngine ?? 'local',
      };
      setCommandHistory((prev) => [entry, ...prev.slice(0, 11)]);
      setCommandInput('');
      onToast(plan.result.verifiedSummary);
    } else {
      setPendingPlan(null);
    }

    if (plan.response.autoDownload) {
      await handleGenerateAndDownload(
        true,
        plan.result.nextState,
        plan.nextQuestions,
      );
    }
  };

  const handleRetargetPendingScope = (newScope: CommandTargetScope) => {
    if (!pendingPlan) return;
    const recomputed = applyCommandToEditorState(
      committedState,
      pendingPlan.response,
      {
        currentSlideIndex: clampedCurrent,
        totalSlides,
        templateSlideCount: template.slides.length,
        safeContentZone: selectedSlideMeta?.safeContentZone,
        activeTemplateBox: selectedTextBox
          ? {
              xPct: selectedTextBox.xPct,
              yPct: selectedTextBox.yPct,
              wPct: selectedTextBox.wPct,
              hPct: selectedTextBox.hPct,
            }
          : undefined,
        deckPlan,
        overrideScope: newScope,
      },
    );
    setPendingPlan({
      ...pendingPlan,
      result: recomputed,
    });
  };

  const handleUndo = () => {
    if (undoStack.length === 0) return;
    const previous = undoStack[undoStack.length - 1];
    const currentSnap: EditorUndoSnapshot = {
      state: {
        ...committedState,
        customStyle: { ...committedState.customStyle },
        bulkConfig: { ...committedState.bulkConfig },
        slideOverrides: { ...committedState.slideOverrides },
        questionOverrides: { ...committedState.questionOverrides },
      },
      setId: activeSet?.id,
      questions: previous.questions ? sampleList.map((q) => ({ ...q })) : undefined,
    };

    setUndoStack((prev) => prev.slice(0, -1));
    setRedoStack((prev) => [...prev.slice(-24), currentSnap]);
    commitEditorState(previous.state, {
      pushHistory: false,
      nextQuestions: previous.questions,
      clearPending: true,
    });
    setCommandError(null);
    setAmbiguousHint(null);
    onToast('Undid last formatting change');
  };

  const handleRedo = () => {
    if (redoStack.length === 0) return;
    const nextSnap = redoStack[redoStack.length - 1];
    const currentSnap: EditorUndoSnapshot = {
      state: {
        ...committedState,
        customStyle: { ...committedState.customStyle },
        bulkConfig: { ...committedState.bulkConfig },
        slideOverrides: { ...committedState.slideOverrides },
        questionOverrides: { ...committedState.questionOverrides },
      },
      setId: activeSet?.id,
      questions: nextSnap.questions ? sampleList.map((q) => ({ ...q })) : undefined,
    };

    setRedoStack((prev) => prev.slice(0, -1));
    setUndoStack((prev) => [...prev.slice(-24), currentSnap]);
    commitEditorState(nextSnap.state, {
      pushHistory: false,
      nextQuestions: nextSnap.questions,
      clearPending: true,
    });
    setCommandError(null);
    setAmbiguousHint(null);
    onToast('Redid formatting change');
  };

  const handleSaveCustomCommand = () => {
    const trimmedPrompt = commandInput.trim();
    const trimmedName = saveCommandName.trim() || trimmedPrompt.slice(0, 36);
    if (!trimmedPrompt) return;
    const newItem: SavedCustomCommand = {
      id: `saved-${Date.now()}`,
      name: trimmedName,
      prompt: trimmedPrompt,
      createdAt: new Date().toLocaleDateString(),
    };
    setSavedCommands((prev) => [newItem, ...prev.slice(0, 19)]);
    setSaveCommandName('');
    setIsSavingCommand(false);
    setAssistantTab('saved');
    onToast(`Saved command "${trimmedName}"`);
  };

  const handleDeleteSavedCommand = (id: string) => {
    setSavedCommands((prev) => prev.filter((item) => item.id !== id));
  };

  const handleCommandKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      void handleAnalyzeCommand('preview');
    }
  };

  // True 1:1 PowerPoint canvas scaling helper (e.g. 24pt on 960pt slide width)
  const ptScale = previewWidthPx / slideWidthPt;
  const ptToPx = (pt: number) => Math.max(6, Number((pt * ptScale).toFixed(2)));

  const boardFontFamily = activeCustomStyle.fontFamily
    ? `"${activeCustomStyle.fontFamily}", Arial, sans-serif`
    : template.isUploadedMaster && selectedTextBox?.fontFamily
      ? `"${selectedTextBox.fontFamily}", Arial, sans-serif`
      : 'Arial, "DM Sans", sans-serif';

  const boardAlign: TextAlignMode =
    activeSlidePlan?.kind === 'section'
      ? activeCustomStyle.align ?? 'center'
      : activeCustomStyle.align ?? selectedTextBox?.align ?? 'left';

  const verticalAlignClass =
    verticalAlign === 'middle'
      ? 'justify-center'
      : verticalAlign === 'bottom'
        ? 'justify-end'
        : 'justify-start';

  const placementChoices: Array<{
    id: TextBoxPlacementMode;
    label: string;
    visible: boolean;
  }> = [
    {
      id: 'template',
      label: 'Template Box',
      visible: Boolean(template.isUploadedMaster && detectedBoxes.length > 0),
    },
    { id: 'right-half', label: 'Right Half', visible: true },
    { id: 'full-width', label: 'Full Width', visible: true },
    { id: 'left-half', label: 'Left Half', visible: true },
  ];

  const renderSlideLines = (
    lines: SlideLineSpec[],
    fit: ReturnType<typeof computeIntelligentTextFit>,
  ) => {
    const lineHeightRatio = Math.max(
      1.0,
      Math.min(2.2, fit.fittedLineSpacingPct / 100),
    );
    const paraGapPx = ptToPx(fit.fittedParagraphSpacingPt);
    const optGapPx =
      optionSpacingPt !== undefined ? ptToPx(optionSpacingPt) : paraGapPx;

    return lines.map((spec, idx) => {
      const isOpt = spec.kind === 'option' || spec.kind === 'body';
      const isMeta =
        spec.kind === 'passage' ||
        spec.kind === 'diagram' ||
        spec.kind === 'table';
      const fontPt =
        spec.kind === 'title'
          ? Math.min(38, fit.fittedQuestionPt + 4)
          : spec.kind === 'heading'
            ? Math.max(12, Math.round(fit.fittedQuestionPt * 0.78))
            : isOpt
              ? fit.fittedOptionPt
              : isMeta
                ? Math.max(12, Math.round(fit.fittedOptionPt * 0.88))
                : fit.fittedQuestionPt;
      const color =
        spec.kind === 'option' ? optionTextColor : stemTextColor;
      const isBold =
        spec.kind === 'title' || spec.kind === 'heading'
          ? true
          : spec.kind === 'stem'
            ? Boolean(activeCustomStyle.boldStem)
            : spec.kind === 'option'
              ? Boolean(activeCustomStyle.boldOptions)
              : false;
      const isItalic =
        spec.kind === 'stem'
          ? Boolean(activeCustomStyle.italicStem)
          : spec.kind === 'option'
            ? Boolean(activeCustomStyle.italicOptions)
            : spec.kind === 'passage' || spec.kind === 'diagram';

      // Standard justification (no forced justification on last line or short options)
      const lineAlign: TextAlignMode =
        boardAlign === 'justify' &&
        spec.kind !== 'stem' &&
        spec.kind !== 'passage' &&
        spec.kind !== 'body'
          ? 'left'
          : boardAlign;

      return (
        <p
          key={`${spec.kind}-${idx}`}
          className={`break-words whitespace-pre-wrap ${
            spec.kind === 'passage' || spec.kind === 'diagram'
              ? 'opacity-80'
              : ''
          } ${spec.kind === 'heading' ? 'uppercase tracking-wider opacity-90' : ''} ${
            spec.kind === 'table' ? 'font-mono opacity-90' : ''
          }`}
          style={{
            color,
            fontSize: `${ptToPx(fontPt)}px`,
            lineHeight: lineHeightRatio,
            fontWeight: isBold ? 700 : 400,
            fontStyle: isItalic ? 'italic' : 'normal',
            textAlign: lineAlign,
            textAlignLast: lineAlign === 'justify' ? 'left' : undefined,
            marginBottom:
              idx < lines.length - 1
                ? `${spec.kind === 'option' ? optGapPx : paraGapPx}px`
                : 0,
          }}
        >
          {renderScriptedText(spec.text)}
        </p>
      );
    });
  };

  const activeBoxPosition = activeCustomStyle.customBox ?? basePlacementBox;
  const activeFitNotes = [
    ...activeSlidePreviewData.mainFit.fitNotes,
    ...(activeSlidePreviewData.optFit?.fitNotes ?? []),
  ];
  const activeSlideHasOverflow =
    activeSlidePreviewData.mainFit.isOverflowing ||
    Boolean(activeSlidePreviewData.optFit?.isOverflowing);

  const deckSummaryParts: string[] = [];
  if (deckCounts.secSlides > 0)
    deckSummaryParts.push(`${deckCounts.secSlides} section`);
  deckSummaryParts.push(`${deckCounts.qSlides} question`);
  if (deckCounts.ansSlides > 0)
    deckSummaryParts.push(`${deckCounts.ansSlides} answer`);
  if (deckCounts.expSlides > 0)
    deckSummaryParts.push(`${deckCounts.expSlides} explanation`);

  return (
    <main className="flex-1 w-full max-w-7xl mx-auto px-4 sm:px-6 md:px-8 py-5 sm:py-8">
      {/* Page Header */}
      <div className="mb-6 sm:mb-8 flex flex-col sm:flex-row sm:items-end justify-between gap-3 sm:gap-4">
        <div className="min-w-0">
          <p className="text-xs font-label uppercase tracking-wider text-tertiary font-semibold mb-1.5">
            Intelligent Slide Automation Engine
          </p>
          <h1 className="text-2xl sm:text-3xl font-headline font-bold text-on-surface tracking-tight">
            PPT Inserter
          </h1>
        </div>
        <p className="text-sm text-on-surface-variant max-w-md leading-relaxed">
          Map extracted questions onto your master PowerPoint template with
          natural-language AI slide editing, live quality checks, and 100%
          editable OOXML output.
        </p>
      </div>

      {/* Responsive Bento Layout */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 lg:gap-8 items-start">
        {/* Left Column: Controls (5 cols on desktop; 2-col grid on tablet) */}
        <div className="lg:col-span-5 min-w-0 grid grid-cols-1 md:grid-cols-2 lg:grid-cols-1 gap-5 lg:gap-6 items-start">
          {/* 1) Master PPTX Template Upload Card */}
          <section className="bg-surface-container-lowest rounded-xl p-4 sm:p-6 border border-outline-variant/15 min-w-0">
            <div className="flex items-center justify-between mb-4 gap-2">
              <h2 className="text-sm font-label font-semibold text-on-surface">
                Master PPTX Template
              </h2>
              <span className="text-xs font-label font-medium text-primary whitespace-nowrap">
                {template.isUploadedMaster
                  ? 'Editable OOXML Clone'
                  : 'Built-in Canvas'}
              </span>
            </div>
            <div className="bg-surface-container-low rounded-lg p-3.5 sm:p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div className="flex items-center gap-3 min-w-0">
                <div className="w-10 h-10 rounded-lg bg-primary-fixed/70 text-primary flex items-center justify-center shrink-0">
                  <span className="material-symbols-outlined text-[20px]">
                    slideshow
                  </span>
                </div>
                <div className="min-w-0">
                  <p className="text-sm font-medium text-on-surface truncate">
                    {template.fileName}
                  </p>
                  <p className="text-xs font-label text-on-surface-variant mt-0.5 tabular-nums">
                    {template.slideCount} slide
                    {template.slideCount === 1 ? '' : 's'} · {template.aspect}
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-2 shrink-0 w-full sm:w-auto">
                <button
                  type="button"
                  onClick={() => tplInputRef.current?.click()}
                  className="flex-1 sm:flex-none min-h-[42px] px-3 py-2 rounded-lg bg-surface-container-high text-primary text-xs font-label font-semibold hover:bg-surface-variant transition-colors active:scale-[0.98] cursor-pointer whitespace-nowrap"
                >
                  Upload PPTX
                </button>
                <button
                  type="button"
                  onClick={onOpenDriveTemplate}
                  title="Load PowerPoint template from Google Drive"
                  className="flex-1 sm:flex-none min-h-[42px] inline-flex items-center justify-center gap-1 px-3 py-2 rounded-lg bg-primary text-on-primary text-xs font-label font-semibold hover:opacity-95 transition-opacity active:scale-[0.98] cursor-pointer whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[15px]">
                    add_to_drive
                  </span>
                  <span>Drive</span>
                </button>
              </div>
              <input
                ref={tplInputRef}
                type="file"
                accept=".pptx"
                className="hidden"
                onChange={(e) => {
                  void handleTemplateUpload(e.target.files);
                  e.target.value = '';
                }}
              />
            </div>
            {template.isUploadedMaster && (
              <p className="mt-3 text-xs text-on-surface-variant leading-relaxed">
                Theme, master layouts, backgrounds, banners, logos, watermarks,
                and decorative shapes are preserved untouched — every generated
                slide stays 100% editable in PowerPoint.
              </p>
            )}
          </section>

          {/* 2) Select Template Slide + Intelligent Layout Mapping */}
          <section className="bg-surface-container-lowest rounded-xl p-4 sm:p-6 border border-outline-variant/15 min-w-0">
            <div className="flex items-center justify-between mb-1.5 gap-2">
              <h2 className="text-sm font-label font-semibold text-on-surface">
                Template Slide &amp; Layout Map
              </h2>
              <span className="text-xs font-label text-primary font-medium tabular-nums shrink-0">
                Slide {selectedSlideIdx} Selected
              </span>
            </div>
            <p className="text-xs text-on-surface-variant mb-4 leading-relaxed">
              {template.isUploadedMaster
                ? 'Choose a template slide and map questions to its detected placeholders'
                : 'Upload your .pptx above to detect placeholders, headers, logos & watermarks'}
            </p>
            <div className="grid grid-cols-2 sm:grid-cols-3 gap-2.5 sm:gap-3">
              {template.slides.map((slide) => {
                const isSelected = selectedSlideIdx === slide.index;
                return (
                  <button
                    key={slide.index}
                    type="button"
                    onClick={() => setSelectedSlideIdx(slide.index)}
                    className={`text-left rounded-lg p-2 transition-all cursor-pointer min-w-0 ${
                      isSelected
                        ? 'bg-primary-fixed/30 ring-2 ring-primary'
                        : 'bg-surface-container-low hover:bg-surface-container'
                    }`}
                  >
                    <div
                      className="aspect-video rounded overflow-hidden flex flex-col justify-between p-2 mb-1.5 relative bg-surface-container-highest"
                      style={
                        template.isUploadedMaster
                          ? { backgroundColor: slide.bgColorHex ?? '#000000' }
                          : undefined
                      }
                    >
                      {template.isUploadedMaster ? (
                        <>
                          {(slide.images ?? []).map((img, idx) => (
                            <img
                              key={idx}
                              src={img.src}
                              alt=""
                              className="absolute pointer-events-none select-none object-fill"
                              style={{
                                left: `${img.xPct}%`,
                                top: `${img.yPct}%`,
                                width: `${img.wPct}%`,
                                height: `${img.hPct}%`,
                              }}
                            />
                          ))}
                          {(slide.textBoxes ?? []).length === 0 &&
                            (slide.images ?? []).length === 0 && (
                              <div className="m-auto w-3/5 space-y-1 opacity-40">
                                <div className="h-1 bg-white rounded-full" />
                                <div className="h-1 w-2/3 bg-white rounded-full" />
                              </div>
                            )}
                        </>
                      ) : (
                        <>
                          {slide.kind === 'title' && (
                            <div className="my-auto flex flex-col items-center gap-1">
                              <div className="w-8 h-1 bg-outline-variant rounded-full" />
                              <div className="w-12 h-0.5 bg-outline-variant/60 rounded-full" />
                            </div>
                          )}
                          {slide.kind === 'section' && (
                            <>
                              <div className="w-10 h-1 bg-outline-variant rounded-full" />
                              <div className="grid grid-cols-2 gap-1">
                                <div className="h-4 rounded-sm bg-surface-container" />
                                <div className="h-4 rounded-sm bg-surface-container" />
                              </div>
                            </>
                          )}
                          {slide.kind === 'qa' && (
                            <>
                              <div className="w-full h-1.5 bg-primary/80 rounded-full" />
                              <div className="space-y-1 my-auto">
                                <div className="w-4/5 h-1 bg-on-surface-variant/30 rounded-full" />
                                <div className="w-3/5 h-1 bg-on-surface-variant/30 rounded-full" />
                              </div>
                            </>
                          )}
                          {slide.kind === 'diagram' && (
                            <>
                              <div className="w-8 h-1 bg-outline-variant rounded-full" />
                              <div className="w-full h-5 rounded-sm bg-surface-container" />
                            </>
                          )}
                          {slide.kind === 'passage' && (
                            <div className="my-auto space-y-1">
                              <div className="w-full h-1 bg-outline-variant rounded-full" />
                              <div className="w-5/6 h-1 bg-outline-variant/70 rounded-full" />
                              <div className="w-2/3 h-1 bg-outline-variant/70 rounded-full" />
                            </div>
                          )}
                          {slide.kind === 'extra' && (
                            <div className="m-auto">
                              <span className="text-[10px] font-label text-on-surface-variant">
                                +{Math.max(1, template.slideCount - 5)} more
                              </span>
                            </div>
                          )}
                        </>
                      )}

                      {isSelected && (
                        <span className="absolute top-1 right-1 z-10 w-3.5 h-3.5 rounded-full bg-primary text-on-primary flex items-center justify-center">
                          <span className="material-symbols-outlined text-[10px]">
                            check
                          </span>
                        </span>
                      )}
                    </div>
                    <span
                      className={`block text-[11px] font-label truncate ${
                        isSelected
                          ? 'text-primary font-semibold'
                          : 'text-on-surface-variant'
                      }`}
                    >
                      {slide.label}
                    </span>
                  </button>
                );
              })}
            </div>

            {/* Detected Template Elements & Placeholder Mapping */}
            {template.isUploadedMaster && (
              <div className="mt-4 pt-4 border-t border-outline-variant/15 space-y-3">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs font-label font-semibold text-on-surface">
                    Detected Slide Elements ({detectedElements.length})
                  </span>
                  {detectedElements.length > 0 && (
                    <button
                      type="button"
                      onClick={() => setShowElementAudit((v) => !v)}
                      className="text-[11px] font-label font-semibold text-primary hover:underline cursor-pointer"
                    >
                      {showElementAudit ? 'Hide audit' : 'Inspect all'}
                    </button>
                  )}
                </div>

                {detectedElements.length > 0 && (
                  <div className="flex flex-wrap gap-1.5">
                    {Array.from(
                      new Set(detectedElements.map((e) => e.role)),
                    ).map((role) => {
                      const count = detectedElements.filter(
                        (e) => e.role === role,
                      ).length;
                      const isProtected = [
                        'header',
                        'footer',
                        'logo',
                        'watermark',
                        'decorative',
                      ].includes(role);
                      return (
                        <span
                          key={role}
                          className={`inline-flex items-center gap-1 px-2 py-0.5 rounded text-[11px] font-label ${
                            isProtected
                              ? 'bg-surface-container-high text-on-surface-variant'
                              : 'bg-primary-fixed/40 text-primary font-medium'
                          }`}
                        >
                          {isProtected && (
                            <span className="material-symbols-outlined text-[12px]">
                              lock
                            </span>
                          )}
                          <span>
                            {ROLE_LABELS[role]} ({count})
                          </span>
                        </span>
                      );
                    })}
                  </div>
                )}

                {showElementAudit && detectedElements.length > 0 && (
                  <div className="rounded-lg bg-surface-container-low p-2.5 space-y-1.5 max-h-40 overflow-y-auto">
                    {detectedElements.map((el) => (
                      <div
                        key={el.id}
                        className="flex items-center justify-between gap-2 text-[11px] font-label"
                      >
                        <div className="flex items-center gap-1.5 min-w-0">
                          <span className="material-symbols-outlined text-[13px] text-on-surface-variant shrink-0">
                            {el.protected ? 'lock' : 'select_all'}
                          </span>
                          <span className="text-on-surface truncate">
                            {el.name}
                          </span>
                        </div>
                        <span className="text-on-surface-variant shrink-0 tabular-nums">
                          {ROLE_LABELS[el.role]} · {Math.round(el.wPct)}%×
                          {Math.round(el.hPct)}%
                        </span>
                      </div>
                    ))}
                  </div>
                )}

                {detectedBoxes.length > 0 && placementMode === 'template' && (
                  <div className="space-y-2.5 pt-1">
                    <div>
                      <label
                        className="block text-[11px] font-label text-on-surface-variant mb-1"
                        htmlFor="map-question-box"
                      >
                        Question Text Box Placeholder
                      </label>
                      <select
                        id="map-question-box"
                        value={
                          placeholderMapping.questionBoxIndex ??
                          detectedBoxes[0].shapeIndex
                        }
                        onChange={(e) =>
                          setPlaceholderMapping((prev) => ({
                            ...prev,
                            questionBoxIndex: Number(e.target.value),
                          }))
                        }
                        className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-xs text-on-surface px-3 py-1.5 focus:border-primary focus:ring-0"
                      >
                        {detectedBoxes.map((box) => (
                          <option key={box.id} value={box.shapeIndex}>
                            [{ROLE_LABELS[box.role ?? 'question']}] {box.name}
                            {box.sampleText
                              ? ` — "${box.sampleText.slice(0, 32)}"`
                              : ''}
                          </option>
                        ))}
                      </select>
                    </div>

                    {detectedBoxes.length > 1 && (
                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                        <div>
                          <label
                            className="block text-[11px] font-label text-on-surface-variant mb-1"
                            htmlFor="map-options-box"
                          >
                            Options Placeholder
                          </label>
                          <select
                            id="map-options-box"
                            value={
                              placeholderMapping.optionsBoxIndex !== undefined
                                ? String(placeholderMapping.optionsBoxIndex)
                                : 'combined'
                            }
                            onChange={(e) =>
                              setPlaceholderMapping((prev) => ({
                                ...prev,
                                optionsBoxIndex:
                                  e.target.value === 'combined'
                                    ? undefined
                                    : Number(e.target.value),
                              }))
                            }
                            className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-xs text-on-surface px-2.5 py-1.5 focus:border-primary focus:ring-0"
                          >
                            <option value="combined">
                              Combined in Question Box
                            </option>
                            {detectedBoxes
                              .filter((b) => b.shapeIndex !== targetTextBoxIndex)
                              .map((box) => (
                                <option key={box.id} value={box.shapeIndex}>
                                  [{ROLE_LABELS[box.role ?? 'options']}]{' '}
                                  {box.name}
                                </option>
                              ))}
                          </select>
                        </div>

                        <div>
                          <label
                            className="block text-[11px] font-label text-on-surface-variant mb-1"
                            htmlFor="map-title-box"
                          >
                            Title Placeholder
                          </label>
                          <select
                            id="map-title-box"
                            value={
                              placeholderMapping.titleBoxIndex !== undefined
                                ? String(placeholderMapping.titleBoxIndex)
                                : 'preserve'
                            }
                            onChange={(e) =>
                              setPlaceholderMapping((prev) => ({
                                ...prev,
                                titleBoxIndex:
                                  e.target.value === 'preserve'
                                    ? undefined
                                    : Number(e.target.value),
                              }))
                            }
                            className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-xs text-on-surface px-2.5 py-1.5 focus:border-primary focus:ring-0"
                          >
                            <option value="preserve">
                              Keep Template Title
                            </option>
                            {detectedBoxes
                              .filter((b) => b.shapeIndex !== targetTextBoxIndex)
                              .map((box) => (
                                <option key={box.id} value={box.shapeIndex}>
                                  [{ROLE_LABELS[box.role ?? 'title']}]{' '}
                                  {box.name}
                                </option>
                              ))}
                          </select>
                        </div>
                      </div>
                    )}

                    {detectedImagePlaceholders.length > 0 && (
                      <p className="text-[11px] font-label text-on-surface-variant">
                        Image slot detected:{' '}
                        <span className="text-on-surface font-medium">
                          {detectedImagePlaceholders[0].name}
                        </span>{' '}
                        (preserved for diagram slides).
                      </p>
                    )}
                  </div>
                )}

                {protectedElements.length > 0 && (
                  <p className="text-[11px] font-label text-on-surface-variant">
                    {protectedElements.length} protected template element
                    {protectedElements.length === 1 ? '' : 's'} (headers,
                    footers, logos, watermarks) locked against modification.
                  </p>
                )}
              </div>
            )}
          </section>

          {/* 3) Questions, Formatting & Bulk Generation Panel */}
          <section className="md:col-span-2 lg:col-span-1 bg-surface-container-lowest rounded-xl p-4 sm:p-6 border border-outline-variant/15 space-y-5 min-w-0">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h2 className="text-sm font-label font-semibold text-on-surface">
                Questions, Formatting &amp; Bulk
              </h2>
              <div className="flex items-center gap-1 p-0.5 rounded-lg bg-surface-container-low">
                {(
                  [
                    { id: 'layout', label: 'Layout' },
                    { id: 'typography', label: 'Format' },
                    { id: 'bulk', label: 'Bulk' },
                  ] as const
                ).map((tab) => (
                  <button
                    key={tab.id}
                    type="button"
                    onClick={() => setActiveControlTab(tab.id)}
                    className={`min-h-[32px] px-2.5 py-1 rounded-md text-xs font-label font-medium transition-colors cursor-pointer ${
                      activeControlTab === tab.id
                        ? 'bg-primary text-on-primary'
                        : 'text-on-surface-variant hover:text-on-surface'
                    }`}
                  >
                    {tab.label}
                  </button>
                ))}
              </div>
            </div>

            {activeControlTab === 'layout' && (
              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-1 gap-4">
                {/* Source Question Set Dropdown + Direct DOCX Upload */}
                <div className="min-w-0">
                  <div className="flex flex-wrap items-center justify-between mb-1.5 gap-2">
                    <label
                      className="text-xs font-label text-on-surface-variant"
                      htmlFor="source-set"
                    >
                      Source Question Set
                    </label>
                    <button
                      type="button"
                      disabled={isUploadingDoc}
                      onClick={() => docInputRef.current?.click()}
                      className="inline-flex items-center gap-1 min-h-[32px] text-xs font-label font-semibold text-primary hover:underline cursor-pointer disabled:opacity-50 whitespace-nowrap"
                    >
                      <span className="material-symbols-outlined text-[15px]">
                        upload_file
                      </span>
                      <span>
                        {isUploadingDoc ? 'Parsing...' : 'Upload Word (.docx)'}
                      </span>
                    </button>
                    <input
                      ref={docInputRef}
                      type="file"
                      accept=".docx,.pdf,.txt"
                      className="hidden"
                      onChange={(e) => {
                        void handleQuestionFileUpload(e.target.files);
                        e.target.value = '';
                      }}
                    />
                  </div>
                  <select
                    id="source-set"
                    value={activeSet?.id ?? ''}
                    onChange={(e) => onSelectSetId(e.target.value)}
                    className="w-full min-h-[42px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-sm text-on-surface px-3.5 py-2 focus:border-primary focus:ring-0"
                  >
                    {questionSets.map((set) => (
                      <option key={set.id} value={set.id}>
                        {set.name}
                      </option>
                    ))}
                  </select>
                </div>

                {/* Text Box Placement Segmented Control */}
                <div className="min-w-0">
                  <label className="block text-xs font-label text-on-surface-variant mb-1.5">
                    Question Placement on Slide
                  </label>
                  <div className="flex flex-wrap gap-1.5 p-1 rounded-lg bg-surface-container-low">
                    {placementChoices
                      .filter((c) => c.visible)
                      .map((choice) => {
                        const active =
                          !customStyle.customBox && placementMode === choice.id;
                        return (
                          <button
                            key={choice.id}
                            type="button"
                            onClick={() => {
                              setPlacementMode(choice.id);
                              setCustomStyle((prev) => {
                                const next = { ...prev };
                                delete next.customBox;
                                return next;
                              });
                            }}
                            className={`flex-1 min-h-[38px] px-2.5 py-1.5 rounded-md text-xs font-label font-medium transition-colors cursor-pointer whitespace-nowrap ${
                              active
                                ? 'bg-primary text-on-primary shadow-xs'
                                : 'text-on-surface-variant hover:text-on-surface'
                            }`}
                          >
                            {choice.label}
                          </button>
                        );
                      })}
                  </div>
                </div>

                {/* Option Layout Segmented Control */}
                <div className="min-w-0">
                  <label className="block text-xs font-label text-on-surface-variant mb-1.5">
                    Options Format
                  </label>
                  <div className="grid grid-cols-2 gap-1.5 p-1 rounded-lg bg-surface-container-low">
                    <button
                      type="button"
                      onClick={() => setOptionLayout('stacked')}
                      className={`min-h-[38px] px-3 py-1.5 rounded-md text-xs font-label font-medium transition-colors cursor-pointer whitespace-nowrap ${
                        optionLayout === 'stacked'
                          ? 'bg-primary text-on-primary shadow-xs'
                          : 'text-on-surface-variant hover:text-on-surface'
                      }`}
                    >
                      Stacked (A)–(D)
                    </button>
                    <button
                      type="button"
                      onClick={() => setOptionLayout('grid')}
                      className={`min-h-[38px] px-3 py-1.5 rounded-md text-xs font-label font-medium transition-colors cursor-pointer whitespace-nowrap ${
                        optionLayout === 'grid'
                          ? 'bg-primary text-on-primary shadow-xs'
                          : 'text-on-surface-variant hover:text-on-surface'
                      }`}
                    >
                      2-Column Grid
                    </button>
                  </div>
                </div>

                {/* Question Range Inputs */}
                <div className="min-w-0">
                  <div className="flex items-center justify-between mb-1.5 gap-2">
                    <label className="text-xs font-label text-on-surface-variant">
                      Question Range
                    </label>
                    <span className="text-[11px] font-label text-on-surface-variant tabular-nums">
                      {availableQuestionCount} question
                      {availableQuestionCount === 1 ? '' : 's'} available
                    </span>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div className="flex items-center bg-surface-container-low rounded-lg px-3 min-h-[42px]">
                      <span className="text-xs font-label text-on-surface-variant mr-2">
                        From:
                      </span>
                      <input
                        type="number"
                        min={1}
                        max={availableQuestionCount}
                        value={fromNum}
                        onChange={(e) =>
                          setFromNum(
                            Math.max(
                              1,
                              Math.min(
                                availableQuestionCount,
                                Number(e.target.value) || 1,
                              ),
                            ),
                          )
                        }
                        className="w-full bg-transparent border-0 p-0 text-sm font-medium text-on-surface focus:ring-0 tabular-nums"
                      />
                    </div>
                    <div className="flex items-center bg-surface-container-low rounded-lg px-3 min-h-[42px]">
                      <span className="text-xs font-label text-on-surface-variant mr-2">
                        To:
                      </span>
                      <input
                        type="number"
                        min={1}
                        max={availableQuestionCount}
                        value={toNum}
                        onChange={(e) =>
                          setToNum(
                            Math.max(
                              1,
                              Math.min(
                                availableQuestionCount,
                                Number(e.target.value) || 1,
                              ),
                            ),
                          )
                        }
                        className="w-full bg-transparent border-0 p-0 text-sm font-medium text-on-surface focus:ring-0 tabular-nums"
                      />
                    </div>
                  </div>
                </div>

                {/* Separate Question & Option Font Sizes (Default 24pt / 20pt) */}
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 min-w-0">
                  <div>
                    <div className="flex items-center justify-between mb-1.5">
                      <label
                        className="text-xs font-label text-on-surface-variant"
                        htmlFor="question-font-slider"
                      >
                        Question Font
                      </label>
                      <span className="text-xs font-label font-semibold text-primary tabular-nums">
                        {customStyle.questionFontSizePt ?? fontSizePt}pt
                      </span>
                    </div>
                    <input
                      id="question-font-slider"
                      type="range"
                      min={14}
                      max={38}
                      value={customStyle.questionFontSizePt ?? fontSizePt}
                      onChange={(e) => {
                        const v = Number(e.target.value);
                        setFontSizePt(v);
                        updateCustomStyle({ questionFontSizePt: v });
                      }}
                      className="w-full h-2 bg-surface-container-high rounded-full appearance-none cursor-pointer"
                    />
                  </div>
                  <div>
                    <div className="flex items-center justify-between mb-1.5">
                      <label
                        className="text-xs font-label text-on-surface-variant"
                        htmlFor="option-font-slider"
                      >
                        Option Font
                      </label>
                      <span className="text-xs font-label font-semibold text-primary tabular-nums">
                        {customStyle.optionFontSizePt ?? optionFontSizePt}pt
                      </span>
                    </div>
                    <input
                      id="option-font-slider"
                      type="range"
                      min={12}
                      max={34}
                      value={customStyle.optionFontSizePt ?? optionFontSizePt}
                      onChange={(e) => {
                        const v = Number(e.target.value);
                        setOptionFontSizePt(v);
                        updateCustomStyle({ optionFontSizePt: v });
                      }}
                      className="w-full h-2 bg-surface-container-high rounded-full appearance-none cursor-pointer"
                    />
                  </div>
                </div>

                {/* Intelligent Fitting & Shared Passage Toggles */}
                <div className="space-y-2 pt-1 min-w-0">
                  <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                    <div className="min-w-0">
                      <span className="text-sm text-on-surface block">
                        Intelligent Auto-Fit Text
                      </span>
                      <span className="text-[11px] font-label text-on-surface-variant block">
                        Expands box &amp; tunes spacing while preserving readable
                        font sizes
                      </span>
                    </div>
                    <input
                      type="checkbox"
                      checked={autoFit}
                      onChange={(e) => setAutoFit(e.target.checked)}
                      className="sr-only peer"
                    />
                    <div className="w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary relative transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                  </label>

                  <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                    <span className="text-sm text-on-surface">
                      Include Shared Passages
                    </span>
                    <input
                      type="checkbox"
                      checked={includePassages}
                      onChange={(e) => setIncludePassages(e.target.checked)}
                      className="sr-only peer"
                    />
                    <div className="w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary relative transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                  </label>
                </div>
              </div>
            )}

            {activeControlTab === 'typography' && (
              <div className="space-y-4">
                {/* Font Family + Bold/Italic */}
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label
                      htmlFor="font-family-select"
                      className="block text-xs font-label text-on-surface-variant mb-1"
                    >
                      Font Family
                    </label>
                    <select
                      id="font-family-select"
                      value={customStyle.fontFamily ?? 'Arial'}
                      onChange={(e) =>
                        updateCustomStyle({ fontFamily: e.target.value })
                      }
                      className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-xs text-on-surface px-2.5 py-1.5 focus:border-primary focus:ring-0"
                    >
                      {FONT_FAMILIES.map((f) => (
                        <option key={f} value={f}>
                          {f}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-label text-on-surface-variant mb-1">
                      Style (Stem / Options)
                    </label>
                    <div className="grid grid-cols-4 gap-1">
                      <button
                        type="button"
                        title="Bold Question Stem"
                        onClick={() =>
                          updateCustomStyle({ boldStem: !customStyle.boldStem })
                        }
                        className={`min-h-[38px] rounded-lg text-xs font-bold border transition-colors cursor-pointer ${
                          customStyle.boldStem
                            ? 'bg-primary text-on-primary border-primary'
                            : 'bg-surface-container-low text-on-surface border-outline-variant/25'
                        }`}
                      >
                        Q·B
                      </button>
                      <button
                        type="button"
                        title="Italic Question Stem"
                        onClick={() =>
                          updateCustomStyle({
                            italicStem: !customStyle.italicStem,
                          })
                        }
                        className={`min-h-[38px] rounded-lg text-xs italic border transition-colors cursor-pointer ${
                          customStyle.italicStem
                            ? 'bg-primary text-on-primary border-primary'
                            : 'bg-surface-container-low text-on-surface border-outline-variant/25'
                        }`}
                      >
                        Q·I
                      </button>
                      <button
                        type="button"
                        title="Bold Options"
                        onClick={() =>
                          updateCustomStyle({
                            boldOptions: !customStyle.boldOptions,
                          })
                        }
                        className={`min-h-[38px] rounded-lg text-xs font-bold border transition-colors cursor-pointer ${
                          customStyle.boldOptions
                            ? 'bg-primary text-on-primary border-primary'
                            : 'bg-surface-container-low text-on-surface border-outline-variant/25'
                        }`}
                      >
                        O·B
                      </button>
                      <button
                        type="button"
                        title="Italic Options"
                        onClick={() =>
                          updateCustomStyle({
                            italicOptions: !customStyle.italicOptions,
                          })
                        }
                        className={`min-h-[38px] rounded-lg text-xs italic border transition-colors cursor-pointer ${
                          customStyle.italicOptions
                            ? 'bg-primary text-on-primary border-primary'
                            : 'bg-surface-container-low text-on-surface border-outline-variant/25'
                        }`}
                      >
                        O·I
                      </button>
                    </div>
                  </div>
                </div>

                {/* Colors */}
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-xs font-label text-on-surface-variant mb-1">
                      Question Color
                    </label>
                    <div className="flex items-center gap-2 bg-surface-container-low rounded-lg px-2.5 min-h-[38px]">
                      <input
                        type="color"
                        value={stemTextColor}
                        onChange={(e) =>
                          updateCustomStyle({
                            textColorHex: e.target.value.toUpperCase(),
                          })
                        }
                        className="w-6 h-6 rounded border-0 bg-transparent cursor-pointer"
                      />
                      <span className="text-xs font-mono text-on-surface">
                        {stemTextColor}
                      </span>
                    </div>
                  </div>
                  <div>
                    <label className="block text-xs font-label text-on-surface-variant mb-1">
                      Option Color
                    </label>
                    <div className="flex items-center gap-2 bg-surface-container-low rounded-lg px-2.5 min-h-[38px]">
                      <input
                        type="color"
                        value={optionTextColor}
                        onChange={(e) =>
                          updateCustomStyle({
                            optionColorHex: e.target.value.toUpperCase(),
                          })
                        }
                        className="w-6 h-6 rounded border-0 bg-transparent cursor-pointer"
                      />
                      <span className="text-xs font-mono text-on-surface">
                        {optionTextColor}
                      </span>
                    </div>
                  </div>
                </div>

                {/* Horizontal Alignment (with Justify) & Vertical Alignment */}
                <div className="space-y-2.5">
                  <div>
                    <label className="block text-xs font-label text-on-surface-variant mb-1">
                      Horizontal Align
                    </label>
                    <div className="grid grid-cols-4 gap-1 p-1 rounded-lg bg-surface-container-low">
                      {(['left', 'center', 'right', 'justify'] as const).map(
                        (al) => (
                          <button
                            key={al}
                            type="button"
                            onClick={() => updateCustomStyle({ align: al })}
                            className={`min-h-[32px] rounded text-xs font-label capitalize cursor-pointer ${
                              (customStyle.align ?? 'left') === al
                                ? 'bg-primary text-on-primary'
                                : 'text-on-surface-variant hover:text-on-surface'
                            }`}
                          >
                            {al}
                          </button>
                        ),
                      )}
                    </div>
                  </div>

                  <div>
                    <label className="block text-xs font-label text-on-surface-variant mb-1">
                      Vertical Align
                    </label>
                    <div className="grid grid-cols-3 gap-1 p-1 rounded-lg bg-surface-container-low">
                      {(['top', 'middle', 'bottom'] as const).map((va) => (
                        <button
                          key={va}
                          type="button"
                          onClick={() =>
                            updateCustomStyle({ verticalAlign: va })
                          }
                          className={`min-h-[32px] rounded text-xs font-label capitalize cursor-pointer ${
                            verticalAlign === va
                              ? 'bg-primary text-on-primary'
                              : 'text-on-surface-variant hover:text-on-surface'
                          }`}
                        >
                          {va}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>

                {/* Line Spacing, Paragraph Gap, Option Gap */}
                <div className="grid grid-cols-3 gap-2.5">
                  <div>
                    <div className="flex items-center justify-between mb-1">
                      <label className="text-[11px] font-label text-on-surface-variant">
                        Line Spc
                      </label>
                      <span className="text-[11px] font-label font-semibold text-primary tabular-nums">
                        {lineSpacingPct}%
                      </span>
                    </div>
                    <input
                      type="range"
                      min={100}
                      max={190}
                      step={5}
                      value={lineSpacingPct}
                      onChange={(e) =>
                        updateCustomStyle({
                          lineSpacingPct: Number(e.target.value),
                        })
                      }
                      className="w-full h-2 bg-surface-container-high rounded-full appearance-none cursor-pointer"
                    />
                  </div>
                  <div>
                    <div className="flex items-center justify-between mb-1">
                      <label className="text-[11px] font-label text-on-surface-variant">
                        Para Gap
                      </label>
                      <span className="text-[11px] font-label font-semibold text-primary tabular-nums">
                        {paragraphSpacingPt}pt
                      </span>
                    </div>
                    <input
                      type="range"
                      min={0}
                      max={20}
                      step={1}
                      value={paragraphSpacingPt}
                      onChange={(e) =>
                        updateCustomStyle({
                          paragraphSpacingPt: Number(e.target.value),
                        })
                      }
                      className="w-full h-2 bg-surface-container-high rounded-full appearance-none cursor-pointer"
                    />
                  </div>
                  <div>
                    <div className="flex items-center justify-between mb-1">
                      <label className="text-[11px] font-label text-on-surface-variant">
                        Opt Gap
                      </label>
                      <span className="text-[11px] font-label font-semibold text-primary tabular-nums">
                        {optionSpacingPt ?? paragraphSpacingPt}pt
                      </span>
                    </div>
                    <input
                      type="range"
                      min={0}
                      max={18}
                      step={1}
                      value={optionSpacingPt ?? paragraphSpacingPt}
                      onChange={(e) =>
                        updateCustomStyle({
                          optionSpacingPt: Number(e.target.value),
                        })
                      }
                      className="w-full h-2 bg-surface-container-high rounded-full appearance-none cursor-pointer"
                    />
                  </div>
                </div>

                {/* Question Heading, Prefix & Option Label Style */}
                <div>
                  <label
                    htmlFor="q-heading-input"
                    className="block text-xs font-label text-on-surface-variant mb-1"
                  >
                    Heading Above Every Question (optional, supports {'{n}'})
                  </label>
                  <input
                    id="q-heading-input"
                    type="text"
                    value={customStyle.questionHeading ?? ''}
                    onChange={(e) =>
                      updateCustomStyle({ questionHeading: e.target.value })
                    }
                    placeholder="e.g. Question {n} · Practice"
                    className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-xs text-on-surface px-2.5 py-1.5 focus:border-primary focus:ring-0"
                  />
                </div>

                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label
                      htmlFor="q-prefix-input"
                      className="block text-xs font-label text-on-surface-variant mb-1"
                    >
                      Question Prefix
                    </label>
                    <input
                      id="q-prefix-input"
                      type="text"
                      value={customStyle.questionPrefix ?? '{n}. '}
                      onChange={(e) =>
                        updateCustomStyle({ questionPrefix: e.target.value })
                      }
                      placeholder="{n}. "
                      className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-xs text-on-surface px-2.5 py-1.5 focus:border-primary focus:ring-0"
                    />
                  </div>
                  <div>
                    <label
                      htmlFor="opt-style-select"
                      className="block text-xs font-label text-on-surface-variant mb-1"
                    >
                      Option Label Style
                    </label>
                    <select
                      id="opt-style-select"
                      value={customStyle.optionStyle ?? 'paren-upper'}
                      onChange={(e) =>
                        updateCustomStyle({
                          optionStyle: e.target.value as OptionLabelStyle,
                        })
                      }
                      className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-xs text-on-surface px-2.5 py-1.5 focus:border-primary focus:ring-0"
                    >
                      <option value="paren-upper">(A) (B) (C) (D)</option>
                      <option value="paren-lower">(a) (b) (c) (d)</option>
                      <option value="dot-upper">A. B. C. D.</option>
                      <option value="dot-lower">a. b. c. d.</option>
                    </select>
                  </div>
                </div>

                {/* Text Box Margins (pt) */}
                <div>
                  <label className="block text-xs font-label text-on-surface-variant mb-1">
                    Text Box Margins (pt)
                  </label>
                  <div className="grid grid-cols-4 gap-2">
                    {(
                      [
                        { key: 'marginLeftPt', label: 'L', val: marginLeftPt },
                        { key: 'marginRightPt', label: 'R', val: marginRightPt },
                        { key: 'marginTopPt', label: 'T', val: marginTopPt },
                        {
                          key: 'marginBottomPt',
                          label: 'B',
                          val: marginBottomPt,
                        },
                      ] as const
                    ).map((m) => (
                      <div
                        key={m.key}
                        className="flex items-center bg-surface-container-low rounded-lg px-2 min-h-[36px]"
                      >
                        <span className="text-[11px] font-label text-on-surface-variant mr-1">
                          {m.label}
                        </span>
                        <input
                          type="number"
                          min={0}
                          max={40}
                          value={m.val}
                          onChange={(e) =>
                            updateCustomStyle({
                              [m.key]: Math.max(
                                0,
                                Math.min(40, Number(e.target.value) || 0),
                              ),
                            })
                          }
                          className="w-full bg-transparent border-0 p-0 text-xs font-medium text-on-surface focus:ring-0 tabular-nums"
                        />
                      </div>
                    ))}
                  </div>
                </div>

                {/* Horizontal & Vertical Positioning (%) */}
                <div>
                  <div className="flex items-center justify-between mb-1">
                    <label className="text-xs font-label text-on-surface-variant">
                      Box Position &amp; Size (% of Slide)
                    </label>
                    {customStyle.customBox && (
                      <button
                        type="button"
                        onClick={() =>
                          setCustomStyle((prev) => {
                            const next = { ...prev };
                            delete next.customBox;
                            return next;
                          })
                        }
                        className="text-[11px] font-label font-semibold text-primary hover:underline cursor-pointer"
                      >
                        Reset box
                      </button>
                    )}
                  </div>
                  <div className="grid grid-cols-4 gap-2">
                    {(
                      [
                        { key: 'xPct', label: 'X%', val: activeBoxPosition.xPct },
                        { key: 'yPct', label: 'Y%', val: activeBoxPosition.yPct },
                        { key: 'wPct', label: 'W%', val: activeBoxPosition.wPct },
                        { key: 'hPct', label: 'H%', val: activeBoxPosition.hPct },
                      ] as const
                    ).map((pos) => (
                      <div
                        key={pos.key}
                        className="flex items-center bg-surface-container-low rounded-lg px-2 min-h-[36px]"
                      >
                        <span className="text-[11px] font-label text-on-surface-variant mr-1">
                          {pos.label}
                        </span>
                        <input
                          type="number"
                          min={0}
                          max={100}
                          value={Math.round(pos.val)}
                          onChange={(e) =>
                            updateCustomBoxField(
                              pos.key,
                              Number(e.target.value) || 0,
                            )
                          }
                          className="w-full bg-transparent border-0 p-0 text-xs font-medium text-on-surface focus:ring-0 tabular-nums"
                        />
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            )}

            {activeControlTab === 'bulk' && (
              <div className="space-y-4">
                {/* Questions per Slide */}
                <div>
                  <label className="block text-xs font-label text-on-surface-variant mb-1.5">
                    Questions Per Slide
                  </label>
                  <div className="grid grid-cols-3 gap-1.5 p-1 rounded-lg bg-surface-container-low">
                    {([1, 2, 3] as const).map((cnt) => (
                      <button
                        key={cnt}
                        type="button"
                        onClick={() =>
                          setBulkConfig((prev) => ({
                            ...prev,
                            questionsPerSlide: cnt,
                          }))
                        }
                        className={`min-h-[38px] rounded-md text-xs font-label font-medium transition-colors cursor-pointer ${
                          bulkConfig.questionsPerSlide === cnt
                            ? 'bg-primary text-on-primary shadow-xs'
                            : 'text-on-surface-variant hover:text-on-surface'
                        }`}
                      >
                        {cnt} / Slide
                      </button>
                    ))}
                  </div>
                </div>

                {/* Section Divider Slides */}
                <div className="space-y-2">
                  <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                    <div className="min-w-0">
                      <span className="text-sm text-on-surface block">
                        Separate Section Slides
                      </span>
                      <span className="text-[11px] font-label text-on-surface-variant block">
                        Inserts opening divider slides per section or set
                      </span>
                    </div>
                    <input
                      type="checkbox"
                      checked={bulkConfig.includeSectionSlides}
                      onChange={(e) =>
                        setBulkConfig((prev) => ({
                          ...prev,
                          includeSectionSlides: e.target.checked,
                        }))
                      }
                      className="sr-only peer"
                    />
                    <div className="w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary relative transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                  </label>

                  {bulkConfig.includeSectionSlides && (
                    <input
                      type="text"
                      value={bulkConfig.sectionTitle}
                      onChange={(e) =>
                        setBulkConfig((prev) => ({
                          ...prev,
                          sectionTitle: e.target.value,
                        }))
                      }
                      placeholder={`Custom section title (default: ${activeSet?.subject ?? 'Section'})`}
                      className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-xs text-on-surface px-3 py-1.5 focus:border-primary focus:ring-0"
                    />
                  )}
                </div>

                {/* Answer Slides */}
                <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                  <div className="min-w-0">
                    <span className="text-sm text-on-surface block">
                      Append Answer Key Slides
                    </span>
                    <span className="text-[11px] font-label text-on-surface-variant block">
                      Auto-paginated summary of answers for this range
                    </span>
                  </div>
                  <input
                    type="checkbox"
                    checked={bulkConfig.includeAnswerSlides}
                    onChange={(e) =>
                      setBulkConfig((prev) => ({
                        ...prev,
                        includeAnswerSlides: e.target.checked,
                      }))
                    }
                    className="sr-only peer"
                  />
                  <div className="w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary relative transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                </label>

                {/* Explanation Slides */}
                <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                  <div className="min-w-0">
                    <span className="text-sm text-on-surface block">
                      Append Explanation Slides
                    </span>
                    <span className="text-[11px] font-label text-on-surface-variant block">
                      {explanationsInRange > 0
                        ? `${explanationsInRange} explanation${explanationsInRange === 1 ? '' : 's'} available in range`
                        : 'Generates detailed solution slides when available'}
                    </span>
                  </div>
                  <input
                    type="checkbox"
                    checked={bulkConfig.includeExplanationSlides}
                    onChange={(e) =>
                      setBulkConfig((prev) => ({
                        ...prev,
                        includeExplanationSlides: e.target.checked,
                      }))
                    }
                    className="sr-only peer"
                  />
                  <div className="w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary relative transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                </label>

                {/* Custom Slide Numbering */}
                <div className="space-y-2">
                  <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                    <div className="min-w-0">
                      <span className="text-sm text-on-surface block">
                        Custom Slide Numbering
                      </span>
                      <span className="text-[11px] font-label text-on-surface-variant block">
                        Adds editable slide counter in the bottom-right corner
                      </span>
                    </div>
                    <input
                      type="checkbox"
                      checked={bulkConfig.customSlideNumbering}
                      onChange={(e) =>
                        setBulkConfig((prev) => ({
                          ...prev,
                          customSlideNumbering: e.target.checked,
                        }))
                      }
                      className="sr-only peer"
                    />
                    <div className="w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary relative transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                  </label>

                  {bulkConfig.customSlideNumbering && (
                    <div className="grid grid-cols-2 gap-2.5">
                      <div className="flex items-center bg-surface-container-low rounded-lg px-2.5 min-h-[38px]">
                        <span className="text-xs font-label text-on-surface-variant mr-2">
                          Start:
                        </span>
                        <input
                          type="number"
                          min={1}
                          value={bulkConfig.slideNumberStart}
                          onChange={(e) =>
                            setBulkConfig((prev) => ({
                              ...prev,
                              slideNumberStart: Math.max(
                                1,
                                Number(e.target.value) || 1,
                              ),
                            }))
                          }
                          className="w-full bg-transparent border-0 p-0 text-xs font-medium text-on-surface focus:ring-0 tabular-nums"
                        />
                      </div>
                      <input
                        type="text"
                        value={bulkConfig.slideNumberFormat}
                        onChange={(e) =>
                          setBulkConfig((prev) => ({
                            ...prev,
                            slideNumberFormat: e.target.value,
                          }))
                        }
                        placeholder="Slide {n} / {total}"
                        className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-xs text-on-surface px-2.5 py-1.5 focus:border-primary focus:ring-0"
                      />
                    </div>
                  )}
                </div>
              </div>
            )}
          </section>

          {/* 4) Primary Generate PowerPoint Button & Honest Progress */}
          <section className="md:col-span-2 lg:col-span-1 bg-surface-container-lowest rounded-xl p-4 sm:p-6 border border-outline-variant/15 min-w-0">
            <button
              type="button"
              onClick={() => {
                if (!activeSet || rangedQuestions.length === 0) {
                  onToast('Please select or upload a question set first.');
                  return;
                }
                setPendingExportMode('generate');
              }}
              disabled={isGenerating}
              className="w-full min-h-[48px] py-3.5 px-5 rounded-xl bg-gradient-to-r from-primary to-primary-container text-on-primary font-label font-semibold text-sm flex items-center justify-center gap-2 shadow-sm hover:opacity-95 transition-all active:scale-[0.99] cursor-pointer disabled:opacity-60"
            >
              <span className="material-symbols-outlined text-[20px]">
                auto_awesome
              </span>
              <span>
                {isGenerating
                  ? 'Building Editable PowerPoint...'
                  : `Generate PowerPoint (${totalSlides} Slide${totalSlides === 1 ? '' : 's'})`}
              </span>
            </button>

            <div className="mt-4">
              <div className="flex items-center justify-between gap-2 text-xs font-label mb-1.5 tabular-nums">
                <span className="text-on-surface-variant min-w-0 truncate">
                  {isGenerating
                    ? genStatusLabel || `Building ${totalSlides} slides...`
                    : `Deck plan: ${deckSummaryParts.join(' · ')} (${totalSlides} total)`}
                </span>
                <span className="text-primary font-semibold shrink-0">
                  {isGenerating
                    ? `${genProgress}%`
                    : genProgress === 100
                      ? 'Built'
                      : 'Ready'}
                </span>
              </div>
              <div className="w-full h-1.5 bg-surface-container-high rounded-full overflow-hidden">
                <div
                  className="h-full bg-primary rounded-full transition-all duration-300"
                  style={{ width: `${genProgress}%` }}
                />
              </div>
            </div>
          </section>
        </div>

        {/* Right Column: Intelligent AI Command Prompt Box + Slide Quality Check + 16:9 Live Preview */}
        <div className="lg:col-span-7 min-w-0 flex flex-col gap-5 sm:gap-6 lg:sticky lg:top-24">
          {/* Upgraded AI-Powered Command Prompt Box (preserved in its exact position) */}
          <section className="bg-surface-container-lowest rounded-2xl p-4 sm:p-6 border border-outline-variant/20 shadow-xs min-w-0">
            {/* Header + Undo / Redo / Reset */}
            <div className="flex flex-wrap items-start justify-between gap-3 mb-3">
              <div className="flex items-start gap-2.5 min-w-0">
                <span className="w-8 h-8 rounded-lg bg-primary-fixed text-on-primary-fixed flex items-center justify-center shrink-0">
                  <span className="material-symbols-outlined text-[18px]">
                    terminal
                  </span>
                </span>
                <div className="min-w-0">
                  <div className="flex items-center gap-2 flex-wrap">
                    <h2 className="text-sm font-label font-semibold text-on-surface leading-tight">
                      Command Prompt Box
                    </h2>
                    {scopedOverrideCount > 0 && (
                      <span className="text-[11px] font-label font-medium text-primary">
                        · {scopedOverrideCount} scoped override
                        {scopedOverrideCount === 1 ? '' : 's'}
                      </span>
                    )}
                  </div>
                  <p className="text-xs font-label text-on-surface-variant mt-0.5 leading-snug">
                    Describe PowerPoint edits in natural language — preview
                    exact operations before applying
                  </p>
                </div>
              </div>

              <div className="flex items-center gap-1.5 shrink-0">
                <button
                  type="button"
                  onClick={handleUndo}
                  disabled={undoStack.length === 0}
                  title="Undo last formatting change"
                  className="inline-flex items-center gap-1 min-h-[34px] px-2 rounded-md text-xs font-label font-medium text-primary hover:bg-surface-container-low disabled:opacity-35 cursor-pointer disabled:cursor-not-allowed whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[15px]">
                    undo
                  </span>
                  <span>Undo</span>
                </button>
                <button
                  type="button"
                  onClick={handleRedo}
                  disabled={redoStack.length === 0}
                  title="Redo formatting change"
                  className="inline-flex items-center gap-1 min-h-[34px] px-2 rounded-md text-xs font-label font-medium text-primary hover:bg-surface-container-low disabled:opacity-35 cursor-pointer disabled:cursor-not-allowed whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[15px]">
                    redo
                  </span>
                  <span>Redo</span>
                </button>
                {hasCustomStyleOverrides && (
                  <button
                    type="button"
                    onClick={() => {
                      commitEditorState(
                        {
                          ...committedState,
                          fontSizePt: DEFAULT_QUESTION_FONT_PT,
                          optionFontSizePt: DEFAULT_OPTION_FONT_PT,
                          customStyle: {},
                          slideOverrides: {},
                          questionOverrides: {},
                        },
                        { pushHistory: true },
                      );
                      setCommandError(null);
                      setAmbiguousHint(null);
                      onToast(
                        'Reset all formatting & scoped overrides to defaults (24pt / 20pt)',
                      );
                    }}
                    className="min-h-[34px] px-2 rounded-md text-xs font-label font-medium text-on-surface-variant hover:text-primary hover:bg-surface-container-low transition-colors cursor-pointer whitespace-nowrap"
                  >
                    Reset
                  </button>
                )}
              </div>
            </div>

            {/* Scope Target Bar (All Slides / Current Slide / Slide Range / Questions) */}
            <div className="mb-2.5 flex flex-wrap items-center gap-1.5">
              <span className="text-[11px] font-label text-on-surface-variant mr-1">
                Apply to:
              </span>
              {(
                [
                  { id: 'all', label: 'All Slides' },
                  { id: 'current', label: `Slide ${clampedCurrent}` },
                  { id: 'slide-range', label: 'Slide Range' },
                  { id: 'questions', label: 'Questions' },
                ] as const
              ).map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => setScopePickerMode(opt.id)}
                  className={`min-h-[28px] px-2.5 py-0.5 rounded-md text-[11px] font-label font-medium transition-colors cursor-pointer ${
                    scopePickerMode === opt.id
                      ? 'bg-primary text-on-primary'
                      : 'bg-surface-container-low text-on-surface-variant hover:text-on-surface'
                  }`}
                >
                  {opt.label}
                </button>
              ))}

              {scopePickerMode === 'slide-range' && (
                <div className="flex items-center gap-1.5 text-[11px] font-label ml-1">
                  <input
                    type="number"
                    min={1}
                    max={totalSlides}
                    value={scopeRangeFrom}
                    onChange={(e) =>
                      setScopeRangeFrom(Math.max(1, Number(e.target.value) || 1))
                    }
                    className="w-12 h-7 rounded bg-surface-container-low border border-outline-variant/30 px-1.5 text-center text-on-surface tabular-nums"
                    aria-label="From slide"
                  />
                  <span className="text-on-surface-variant">–</span>
                  <input
                    type="number"
                    min={1}
                    max={totalSlides}
                    value={scopeRangeTo}
                    onChange={(e) =>
                      setScopeRangeTo(Math.max(1, Number(e.target.value) || 1))
                    }
                    className="w-12 h-7 rounded bg-surface-container-low border border-outline-variant/30 px-1.5 text-center text-on-surface tabular-nums"
                    aria-label="To slide"
                  />
                </div>
              )}

              {scopePickerMode === 'questions' && (
                <input
                  type="text"
                  value={scopeQuestionsText}
                  onChange={(e) => setScopeQuestionsText(e.target.value)}
                  placeholder="e.g. 1, 3, 5"
                  aria-label="Question numbers"
                  className="w-28 h-7 rounded bg-surface-container-low border border-outline-variant/30 px-2 text-[11px] font-label text-on-surface"
                />
              )}
            </div>

            {/* Prompt Input Box */}
            <div className="rounded-xl bg-surface-container-low border border-outline-variant/25 focus-within:border-primary transition-colors p-3">
              <div className="flex items-start gap-2.5">
                <span className="font-mono text-sm font-bold text-primary select-none pt-1">
                  &gt;_
                </span>
                <textarea
                  rows={2}
                  value={commandInput}
                  onChange={(e) => setCommandInput(e.target.value)}
                  onKeyDown={handleCommandKeyDown}
                  disabled={isRunningCommand}
                  placeholder='e.g. "Set question font to Arial 24pt bold, make options yellow, add 10pt paragraph spacing, move 20px downward below banner..."'
                  className="w-full resize-none bg-transparent border-0 p-0 text-sm text-on-surface placeholder:text-on-surface-variant/60 focus:ring-0 focus:outline-none leading-relaxed"
                />
              </div>

              {/* Inline Save Custom Command Form */}
              {isSavingCommand && (
                <div className="mt-2.5 pt-2.5 border-t border-outline-variant/15 flex flex-wrap items-center gap-2">
                  <input
                    type="text"
                    value={saveCommandName}
                    onChange={(e) => setSaveCommandName(e.target.value)}
                    placeholder="Name this reusable command..."
                    className="flex-1 min-w-[160px] min-h-[34px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 px-2.5 text-xs text-on-surface focus:border-primary focus:ring-0"
                  />
                  <button
                    type="button"
                    onClick={handleSaveCustomCommand}
                    className="min-h-[34px] px-3 rounded-lg bg-primary text-on-primary text-xs font-label font-semibold cursor-pointer"
                  >
                    Save
                  </button>
                  <button
                    type="button"
                    onClick={() => setIsSavingCommand(false)}
                    className="min-h-[34px] px-2.5 rounded-lg bg-surface-container-high text-on-surface-variant text-xs font-label cursor-pointer"
                  >
                    Cancel
                  </button>
                </div>
              )}

              <div className="mt-3 pt-2.5 border-t border-outline-variant/15 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
                <span className="text-[11px] font-label text-on-surface-variant">
                  Press{' '}
                  <kbd className="font-mono px-1 py-0.5 rounded bg-surface-container-high text-on-surface">
                    Enter
                  </kbd>{' '}
                  to preview planned operations before applying
                </span>

                <div className="flex items-center gap-2 w-full sm:w-auto">
                  <button
                    type="button"
                    disabled={!commandInput.trim() || isRunningCommand}
                    onClick={() => setIsSavingCommand((v) => !v)}
                    title="Save as custom reusable command"
                    className="min-h-[40px] px-2.5 py-2 rounded-lg bg-surface-container-high hover:bg-surface-variant text-on-surface-variant hover:text-primary text-xs font-label font-medium inline-flex items-center justify-center gap-1 disabled:opacity-40 cursor-pointer whitespace-nowrap"
                  >
                    <span className="material-symbols-outlined text-[15px]">
                      bookmark_add
                    </span>
                    <span className="hidden sm:inline">Save</span>
                  </button>
                  <button
                    type="button"
                    disabled={isRunningCommand || !commandInput.trim()}
                    onClick={() => void handleAnalyzeCommand('preview')}
                    className="flex-1 sm:flex-none min-h-[40px] inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-lg bg-surface-container-high hover:bg-surface-variant text-primary text-xs font-label font-semibold transition-colors disabled:opacity-50 cursor-pointer whitespace-nowrap"
                  >
                    <span className="material-symbols-outlined text-[16px]">
                      {isRunningCommand ? 'progress_activity' : 'visibility'}
                    </span>
                    <span>
                      {isRunningCommand ? 'Analyzing...' : 'Preview Plan'}
                    </span>
                  </button>
                  <button
                    type="button"
                    disabled={isRunningCommand || !commandInput.trim()}
                    onClick={() => void handleAnalyzeCommand('apply')}
                    className="flex-1 sm:flex-none min-h-[40px] inline-flex items-center justify-center gap-1.5 px-4 py-2 rounded-lg bg-primary text-on-primary text-xs font-label font-semibold hover:opacity-95 transition-opacity active:scale-[0.98] disabled:opacity-50 cursor-pointer whitespace-nowrap"
                  >
                    <span className="material-symbols-outlined text-[16px]">
                      {isRunningCommand ? 'progress_activity' : 'bolt'}
                    </span>
                    <span>Apply Now</span>
                  </button>
                </div>
              </div>
            </div>

            {/* Structured Pending Change Plan (Review & Preview Before Applying) */}
            {pendingPlan && (
              <div className="mt-3 rounded-xl bg-surface-container-low border border-primary/40 p-3.5 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-2 flex-wrap">
                    <span className="material-symbols-outlined text-[17px] text-primary">
                      fact_check
                    </span>
                    <span className="text-xs font-label font-semibold text-on-surface">
                      Planned Formatting Operations (
                      {pendingPlan.result.appliedOperations.length})
                    </span>
                    <span className="px-2 py-0.5 rounded bg-primary-fixed/50 text-primary text-[11px] font-label font-semibold">
                      {formatScopeLabel(pendingPlan.result.effectiveScope)}
                    </span>
                    <span className="text-[11px] font-label text-on-surface-variant">
                      {pendingPlan.response.sourceEngine === 'gemini'
                        ? 'Gemini AI → Deterministic Engine'
                        : 'Deterministic Engine'}
                    </span>
                  </div>

                  <button
                    type="button"
                    onClick={() => setIsPreviewingPending((v) => !v)}
                    className={`min-h-[30px] px-2.5 rounded-md text-[11px] font-label font-semibold inline-flex items-center gap-1 cursor-pointer ${
                      isPreviewingPending
                        ? 'bg-primary text-on-primary'
                        : 'bg-surface-container-high text-on-surface-variant'
                    }`}
                  >
                    <span className="material-symbols-outlined text-[14px]">
                      {isPreviewingPending ? 'visibility' : 'visibility_off'}
                    </span>
                    <span>
                      {isPreviewingPending
                        ? 'Previewing After'
                        : 'Showing Before'}
                    </span>
                  </button>
                </div>

                {/* Exact structured operations list */}
                <ul className="space-y-1.5">
                  {pendingPlan.result.appliedOperations.map((op) => (
                    <li
                      key={op.id}
                      className="flex items-start gap-2 text-xs leading-snug bg-surface-container-lowest/70 px-2.5 py-1.5 rounded-lg"
                    >
                      <span className="material-symbols-outlined text-[14px] text-primary shrink-0 mt-0.5">
                        subdirectory_arrow_right
                      </span>
                      <div className="min-w-0">
                        <span className="font-label font-semibold text-on-surface">
                          {op.targetElement}
                        </span>{' '}
                        <span className="text-on-surface-variant">
                          · {op.action}:
                        </span>{' '}
                        <span className="text-on-surface">{op.detail}</span>
                      </div>
                    </li>
                  ))}
                </ul>

                {/* Safety guarantees + Scope quick retarget + Commit/Discard */}
                <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-outline-variant/15">
                  <span className="text-[11px] font-label text-on-surface-variant inline-flex items-center gap-1">
                    <span className="material-symbols-outlined text-[14px] text-emerald-400">
                      verified_user
                    </span>
                    <span>
                      Logos &amp; banners protected ·{' '}
                      {pendingPlan.nextQuestions
                        ? 'Question text edit confirmed'
                        : 'Question wording untouched'}
                    </span>
                  </span>

                  <div className="flex flex-wrap items-center gap-2">
                    {pendingPlan.result.effectiveScope.type !== 'all' ? (
                      <button
                        type="button"
                        onClick={() =>
                          handleRetargetPendingScope({ type: 'all' })
                        }
                        className="min-h-[34px] px-2.5 rounded-lg bg-surface-container-high text-[11px] font-label font-medium text-on-surface hover:text-primary cursor-pointer"
                      >
                        Switch to All Slides
                      </button>
                    ) : (
                      <button
                        type="button"
                        onClick={() =>
                          handleRetargetPendingScope({
                            type: 'current-slide',
                            slideIndex: clampedCurrent,
                          })
                        }
                        className="min-h-[34px] px-2.5 rounded-lg bg-surface-container-high text-[11px] font-label font-medium text-on-surface hover:text-primary cursor-pointer"
                      >
                        Only Slide {clampedCurrent}
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => setPendingPlan(null)}
                      className="min-h-[34px] px-3 rounded-lg bg-surface-container-high text-xs font-label font-medium text-on-surface-variant hover:text-on-surface cursor-pointer"
                    >
                      Discard
                    </button>
                    <button
                      type="button"
                      onClick={() => void commitPendingPlan(pendingPlan)}
                      className="min-h-[34px] px-3.5 rounded-lg bg-primary text-on-primary text-xs font-label font-semibold hover:opacity-95 cursor-pointer inline-flex items-center gap-1"
                    >
                      <span className="material-symbols-outlined text-[15px]">
                        check
                      </span>
                      <span>Apply Changes</span>
                    </button>
                  </div>
                </div>
              </div>
            )}

            {/* Ambiguity / Clarification Message */}
            {ambiguousHint && (
              <div className="mt-3 px-3.5 py-2.5 rounded-lg bg-amber-500/15 border border-amber-500/30 text-on-surface text-xs font-label flex items-start gap-2">
                <span className="material-symbols-outlined text-[16px] text-amber-400 shrink-0 mt-0.5">
                  help
                </span>
                <div className="min-w-0">
                  <span className="font-semibold block text-amber-300 mb-0.5">
                    Clarification Needed — No Changes Applied
                  </span>
                  <span className="text-on-surface-variant leading-relaxed break-words">
                    {ambiguousHint}
                  </span>
                </div>
              </div>
            )}

            {/* API / Runtime Error Banner */}
            {commandError && (
              <div className="mt-3 px-3.5 py-2.5 rounded-lg bg-error-container text-on-error-container text-xs font-label flex items-start gap-2">
                <span className="material-symbols-outlined text-[16px] shrink-0 mt-0.5">
                  error
                </span>
                <span className="min-w-0 break-words">{commandError}</span>
              </div>
            )}

            {/* Assistant Sub-Tabs: Formatting Presets / Saved Commands / Recent History */}
            <div className="mt-3 pt-3 border-t border-outline-variant/15">
              <div className="flex items-center gap-1.5 mb-2.5">
                {(
                  [
                    { id: 'presets', label: 'Formatting Presets' },
                    {
                      id: 'saved',
                      label: `Saved (${savedCommands.length})`,
                    },
                    {
                      id: 'history',
                      label: `History (${commandHistory.length})`,
                    },
                  ] as const
                ).map((t) => (
                  <button
                    key={t.id}
                    type="button"
                    onClick={() => setAssistantTab(t.id)}
                    className={`min-h-[28px] px-2.5 py-0.5 rounded-md text-[11px] font-label font-medium transition-colors cursor-pointer ${
                      assistantTab === t.id
                        ? 'bg-surface-container-high text-primary font-semibold'
                        : 'text-on-surface-variant hover:text-on-surface'
                    }`}
                  >
                    {t.label}
                  </button>
                ))}
              </div>

              {assistantTab === 'presets' && (
                <div className="flex flex-wrap gap-1.5">
                  {FORMATTING_PRESETS.map((item) => (
                    <button
                      key={item.label}
                      type="button"
                      disabled={isRunningCommand}
                      onClick={() => {
                        setCommandInput(item.prompt);
                        void handleAnalyzeCommand(
                          'preview',
                          item.prompt,
                          'preset',
                        );
                      }}
                      className="min-h-[32px] px-2.5 py-1 rounded-md bg-surface-container-low hover:bg-surface-container-high text-xs font-label text-on-surface-variant hover:text-on-surface transition-colors cursor-pointer disabled:opacity-50 text-left whitespace-normal sm:whitespace-nowrap"
                    >
                      {item.label}
                    </button>
                  ))}
                </div>
              )}

              {assistantTab === 'saved' && (
                <div className="space-y-1.5 max-h-32 overflow-y-auto">
                  {savedCommands.length === 0 ? (
                    <p className="text-xs font-label text-on-surface-variant py-1">
                      No saved commands yet. Type any instruction above and
                      click <span className="text-on-surface font-medium">Save</span>{' '}
                      to store it for one-click reuse.
                    </p>
                  ) : (
                    savedCommands.map((cmd) => (
                      <div
                        key={cmd.id}
                        className="flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg bg-surface-container-low"
                      >
                        <button
                          type="button"
                          onClick={() => {
                            setCommandInput(cmd.prompt);
                            void handleAnalyzeCommand('preview', cmd.prompt);
                          }}
                          className="min-w-0 text-left flex-1 cursor-pointer"
                        >
                          <span className="block text-xs font-label font-semibold text-on-surface truncate">
                            {cmd.name}
                          </span>
                          <span className="block text-[11px] text-on-surface-variant truncate">
                            &ldquo;{cmd.prompt}&rdquo;
                          </span>
                        </button>
                        <button
                          type="button"
                          onClick={() => handleDeleteSavedCommand(cmd.id)}
                          aria-label={`Delete ${cmd.name}`}
                          className="w-7 h-7 rounded flex items-center justify-center text-on-surface-variant hover:text-error cursor-pointer shrink-0"
                        >
                          <span className="material-symbols-outlined text-[15px]">
                            delete
                          </span>
                        </button>
                      </div>
                    ))
                  )}
                </div>
              )}

              {assistantTab === 'history' && (
                <div className="space-y-1.5 max-h-32 overflow-y-auto">
                  {commandHistory.length === 0 ? (
                    <p className="text-xs font-label text-on-surface-variant py-1">
                      Applied formatting commands will appear here so you can
                      re-run or audit every change.
                    </p>
                  ) : (
                    commandHistory.map((item) => (
                      <div
                        key={item.id}
                        className="flex items-start justify-between gap-2 px-2.5 py-1.5 rounded-lg bg-surface-container-low text-xs"
                      >
                        <div className="min-w-0">
                          <div className="flex items-center gap-1.5 flex-wrap">
                            <span className="font-label font-medium text-on-surface break-words">
                              {item.summary}
                            </span>
                            <span className="text-[10px] font-label text-primary">
                              [{item.scopeLabel} · {item.operationCount} op
                              {item.operationCount === 1 ? '' : 's'}]
                            </span>
                          </div>
                          <span className="block text-[11px] text-on-surface-variant truncate">
                            {item.timestamp} · &ldquo;{item.prompt}&rdquo;
                          </span>
                        </div>
                        <button
                          type="button"
                          onClick={() => {
                            setCommandInput(item.prompt);
                            void handleAnalyzeCommand('preview', item.prompt);
                          }}
                          className="text-[11px] font-label font-semibold text-primary hover:underline cursor-pointer shrink-0 pt-0.5"
                        >
                          Re-run
                        </button>
                      </div>
                    ))
                  )}
                </div>
              )}
            </div>
          </section>

          {/* Pre-Export Slide Quality Check Banner */}
          <section className="bg-surface-container-lowest rounded-xl px-4 py-3 border border-outline-variant/15 min-w-0">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 min-w-0">
                <span
                  className={`material-symbols-outlined text-[18px] shrink-0 ${
                    qualityIssues.length === 0
                      ? 'text-emerald-400'
                      : 'text-amber-400'
                  }`}
                >
                  {qualityIssues.length === 0 ? 'verified' : 'rule'}
                </span>
                <div className="min-w-0">
                  <span className="text-xs font-label font-semibold text-on-surface">
                    Slide Quality Check:{' '}
                  </span>
                  <span className="text-xs font-label text-on-surface-variant">
                    {qualityIssues.length === 0
                      ? `All ${totalSlides} slide${totalSlides === 1 ? '' : 's'} passed · No overflow, overlap, or missing options`
                      : `${qualityIssues.length} alert${qualityIssues.length === 1 ? '' : 's'} detected across ${totalSlides} slides`}
                  </span>
                </div>
              </div>

              {qualityIssues.length > 0 && (
                <button
                  type="button"
                  onClick={() => setShowQcDetails((v) => !v)}
                  className="text-xs font-label font-semibold text-primary hover:underline cursor-pointer shrink-0"
                >
                  {showQcDetails ? 'Hide alerts' : 'Review alerts'}
                </button>
              )}
            </div>

            {qualityIssues.length > 0 && (
              <div className="mt-2 flex flex-wrap gap-1.5">
                {Array.from(qcByCategory.entries()).map(([cat, cnt]) => (
                  <span
                    key={cat}
                    className="px-2 py-0.5 rounded bg-surface-container-high text-[11px] font-label text-on-surface-variant"
                  >
                    {QC_CATEGORY_LABELS[cat]}: {cnt}
                  </span>
                ))}
              </div>
            )}

            {showQcDetails && qualityIssues.length > 0 && (
              <div className="mt-3 pt-2.5 border-t border-outline-variant/15 space-y-1.5 max-h-44 overflow-y-auto">
                {qualityIssues.map((iss) => (
                  <button
                    key={iss.id}
                    type="button"
                    onClick={() => setCurrentSlide(iss.slideIndex)}
                    className="w-full text-left flex items-start justify-between gap-2 px-2.5 py-2 rounded-lg bg-surface-container-low hover:bg-surface-container transition-colors cursor-pointer"
                  >
                    <div className="flex items-start gap-2 min-w-0">
                      <span
                        className={`material-symbols-outlined text-[15px] mt-0.5 shrink-0 ${
                          iss.severity === 'error'
                            ? 'text-error'
                            : 'text-amber-400'
                        }`}
                      >
                        {iss.severity === 'error' ? 'error' : 'warning'}
                      </span>
                      <span className="text-xs text-on-surface leading-snug break-words">
                        {iss.message}
                      </span>
                    </div>
                    <span className="text-[11px] font-label font-semibold text-primary shrink-0 tabular-nums">
                      Slide {iss.slideIndex}
                    </span>
                  </button>
                ))}
              </div>
            )}
          </section>

          {/* 16:9 Live Template Preview Card */}
          <div className="bg-surface-container-low rounded-2xl p-4 sm:p-6 lg:p-7 border border-outline-variant/15 min-w-0">
            {/* Preview Header */}
            <div className="flex flex-wrap items-center justify-between mb-3 sm:mb-4 gap-2">
              <div className="flex items-center gap-2 flex-wrap min-w-0">
                <span className="text-xs font-label uppercase tracking-wider text-on-surface-variant font-semibold">
                  Live Slide Preview
                </span>
                <span className="text-xs font-label text-primary font-medium tabular-nums">
                  {activeSlidePlan?.title ?? `Slide ${clampedCurrent}`} ·{' '}
                  {activeCustomStyle.customBox
                    ? 'Custom Box'
                    : activePlacementMode === 'template'
                      ? 'Template Placeholder'
                      : activePlacementMode === 'right-half'
                        ? 'Right Half'
                        : activePlacementMode === 'left-half'
                          ? 'Left Half'
                          : 'Full Width'}
                </span>
                {effectiveActiveSlide.hasScopedOverride && (
                  <span className="px-2 py-0.5 rounded bg-surface-container-high text-[10px] font-label font-semibold text-tertiary">
                    Custom Slide Style
                  </span>
                )}
                {isShowingPendingPreview && (
                  <span className="px-2 py-0.5 rounded bg-primary text-on-primary text-[10px] font-label font-semibold">
                    Previewing Proposed Plan
                  </span>
                )}
              </div>
              <span className="text-xs font-label text-on-surface-variant whitespace-nowrap tabular-nums">
                {activeSlidePreviewData.mainFit.fittedQuestionPt}pt /{' '}
                {activeSlidePreviewData.mainFit.fittedOptionPt}pt ·{' '}
                {template.aspect}
              </span>
            </div>

            {/* Smart Fit Feedback Line */}
            {(activeFitNotes.length > 0 || activeSlideHasOverflow) && (
              <div
                className={`mb-3 px-3 py-1.5 rounded-lg text-[11px] font-label flex items-center gap-1.5 ${
                  activeSlideHasOverflow
                    ? 'bg-error-container/70 text-on-error-container'
                    : 'bg-surface-container-lowest text-on-surface-variant border border-outline-variant/15'
                }`}
              >
                <span className="material-symbols-outlined text-[14px] shrink-0">
                  {activeSlideHasOverflow ? 'warning' : 'fit_screen'}
                </span>
                <span className="truncate">
                  {activeSlideHasOverflow
                    ? 'Text exceeds current box even at readable floor — try Full Width or fewer questions per slide.'
                    : `Intelligent Fit: ${activeFitNotes.join(' · ')}`}
                </span>
              </div>
            )}

            {/* True-Scale 16:9 Slide Canvas */}
            <div
              ref={previewCanvasRef}
              className={`aspect-video w-full rounded-xl shadow-[0_12px_40px_rgba(0,0,0,0.22)] overflow-hidden relative border group ${
                isShowingPendingPreview
                  ? 'border-primary ring-2 ring-primary/40'
                  : 'border-outline-variant/20'
              }`}
              style={{ backgroundColor: slideBgHex }}
            >
              {/* Top accent bar for built-in full-width slides */}
              {!template.isUploadedMaster &&
                activePlacementMode !== 'right-half' &&
                activePlacementMode !== 'left-half' && (
                  <div className="absolute top-0 left-0 right-0 h-1 bg-gradient-to-r from-primary to-primary-container z-10" />
                )}

              {/* Rendered protected template images (banners, logos, watermarks, backgrounds) */}
              {template.isUploadedMaster &&
                (selectedSlideMeta?.images ?? []).map((img, idx) => (
                  <img
                    key={idx}
                    src={img.src}
                    alt=""
                    className="absolute pointer-events-none select-none object-fill"
                    style={{
                      left: `${img.xPct}%`,
                      top: `${img.yPct}%`,
                      width: `${img.wPct}%`,
                      height: `${img.hPct}%`,
                    }}
                  />
                ))}

              {/* Teaching-board guide when built-in right-half canvas is active */}
              {!template.isUploadedMaster &&
                activeSlidePlan?.kind === 'question' &&
                activePlacementMode === 'right-half' &&
                !activeCustomStyle.customBox && (
                  <div className="absolute left-[5%] top-[14%] w-[40%] h-[72%] flex flex-col items-center justify-center text-center pointer-events-none select-none opacity-35 border border-dashed border-white/25 rounded-lg px-2 sm:px-4">
                    <span className="material-symbols-outlined text-[18px] sm:text-[24px] text-white/70 mb-1">
                      draw
                    </span>
                    <p className="text-[9px] sm:text-[11px] font-label text-white/80 leading-snug">
                      Left half clear for diagrams &amp; notes
                    </p>
                  </div>
                )}

              {/* Optional mapped Title Placeholder */}
              {mappedTitleBox && activeSlidePlan?.kind === 'question' && (
                <div
                  className="absolute z-10 overflow-hidden flex items-center"
                  style={{
                    left: `${mappedTitleBox.xPct}%`,
                    top: `${mappedTitleBox.yPct}%`,
                    width: `${mappedTitleBox.wPct}%`,
                    height: `${mappedTitleBox.hPct}%`,
                    fontFamily: boardFontFamily,
                    textAlign: mappedTitleBox.align ?? boardAlign,
                    color: stemTextColor,
                    fontWeight: 700,
                    fontSize: `${ptToPx(Math.min(28, effectiveQuestionPt))}px`,
                  }}
                >
                  <span className="truncate w-full">
                    {activeSlidePlan.subtitle || activeSet?.subject}
                  </span>
                </div>
              )}

              {/* Main Content Bounding Box */}
              <div
                className={`absolute z-10 overflow-hidden flex flex-col ${verticalAlignClass} transition-all group-hover:outline group-hover:outline-1 group-hover:outline-dashed group-hover:outline-primary/60`}
                style={{
                  left: `${activeSlidePreviewData.mainFit.fittedBox.xPct}%`,
                  top: `${activeSlidePreviewData.mainFit.fittedBox.yPct}%`,
                  width: `${activeSlidePreviewData.mainFit.fittedBox.wPct}%`,
                  height: `${activeSlidePreviewData.mainFit.fittedBox.hPct}%`,
                  paddingLeft: `${ptToPx(marginLeftPt)}px`,
                  paddingRight: `${ptToPx(marginRightPt)}px`,
                  paddingTop: `${ptToPx(marginTopPt)}px`,
                  paddingBottom: `${ptToPx(marginBottomPt)}px`,
                  fontFamily: boardFontFamily,
                  textAlign: boardAlign,
                }}
              >
                {renderSlideLines(
                  activeSlidePreviewData.mainLines,
                  activeSlidePreviewData.mainFit,
                )}
              </div>

              {/* Optional Separate Mapped Options Box */}
              {mappedOptionsBox &&
                activeSlidePreviewData.optFit &&
                activeSlidePreviewData.optionLines.length > 0 && (
                  <div
                    className={`absolute z-10 overflow-hidden flex flex-col ${verticalAlignClass} transition-all group-hover:outline group-hover:outline-1 group-hover:outline-dashed group-hover:outline-tertiary/70`}
                    style={{
                      left: `${activeSlidePreviewData.optFit.fittedBox.xPct}%`,
                      top: `${activeSlidePreviewData.optFit.fittedBox.yPct}%`,
                      width: `${activeSlidePreviewData.optFit.fittedBox.wPct}%`,
                      height: `${activeSlidePreviewData.optFit.fittedBox.hPct}%`,
                      paddingLeft: `${ptToPx(marginLeftPt)}px`,
                      paddingRight: `${ptToPx(marginRightPt)}px`,
                      paddingTop: `${ptToPx(marginTopPt)}px`,
                      paddingBottom: `${ptToPx(marginBottomPt)}px`,
                      fontFamily: boardFontFamily,
                      textAlign: boardAlign,
                    }}
                  >
                    {renderSlideLines(
                      activeSlidePreviewData.optionLines,
                      activeSlidePreviewData.optFit,
                    )}
                  </div>
                )}

              {/* Custom Slide Numbering Overlay */}
              {displayState.bulkConfig.customSlideNumbering &&
                activeSlidePlan?.displaySlideNumber && (
                  <div
                    className="absolute right-[3%] bottom-[3%] z-20 pointer-events-none select-none font-medium opacity-80"
                    style={{
                      fontFamily: boardFontFamily,
                      color: stemTextColor,
                      fontSize: `${ptToPx(11)}px`,
                    }}
                  >
                    {activeSlidePlan.displaySlideNumber}
                  </div>
                )}
            </div>

            {/* Slide Navigation & Export Bar */}
            <div className="mt-5 sm:mt-6 flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-3 sm:gap-4">
              <div className="flex items-center justify-between sm:justify-start gap-2 bg-surface-container-lowest px-2 py-1.5 rounded-xl border border-outline-variant/15 tabular-nums min-w-0">
                <button
                  type="button"
                  onClick={() => setCurrentSlide((c) => Math.max(1, c - 1))}
                  disabled={clampedCurrent <= 1}
                  className="w-9 h-9 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-low hover:text-primary transition-colors disabled:opacity-40 cursor-pointer shrink-0"
                  aria-label="Previous slide"
                >
                  <span className="material-symbols-outlined text-[20px]">
                    chevron_left
                  </span>
                </button>
                <select
                  aria-label="Jump to slide"
                  value={clampedCurrent}
                  onChange={(e) => setCurrentSlide(Number(e.target.value))}
                  className="bg-transparent border-0 text-xs sm:text-sm font-label font-medium text-on-surface focus:ring-0 py-1 pr-6 max-w-[180px] truncate cursor-pointer"
                >
                  {deckPlan.map((s) => (
                    <option key={s.id} value={s.slideIndex}>
                      {s.slideIndex}/{totalSlides} · {s.title}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  onClick={() =>
                    setCurrentSlide((c) => Math.min(totalSlides, c + 1))
                  }
                  disabled={clampedCurrent >= totalSlides}
                  className="w-9 h-9 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-low hover:text-primary transition-colors disabled:opacity-40 cursor-pointer shrink-0"
                  aria-label="Next slide"
                >
                  <span className="material-symbols-outlined text-[20px]">
                    chevron_right
                  </span>
                </button>
              </div>

              <div className="grid grid-cols-1 sm:flex sm:flex-wrap items-center gap-2.5 w-full sm:w-auto">
                <button
                  type="button"
                  onClick={() => {
                    if (!activeSet || rangedQuestions.length === 0) {
                      onToast('Please select or upload a question set first.');
                      return;
                    }
                    setPendingExportMode('drive');
                  }}
                  disabled={isGenerating}
                  className="min-h-[44px] px-4 py-2.5 rounded-xl bg-surface-container-high hover:bg-surface-variant text-primary font-label font-semibold text-sm flex items-center justify-center gap-2 transition-all active:scale-[0.98] cursor-pointer disabled:opacity-60 whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[20px]">
                    add_to_drive
                  </span>
                  <span>Save to Drive</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (!activeSet || rangedQuestions.length === 0) {
                      onToast('Please select or upload a question set first.');
                      return;
                    }
                    setPendingExportMode('download');
                  }}
                  disabled={isGenerating}
                  className="min-h-[44px] px-5 py-2.5 rounded-xl bg-gradient-to-r from-primary to-primary-container text-on-primary font-label font-semibold text-sm flex items-center justify-center gap-2 shadow-sm hover:opacity-95 transition-all active:scale-[0.98] cursor-pointer disabled:opacity-60 whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[20px]">
                    download
                  </span>
                  <span>Download Final PPTX</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Pre-Generation Validation Report Modal */}
      <PptValidationModal
        open={pendingExportMode !== null}
        actionMode={pendingExportMode ?? 'download'}
        deckFileName={`${(activeSet?.sourceFileName || activeSet?.name || 'Alexandria_Deck').replace(/\.[^.]+$/, '')}_Slides_Q${safeFrom}-${safeTo}.pptx`}
        templateFileName={template.fileName}
        isUploadedMaster={Boolean(template.isUploadedMaster)}
        report={validationReport}
        isGenerating={isGenerating}
        onClose={() => setPendingExportMode(null)}
        onJumpToSlide={(slideIdx) => {
          setCurrentSlide(slideIdx);
          setPendingExportMode(null);
        }}
        onFixContrastToWhite={() => {
          updateCustomStyle({
            textColorHex: '#FFFFFF',
            optionColorHex: '#FFFFFF',
          });
          onToast('Updated question & option text colour to White (#FFFFFF).');
        }}
        onConfirmExport={() => {
          const mode = pendingExportMode;
          setPendingExportMode(null);
          if (mode === 'drive') {
            void handleSaveToDrive();
          } else if (mode === 'generate') {
            void handleGenerateAndDownload(false);
          } else if (mode === 'download') {
            void handleGenerateAndDownload(true);
          }
        }}
      />
    </main>
  );
}

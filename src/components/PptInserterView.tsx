import { type KeyboardEvent, useEffect, useRef, useState } from 'react';
import type {
  ExtractedQuestion,
  OptionLayoutMode,
  PptCommandResponse,
  PptxTemplate,
  QuestionSet,
  SlideCustomStyle,
  TextBoxPlacementMode,
  ThemeMode,
} from '../types';
import {
  buildPptxBlob,
  exportToPptx,
  parseUploadedPptxTemplate,
} from '../utils/documentEngine';
import { renderScriptedText } from '../utils/mathText';
import {
  formatOptionTag,
  formatQuestionPrefix,
} from '../utils/pptxTemplateEngine';
import { parseLocalSlideCommand } from '../utils/localSlideCommandParser';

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
  ) => void;
  onToast: (message: string) => void;
}

interface CommandLogItem {
  id: string;
  prompt: string;
  summary: string;
}

interface UndoPromptSnapshot {
  placementMode: TextBoxPlacementMode;
  optionLayout: OptionLayoutMode;
  fontSizePt: number;
  autoFit: boolean;
  includePassages: boolean;
  fromNum: number;
  toNum: number;
  selectedSlideIdx: number;
  customStyle: SlideCustomStyle;
  setId?: string;
  questions?: ExtractedQuestion[];
}

const QUICK_PROMPTS = [
  {
    label: 'Right half · bold stem · yellow options',
    prompt:
      'Put questions on the right half for teaching, make the question stem bold white 18pt Arial, and make the stacked (A)-(D) options yellow (#FACC15).',
  },
  {
    label: 'Prefix Q1. · 20pt · extra line spacing',
    prompt:
      'Use Q{n}. prefix, increase font size to 20pt, and set line spacing to 135%.',
  },
  {
    label: 'Full width · 2-column options',
    prompt:
      'Switch to full width layout with 2-column options (A)-(D) and center-align the question.',
  },
  {
    label: 'Push lower below banner & download',
    prompt:
      'Keep questions on the right half but push the box slightly lower below the top banner (top 16%, height 70%), and download the PPTX now.',
  },
];



function isLightColorHex(hex?: string): boolean {
  if (!hex || !/^#[0-9A-Fa-f]{6}$/.test(hex)) return false;
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  return (0.299 * r + 0.587 * g + 0.114 * b) / 255 > 0.6;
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

  const [selectedSlideIdx, setSelectedSlideIdx] = useState(
    () => template.slides[Math.min(2, template.slides.length - 1)]?.index ?? 1,
  );
  const [targetTextBoxIndex, setTargetTextBoxIndex] = useState<
    number | undefined
  >(undefined);
  const [placementMode, setPlacementMode] =
    useState<TextBoxPlacementMode>('right-half');
  const [optionLayout, setOptionLayout] = useState<OptionLayoutMode>('stacked');
  const [customStyle, setCustomStyle] = useState<SlideCustomStyle>({});

  // Command Prompt Box state
  const [commandInput, setCommandInput] = useState('');
  const [isRunningCommand, setIsRunningCommand] = useState(false);
  const [commandError, setCommandError] = useState<string | null>(null);
  const [commandHistory, setCommandHistory] = useState<CommandLogItem[]>([]);
  const [lastUndoSnapshot, setLastUndoSnapshot] =
    useState<UndoPromptSnapshot | null>(null);

  const [fromNum, setFromNum] = useState(1);
  const [toNum, setToNum] = useState(5);
  const [fontSizePt, setFontSizePt] = useState(18);
  const [autoFit, setAutoFit] = useState(true);
  const [includePassages, setIncludePassages] = useState(false);
  const [includeAnswerKeySlide, setIncludeAnswerKeySlide] = useState(false);
  const [currentSlide, setCurrentSlide] = useState(1);
  const [isGenerating, setIsGenerating] = useState(false);
  const [isUploadingDoc, setIsUploadingDoc] = useState(false);
  const [genProgress, setGenProgress] = useState(100);
  const [genStatusLabel, setGenStatusLabel] = useState('');

  const activeSet =
    questionSets.find((s) => s.id === selectedSetId) ?? questionSets[0];

  // Sync selected slide index whenever a new template is uploaded (local or Google Drive)
  useEffect(() => {
    if (template.isUploadedMaster) {
      const preferred =
        template.slides.find((s) => (s.textBoxes?.length ?? 0) > 0) ??
        template.slides[0];
      const nextIdx = preferred?.index ?? 1;
      setSelectedSlideIdx(nextIdx);
      setTargetTextBoxIndex(preferred?.defaultTextBoxIndex);
      setPlacementMode(
        (preferred?.textBoxes?.length ?? 0) > 0 ? 'template' : 'right-half',
      );
    } else {
      const fallbackIdx =
        template.slides[Math.min(2, template.slides.length - 1)]?.index ?? 1;
      setSelectedSlideIdx(fallbackIdx);
      setTargetTextBoxIndex(undefined);
    }
  }, [template.id, template.isUploadedMaster, template.slides]);

  const selectedSlideMeta =
    template.slides.find((s) => s.index === selectedSlideIdx) ??
    template.slides[0];

  // Sync target text box when the user switches slides within an uploaded template
  useEffect(() => {
    if (!template.isUploadedMaster) return;
    const boxes = selectedSlideMeta?.textBoxes ?? [];
    setTargetTextBoxIndex(selectedSlideMeta?.defaultTextBoxIndex);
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

  const safeFrom = Math.max(1, Math.min(fromNum, availableQuestionCount));
  const safeTo = Math.max(safeFrom, Math.min(toNum, availableQuestionCount));
  const rangedQuestions = sampleList.slice(safeFrom - 1, safeTo);
  const totalSlides = Math.max(1, rangedQuestions.length);
  const clampedCurrent = Math.max(1, Math.min(currentSlide, totalSlides));
  const explanationsInRange = rangedQuestions.filter((q) =>
    Boolean(q.explanation?.trim()),
  ).length;

  const activeQuestion = rangedQuestions[clampedCurrent - 1] ?? sampleList[0];
  const displayQNumber =
    activeQuestion?.number ?? safeFrom + clampedCurrent - 1;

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
  const selectedTextBox =
    detectedBoxes.find((b) => b.shapeIndex === targetTextBoxIndex) ??
    detectedBoxes[0];

  const hasCustomStyleOverrides = Object.keys(customStyle).length > 0;

  const handleTemplateUpload = async (files: FileList | null) => {
    const file = files?.[0];
    if (!file) return;
    try {
      const parsed = await parseUploadedPptxTemplate(file);
      onUpdateTemplate(parsed);
      onToast(
        `Loaded master template: ${parsed.fileName} (${parsed.slideCount} slide${parsed.slideCount === 1 ? '' : 's'})`,
      );
    } catch {
      onToast('Could not read PPTX template. Please upload a valid .pptx file.');
    }
  };

  const handleQuestionFileUpload = async (files: FileList | null) => {
    const file = files?.[0];
    if (!file) return;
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
    overrides?: {
      slideLayoutIndex?: number;
      placementMode?: TextBoxPlacementMode;
      optionLayout?: OptionLayoutMode;
      customStyle?: SlideCustomStyle;
      fontSizePt?: number;
      autoFit?: boolean;
      includePassages?: boolean;
      questions?: ExtractedQuestion[];
      fromNum?: number;
      toNum?: number;
    },
  ) => {
    const { list: deckQuestions, rangeFrom, rangeTo } = buildDeckQuestions(
      overrides?.questions,
      overrides?.fromNum,
      overrides?.toNum,
    );
    if (deckQuestions.length === 0) {
      onToast('No questions available in selected set.');
      return;
    }

    const hasAnswerKey =
      includeAnswerKeySlide &&
      deckQuestions.some((q) => Boolean(q.explanation?.trim()));
    const outputSlideCount = deckQuestions.length + (hasAnswerKey ? 1 : 0);

    setIsGenerating(true);
    setGenProgress(5);
    setGenStatusLabel(`Preparing ${outputSlideCount} slide${outputSlideCount === 1 ? '' : 's'}...`);

    const deckName = `${activeSet.sourceFileName.replace(/\.[^.]+$/, '')}_Slides_Q${rangeFrom}-${rangeTo}.pptx`;

    try {
      const blob = await exportToPptx({
        deckName,
        templateName: template.fileName,
        template,
        slideLayoutIndex: overrides?.slideLayoutIndex ?? selectedSlideIdx,
        targetTextBoxIndex,
        placementMode: overrides?.placementMode ?? placementMode,
        optionLayout: overrides?.optionLayout ?? optionLayout,
        customStyle: overrides?.customStyle ?? customStyle,
        subjectLabel: activeSet.subject,
        questions: deckQuestions,
        fontSizePt: overrides?.fontSizePt ?? fontSizePt,
        autoFit: overrides?.autoFit ?? autoFit,
        includePassages: overrides?.includePassages ?? includePassages,
        includeAnswerKeySlide: hasAnswerKey,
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

      if (downloadImmediately) {
        onToast(
          `Downloaded ${deckName} (${outputSlideCount} slide${outputSlideCount === 1 ? '' : 's'})`,
        );
      } else {
        onToast(`Generated ${deckName} and saved to History`);
      }
      onRecordHistory(deckName, outputSlideCount, activeSet.id, blob.size);
    } catch {
      onToast('Unable to generate PPTX file. Please try again.');
    } finally {
      setGenProgress(100);
      setGenStatusLabel('');
      setIsGenerating(false);
    }
  };

  const handleSaveToDrive = async () => {
    const { list: deckQuestions, rangeFrom, rangeTo } = buildDeckQuestions();
    if (deckQuestions.length === 0) {
      onToast('No questions available in selected set.');
      return;
    }
    const hasAnswerKey =
      includeAnswerKeySlide &&
      deckQuestions.some((q) => Boolean(q.explanation?.trim()));
    const outputSlideCount = deckQuestions.length + (hasAnswerKey ? 1 : 0);
    const deckName = `${activeSet.sourceFileName.replace(/\.[^.]+$/, '')}_Slides_Q${rangeFrom}-${rangeTo}.pptx`;
    setIsGenerating(true);
    setGenProgress(5);
    setGenStatusLabel(`Preparing ${outputSlideCount} slide${outputSlideCount === 1 ? '' : 's'} for Drive...`);
    try {
      const blob = await buildPptxBlob({
        deckName,
        templateName: template.fileName,
        template,
        slideLayoutIndex: selectedSlideIdx,
        targetTextBoxIndex,
        placementMode,
        optionLayout,
        customStyle,
        subjectLabel: activeSet.subject,
        questions: deckQuestions,
        fontSizePt,
        autoFit,
        includePassages,
        includeAnswerKeySlide: hasAnswerKey,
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
      onSavePptxToDrive({
        blob,
        fileName: deckName,
        slideCount: outputSlideCount,
        setId: activeSet.id,
      });
    } catch {
      onToast('Unable to build PPTX deck for Google Drive.');
    } finally {
      setGenProgress(100);
      setGenStatusLabel('');
      setIsGenerating(false);
    }
  };

  const handleRunCommand = async (overridePrompt?: string) => {
    const promptText = (overridePrompt ?? commandInput).trim();
    if (!promptText || isRunningCommand) return;

    setIsRunningCommand(true);
    setCommandError(null);

    try {
      const res = await fetch('/api/ppt-command', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          prompt: promptText,
          currentSettings: {
            templateFileName: template.fileName,
            isUploadedMaster: Boolean(template.isUploadedMaster),
            selectedSlideIdx,
            slideCount: template.slideCount,
            placementMode,
            optionLayout,
            fontSizePt,
            autoFit,
            includePassages,
            fromNum: safeFrom,
            toNum: safeTo,
            totalQuestions: activeSet?.totalCount ?? sampleList.length,
            customStyle,
          },
          questions: sampleList,
        }),
      });

      const contentType = res.headers.get('content-type') ?? '';
      let data: PptCommandResponse & { error?: string };

      if (
        (res.status === 404 || res.status === 405) &&
        !contentType.includes('application/json')
      ) {
        // Static host (e.g. GitHub Pages) has no Node backend — apply layout & styling commands locally
        data = parseLocalSlideCommand(promptText);
      } else {
        if (!contentType.includes('application/json')) {
          data = parseLocalSlideCommand(promptText);
        } else {
          data = (await res.json()) as PptCommandResponse & { error?: string };
          if (!res.ok) {
            throw new Error(data.error || 'Could not run prompt command.');
          }
        }
      }

      // Save snapshot for single-click Undo before applying prompt mutations
      const snapshotBefore: UndoPromptSnapshot = {
        placementMode,
        optionLayout,
        fontSizePt,
        autoFit,
        includePassages,
        fromNum: safeFrom,
        toNum: safeTo,
        selectedSlideIdx,
        customStyle: { ...customStyle },
        setId: activeSet?.id,
        questions: data.modifyQuestions ? sampleList.map((q) => ({ ...q })) : undefined,
      };
      setLastUndoSnapshot(snapshotBefore);

      let nextPlacement = placementMode;
      let nextOptionLayout = optionLayout;
      let nextFontSize = fontSizePt;
      let nextAutoFit = autoFit;
      let nextPassages = includePassages;
      let nextFrom = safeFrom;
      let nextTo = safeTo;
      let nextSlideIdx = selectedSlideIdx;
      let nextCustomStyle: SlideCustomStyle = { ...customStyle };

      const patch = data.settingsPatch;
      if (patch) {
        if (patch.placementMode) {
          nextPlacement = patch.placementMode;
          setPlacementMode(patch.placementMode);
          // Clear previous customBox if user explicitly picked a named preset without new customBox
          if (!patch.customStyle?.customBox) {
            delete nextCustomStyle.customBox;
          }
        }
        if (patch.optionLayout) {
          nextOptionLayout = patch.optionLayout;
          setOptionLayout(patch.optionLayout);
        }
        if (typeof patch.fontSizePt === 'number' && !Number.isNaN(patch.fontSizePt)) {
          const clampedPt = Math.max(10, Math.min(36, Math.round(patch.fontSizePt)));
          nextFontSize = clampedPt;
          setFontSizePt(clampedPt);
        }
        if (typeof patch.autoFit === 'boolean') {
          nextAutoFit = patch.autoFit;
          setAutoFit(patch.autoFit);
        }
        if (typeof patch.includePassages === 'boolean') {
          nextPassages = patch.includePassages;
          setIncludePassages(patch.includePassages);
        }
        if (typeof patch.fromNum === 'number') {
          nextFrom = Math.max(1, Math.round(patch.fromNum));
          setFromNum(nextFrom);
        }
        if (typeof patch.toNum === 'number') {
          nextTo = Math.max(nextFrom, Math.round(patch.toNum));
          setToNum(nextTo);
        }
        if (
          typeof patch.selectedSlideIdx === 'number' &&
          patch.selectedSlideIdx >= 1 &&
          patch.selectedSlideIdx <= template.slides.length
        ) {
          nextSlideIdx = patch.selectedSlideIdx;
          setSelectedSlideIdx(nextSlideIdx);
        }
        if (patch.customStyle) {
          nextCustomStyle = {
            ...nextCustomStyle,
            ...patch.customStyle,
          };
        }
        setCustomStyle(nextCustomStyle);
      }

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
        onUpdateSetQuestions(activeSet.id, nextQuestions);
        nextFrom = 1;
        nextTo = nextQuestions.length;
        setFromNum(1);
        setToNum(nextQuestions.length);
        setCurrentSlide(1);
      }

      const summary = data.summary || 'Applied your slide instruction.';
      setCommandHistory((prev) => [
        { id: `cmd-${Date.now()}`, prompt: promptText, summary },
        ...prev.slice(0, 4),
      ]);
      setCommandInput('');
      onToast(summary);

      if (data.autoDownload) {
        await handleGenerateAndDownload(true, {
          slideLayoutIndex: nextSlideIdx,
          placementMode: nextPlacement,
          optionLayout: nextOptionLayout,
          customStyle: nextCustomStyle,
          fontSizePt: nextFontSize,
          autoFit: nextAutoFit,
          includePassages: nextPassages,
          questions: nextQuestions,
          fromNum: nextFrom,
          toNum: nextTo,
        });
      }
    } catch (err) {
      const msg =
        err instanceof Error
          ? err.message
          : 'Could not run your prompt command.';
      setCommandError(msg);
    } finally {
      setIsRunningCommand(false);
    }
  };

  const handleUndoLastPrompt = () => {
    if (!lastUndoSnapshot) return;
    setPlacementMode(lastUndoSnapshot.placementMode);
    setOptionLayout(lastUndoSnapshot.optionLayout);
    setFontSizePt(lastUndoSnapshot.fontSizePt);
    setAutoFit(lastUndoSnapshot.autoFit);
    setIncludePassages(lastUndoSnapshot.includePassages);
    setFromNum(lastUndoSnapshot.fromNum);
    setToNum(lastUndoSnapshot.toNum);
    setSelectedSlideIdx(lastUndoSnapshot.selectedSlideIdx);
    setCustomStyle(lastUndoSnapshot.customStyle);
    if (lastUndoSnapshot.setId && lastUndoSnapshot.questions) {
      onUpdateSetQuestions(lastUndoSnapshot.setId, lastUndoSnapshot.questions);
    }
    setLastUndoSnapshot(null);
    setCommandError(null);
    onToast('Reverted last Command Prompt change');
  };

  const handleCommandKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      void handleRunCommand();
    }
  };

  // Compute exact percentage box for the faithful 16:9 template preview
  const computePreviewBox = () => {
    if (customStyle.customBox) {
      return {
        xPct: Math.max(0, Math.min(90, customStyle.customBox.xPct)),
        yPct: Math.max(0, Math.min(90, customStyle.customBox.yPct)),
        wPct: Math.max(10, Math.min(100, customStyle.customBox.wPct)),
        hPct: Math.max(10, Math.min(100, customStyle.customBox.hPct)),
      };
    }
    if (placementMode === 'template' && selectedTextBox) {
      return {
        xPct: selectedTextBox.xPct,
        yPct: selectedTextBox.yPct,
        wPct: selectedTextBox.wPct,
        hPct: selectedTextBox.hPct,
      };
    }
    if (placementMode === 'left-half') {
      return { xPct: 4, yPct: 11, wPct: 45, hPct: 76 };
    }
    if (placementMode === 'full-width') {
      return { xPct: 6, yPct: 12, wPct: 88, hPct: 74 };
    }
    return { xPct: 50, yPct: 11, wPct: 47, hPct: 76 };
  };

  const previewBox = computePreviewBox();
  const isFaithfulBoardPreview =
    Boolean(template.isUploadedMaster) ||
    placementMode === 'right-half' ||
    placementMode === 'left-half' ||
    optionLayout === 'stacked' ||
    hasCustomStyleOverrides;

  const slideBgHex = template.isUploadedMaster
    ? selectedSlideMeta?.bgColorHex ?? '#000000'
    : placementMode === 'right-half' || placementMode === 'left-half'
      ? '#000000'
      : theme === 'dark'
        ? '#10131F'
        : '#FFFFFF';

  const defaultBoardTextColor =
    template.isUploadedMaster && selectedTextBox?.colorHex
      ? selectedTextBox.colorHex
      : isLightColorHex(slideBgHex)
        ? '#1B1C1D'
        : '#FFFFFF';

  const stemTextColor = customStyle.textColorHex || defaultBoardTextColor;
  const optionTextColor =
    customStyle.optionColorHex || customStyle.textColorHex || defaultBoardTextColor;

  const boardFontFamily = customStyle.fontFamily
    ? `"${customStyle.fontFamily}", Arial, sans-serif`
    : template.isUploadedMaster && selectedTextBox?.fontFamily
      ? `"${selectedTextBox.fontFamily}", Arial, sans-serif`
      : 'Arial, "DM Sans", sans-serif';

  const boardAlign = customStyle.align ?? selectedTextBox?.align ?? 'left';
  const boardLineHeight = customStyle.lineSpacingPct
    ? Math.max(0.95, Math.min(2.2, customStyle.lineSpacingPct / 100))
    : 1.32;

  const previewFontPx = Math.max(
    10,
    Math.round((autoFit ? Math.min(fontSizePt, 24) : fontSizePt) * 0.78),
  );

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

  const letters = ['A', 'B', 'C', 'D'] as const;

  return (
    <main className="flex-1 w-full max-w-7xl mx-auto px-4 sm:px-6 md:px-8 py-5 sm:py-8">
      {/* Page Header */}
      <div className="mb-6 sm:mb-8 flex flex-col sm:flex-row sm:items-end justify-between gap-3 sm:gap-4">
        <div className="min-w-0">
          <p className="text-xs font-label uppercase tracking-wider text-tertiary font-semibold mb-1.5">
            Slide Automation Studio
          </p>
          <h1 className="text-2xl sm:text-3xl font-headline font-bold text-on-surface tracking-tight">
            PPT Inserter
          </h1>
        </div>
        <p className="text-sm text-on-surface-variant max-w-md leading-relaxed">
          Upload your master PowerPoint template and Word question file, then
          use the Command Prompt Box or visual controls to shape every slide.
        </p>
      </div>

      {/* Responsive Bento Layout: 1-col mobile, 2-col controls on tablet, 5+7 split on desktop */}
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
                {template.isUploadedMaster ? 'Master XML Cloned' : 'Built-in Demo'}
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
                    {template.slideCount} slide{template.slideCount === 1 ? '' : 's'} ·{' '}
                    {template.aspect}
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
                Direct OOXML cloning enabled — original background, top/bottom
                banners, logos, and watermarks are preserved untouched on every
                generated slide.
              </p>
            )}
          </section>

          {/* 2) Select Template Slide Thumbnail Grid */}
          <section className="bg-surface-container-lowest rounded-xl p-4 sm:p-6 border border-outline-variant/15 min-w-0">
            <div className="flex items-center justify-between mb-1.5 gap-2">
              <h2 className="text-sm font-label font-semibold text-on-surface">
                Select Template Slide
              </h2>
              <span className="text-xs font-label text-primary font-medium tabular-nums shrink-0">
                Slide {selectedSlideIdx} Selected
              </span>
            </div>
            <p className="text-xs text-on-surface-variant mb-4 leading-relaxed">
              {template.isUploadedMaster
                ? 'Choose which slide from your .pptx to clone for every question'
                : 'Upload your .pptx above to clone your own banners & watermarks'}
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

            {template.isUploadedMaster &&
              detectedBoxes.length > 0 &&
              placementMode === 'template' && (
                <div className="mt-4 pt-4 border-t border-outline-variant/15">
                  <label
                    className="block text-xs font-label text-on-surface-variant mb-1.5"
                    htmlFor="target-textbox"
                  >
                    Target Text Box on Slide {selectedSlideIdx}
                  </label>
                  <select
                    id="target-textbox"
                    value={targetTextBoxIndex ?? detectedBoxes[0].shapeIndex}
                    onChange={(e) =>
                      setTargetTextBoxIndex(Number(e.target.value))
                    }
                    className="w-full min-h-[42px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-xs text-on-surface px-3 py-2 focus:border-primary focus:ring-0"
                  >
                    {detectedBoxes.map((box) => (
                      <option key={box.id} value={box.shapeIndex}>
                        {box.name}
                        {box.sampleText
                          ? ` — "${box.sampleText.slice(0, 38)}"`
                          : ''}
                      </option>
                    ))}
                  </select>
                </div>
              )}
          </section>

          {/* 3) Question Source, Placement & Fitting Panel */}
          <section className="md:col-span-2 lg:col-span-1 bg-surface-container-lowest rounded-xl p-4 sm:p-6 border border-outline-variant/15 space-y-5 min-w-0">
            <h2 className="text-sm font-label font-semibold text-on-surface">
              Questions, Placement &amp; Fitting
            </h2>

            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-1 gap-5">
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
                  className="w-full min-h-[44px] rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-sm text-on-surface px-3.5 py-2.5 focus:border-primary focus:ring-0"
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
                          className={`flex-1 min-h-[40px] px-2.5 py-2 rounded-md text-xs font-label font-medium transition-colors cursor-pointer whitespace-nowrap ${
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
                    className={`min-h-[40px] px-3 py-2 rounded-md text-xs font-label font-medium transition-colors cursor-pointer whitespace-nowrap ${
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
                    className={`min-h-[40px] px-3 py-2 rounded-md text-xs font-label font-medium transition-colors cursor-pointer whitespace-nowrap ${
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
                    {availableQuestionCount} question{availableQuestionCount === 1 ? '' : 's'} available
                  </span>
                </div>
                <div className="grid grid-cols-2 gap-3">
                  <div className="flex items-center bg-surface-container-low rounded-lg px-3 min-h-[44px]">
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
                            Math.min(availableQuestionCount, Number(e.target.value) || 1),
                          ),
                        )
                      }
                      className="w-full bg-transparent border-0 p-0 text-sm font-medium text-on-surface focus:ring-0 tabular-nums"
                    />
                  </div>
                  <div className="flex items-center bg-surface-container-low rounded-lg px-3 min-h-[44px]">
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
                            Math.min(availableQuestionCount, Number(e.target.value) || 1),
                          ),
                        )
                      }
                      className="w-full bg-transparent border-0 p-0 text-sm font-medium text-on-surface focus:ring-0 tabular-nums"
                    />
                  </div>
                </div>
              </div>

              {/* Font Size Adjustment Slider */}
              <div className="min-w-0">
                <div className="flex items-center justify-between mb-2">
                  <label
                    className="text-xs font-label text-on-surface-variant"
                    htmlFor="font-size-slider"
                  >
                    Font Size Adjustment
                  </label>
                  <span className="text-xs font-label font-semibold text-primary tabular-nums">
                    {fontSizePt}pt
                  </span>
                </div>
                <input
                  id="font-size-slider"
                  type="range"
                  min={12}
                  max={32}
                  value={fontSizePt}
                  onChange={(e) => setFontSizePt(Number(e.target.value))}
                  className="w-full h-2 bg-surface-container-high rounded-full appearance-none cursor-pointer"
                />
              </div>

              {/* Toggles */}
              <div className="space-y-2 pt-1 min-w-0">
                <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                  <span className="text-sm text-on-surface">
                    Auto-fit text without clipping
                  </span>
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

                <label className="flex items-center justify-between cursor-pointer min-h-[44px] gap-3">
                  <div className="min-w-0">
                    <span className="text-sm text-on-surface block">
                      Append Answer Key Slide
                    </span>
                    <span className="text-[11px] font-label text-on-surface-variant block">
                      {explanationsInRange > 0
                        ? `${explanationsInRange} explanation${explanationsInRange === 1 ? '' : 's'} found in range`
                        : 'Adds summary slide when explanations exist'}
                    </span>
                  </div>
                  <input
                    type="checkbox"
                    checked={includeAnswerKeySlide}
                    onChange={(e) => setIncludeAnswerKeySlide(e.target.checked)}
                    className="sr-only peer"
                  />
                  <div className="w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary relative transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                </label>
              </div>
            </div>
          </section>

          {/* 4) Primary Generate PowerPoint Button & Progress */}
          <section className="md:col-span-2 lg:col-span-1 bg-surface-container-lowest rounded-xl p-4 sm:p-6 border border-outline-variant/15 min-w-0">
            <button
              type="button"
              onClick={() => void handleGenerateAndDownload(false)}
              disabled={isGenerating}
              className="w-full min-h-[48px] py-3.5 px-5 rounded-xl bg-gradient-to-r from-primary to-primary-container text-on-primary font-label font-semibold text-sm flex items-center justify-center gap-2 shadow-sm hover:opacity-95 transition-all active:scale-[0.99] cursor-pointer disabled:opacity-60"
            >
              <span className="material-symbols-outlined text-[20px]">
                auto_awesome
              </span>
              <span>
                {isGenerating
                  ? 'Building PowerPoint (.pptx)...'
                  : 'Generate PowerPoint (.pptx)'}
              </span>
            </button>

            <div className="mt-4">
              <div className="flex items-center justify-between gap-2 text-xs font-label mb-1.5 tabular-nums">
                <span className="text-on-surface-variant min-w-0 truncate">
                  {isGenerating
                    ? genStatusLabel || `Building ${totalSlides} slides...`
                    : `Template ready · ${totalSlides} question slide${totalSlides === 1 ? '' : 's'}${includeAnswerKeySlide && explanationsInRange > 0 ? ' + 1 answer key' : ''}`}
                </span>
                <span className="text-primary font-semibold shrink-0">{genProgress}%</span>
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

        {/* Right Column: Command Prompt Box + Widescreen 16:9 Slide Preview (7 cols) */}
        <div className="lg:col-span-7 min-w-0 flex flex-col gap-5 sm:gap-6 lg:sticky lg:top-24">
          {/* Command Prompt Box */}
          <section className="bg-surface-container-lowest rounded-2xl p-4 sm:p-6 border border-outline-variant/20 shadow-xs min-w-0">
            <div className="flex flex-wrap items-start justify-between gap-3 mb-3">
              <div className="flex items-start gap-2.5 min-w-0">
                <span className="w-8 h-8 rounded-lg bg-primary-fixed text-on-primary-fixed flex items-center justify-center shrink-0">
                  <span className="material-symbols-outlined text-[18px]">
                    terminal
                  </span>
                </span>
                <div className="min-w-0">
                  <h2 className="text-sm font-label font-semibold text-on-surface leading-tight">
                    Command Prompt Box
                  </h2>
                  <p className="text-xs font-label text-on-surface-variant mt-0.5 leading-snug">
                    Type how you want your slides formatted, positioned, styled,
                    or edited
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-3 shrink-0">
                {lastUndoSnapshot && (
                  <button
                    type="button"
                    onClick={handleUndoLastPrompt}
                    className="inline-flex items-center gap-1 min-h-[36px] px-2 rounded-md text-xs font-label font-medium text-primary hover:bg-surface-container-low cursor-pointer whitespace-nowrap"
                  >
                    <span className="material-symbols-outlined text-[15px]">
                      undo
                    </span>
                    <span>Undo</span>
                  </button>
                )}
                {hasCustomStyleOverrides && (
                  <button
                    type="button"
                    onClick={() => {
                      setCustomStyle({});
                      setCommandError(null);
                      onToast('Reset prompt styling overrides');
                    }}
                    className="min-h-[36px] px-2 rounded-md text-xs font-label font-medium text-on-surface-variant hover:text-primary hover:bg-surface-container-low transition-colors cursor-pointer whitespace-nowrap"
                  >
                    Reset Styles
                  </button>
                )}
              </div>
            </div>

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
                  placeholder='e.g. "Insert questions on the right half in 20pt bold white Arial, yellow (A)-(D) options, prefix with Q1., or translate to Hindi..."'
                  className="w-full resize-none bg-transparent border-0 p-0 text-sm text-on-surface placeholder:text-on-surface-variant/60 focus:ring-0 focus:outline-none leading-relaxed"
                />
              </div>

              <div className="mt-3 pt-2.5 border-t border-outline-variant/15 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
                <span className="text-[11px] font-label text-on-surface-variant">
                  Press <kbd className="font-mono px-1 py-0.5 rounded bg-surface-container-high text-on-surface">Enter</kbd> to apply directly to live slide &amp; PPTX export
                </span>
                <button
                  type="button"
                  disabled={isRunningCommand || !commandInput.trim()}
                  onClick={() => void handleRunCommand()}
                  className="w-full sm:w-auto min-h-[42px] inline-flex items-center justify-center gap-1.5 px-4 py-2 rounded-lg bg-primary text-on-primary text-xs font-label font-semibold hover:opacity-95 transition-opacity active:scale-[0.98] disabled:opacity-50 cursor-pointer whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[16px]">
                    {isRunningCommand ? 'progress_activity' : 'send'}
                  </span>
                  <span>
                    {isRunningCommand ? 'Applying Prompt...' : 'Run Prompt'}
                  </span>
                </button>
              </div>
            </div>

            {/* Quick Prompt Presets */}
            <div className="mt-3 flex flex-wrap gap-1.5">
              {QUICK_PROMPTS.map((item) => (
                <button
                  key={item.label}
                  type="button"
                  disabled={isRunningCommand}
                  onClick={() => {
                    setCommandInput(item.prompt);
                    void handleRunCommand(item.prompt);
                  }}
                  className="min-h-[36px] px-3 py-1.5 rounded-md bg-surface-container-low hover:bg-surface-container-high text-xs font-label text-on-surface-variant hover:text-on-surface transition-colors cursor-pointer disabled:opacity-50 text-left whitespace-normal sm:whitespace-nowrap"
                >
                  {item.label}
                </button>
              ))}
            </div>

            {/* Error Banner */}
            {commandError && (
              <div className="mt-3 px-3.5 py-2.5 rounded-lg bg-error-container text-on-error-container text-xs font-label flex items-start gap-2">
                <span className="material-symbols-outlined text-[16px] shrink-0 mt-0.5">
                  error
                </span>
                <span className="min-w-0 break-words">{commandError}</span>
              </div>
            )}

            {/* Applied Prompt History Log */}
            {commandHistory.length > 0 && (
              <div className="mt-3 pt-3 border-t border-outline-variant/15 space-y-2 max-h-28 overflow-y-auto">
                {commandHistory.map((item) => (
                  <div
                    key={item.id}
                    className="flex items-start gap-2 text-xs leading-snug"
                  >
                    <span className="material-symbols-outlined text-[15px] text-primary shrink-0 mt-0.5">
                      check_circle
                    </span>
                    <div className="min-w-0">
                      <span className="font-label font-medium text-on-surface break-words">
                        {item.summary}
                      </span>
                      <span className="block text-[11px] text-on-surface-variant truncate">
                        &ldquo;{item.prompt}&rdquo;
                      </span>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </section>

          {/* 16:9 Live Template Preview Card */}
          <div className="bg-surface-container-low rounded-2xl p-4 sm:p-6 lg:p-8 border border-outline-variant/15 min-w-0">
            {/* Preview Header */}
            <div className="flex flex-wrap items-center justify-between mb-4 sm:mb-5 gap-2">
              <div className="flex items-center gap-2 flex-wrap min-w-0">
                <span className="text-xs font-label uppercase tracking-wider text-on-surface-variant font-semibold">
                  Live Template Preview
                </span>
                <span className="text-xs font-label text-primary font-medium tabular-nums">
                  Slide {selectedSlideIdx} ·{' '}
                  {customStyle.customBox
                    ? 'Custom Prompt Box'
                    : placementMode === 'template'
                      ? 'Original Box'
                      : placementMode === 'right-half'
                        ? 'Right Half Board'
                        : placementMode === 'left-half'
                          ? 'Left Half Board'
                          : 'Full Width'}
                </span>
              </div>
              <span className="text-xs font-label text-on-surface-variant whitespace-nowrap">
                {template.aspect}
              </span>
            </div>

            {/* 16:9 Slide Canvas */}
            {isFaithfulBoardPreview ? (
              <div
                className="aspect-video w-full rounded-xl shadow-[0_12px_40px_rgba(0,0,0,0.22)] overflow-hidden relative border border-outline-variant/20 group"
                style={{ backgroundColor: slideBgHex }}
              >
                {/* Rendered images from the uploaded PPTX template */}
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

                {/* Subtle empty-board hint when user hasn't uploaded their own .pptx yet */}
                {!template.isUploadedMaster &&
                  placementMode === 'right-half' &&
                  !customStyle.customBox && (
                    <div className="absolute left-[5%] top-[14%] w-[40%] h-[72%] flex flex-col items-center justify-center text-center pointer-events-none select-none opacity-35 border border-dashed border-white/25 rounded-lg px-2 sm:px-4">
                      <span className="material-symbols-outlined text-[18px] sm:text-[24px] text-white/70 mb-1 sm:mb-1.5">
                        draw
                      </span>
                      <p className="text-[9px] sm:text-[11px] font-label text-white/80 leading-snug">
                        Left half clear for notes
                      </p>
                      <p className="hidden sm:block text-[10px] font-label text-white/60 mt-1">
                        Upload your .pptx template to preview your banners &amp;
                        watermark here
                      </p>
                    </div>
                  )}

                {/* Exact injected Question + Options bounding box */}
                <div
                  className="absolute z-10 overflow-hidden px-1.5 py-1 transition-all group-hover:outline group-hover:outline-1 group-hover:outline-dashed group-hover:outline-primary/60"
                  style={{
                    left: `${previewBox.xPct}%`,
                    top: `${previewBox.yPct}%`,
                    width: `${previewBox.wPct}%`,
                    height: `${previewBox.hPct}%`,
                    fontFamily: boardFontFamily,
                    textAlign: boardAlign,
                    fontSize: `clamp(8px, 2.35vw, ${previewFontPx}px)`,
                    lineHeight: boardLineHeight,
                  }}
                >
                  {includePassages && activeQuestion?.passageText && (
                    <p
                      className="mb-1.5 opacity-80 text-[0.82em]"
                      style={{ color: stemTextColor }}
                    >
                      {activeQuestion.passageTitle ?? 'Passage'}:{' '}
                      {renderScriptedText(activeQuestion.passageText)}
                    </p>
                  )}

                  <p
                    className={`tracking-[-0.01em] break-words ${
                      customStyle.boldStem ? 'font-bold' : 'font-normal'
                    }`}
                    style={{ color: stemTextColor }}
                  >
                    {formatQuestionPrefix(
                      displayQNumber,
                      customStyle.questionPrefix,
                    )}
                    {renderScriptedText(
                      activeQuestion?.stem ??
                        'Upload a Word (.docx) file or pick a question set to preview.',
                    )}
                  </p>

                  {optionLayout === 'stacked' ? (
                    <div
                      className={`mt-1 space-y-0.5 ${
                        customStyle.boldOptions ? 'font-bold' : 'font-normal'
                      }`}
                      style={{ color: optionTextColor }}
                    >
                      {(
                        activeQuestion?.options ?? [
                          'Option A',
                          'Option B',
                          'Option C',
                          'Option D',
                        ]
                      ).map((opt, idx) => (
                        <p key={letters[idx]} className="break-words">
                          {formatOptionTag(idx, customStyle.optionStyle)}{' '}
                          {renderScriptedText(opt || '')}
                        </p>
                      ))}
                    </div>
                  ) : (
                    <div
                      className={`mt-2 grid grid-cols-2 gap-x-3 sm:gap-x-4 gap-y-1 ${
                        customStyle.boldOptions ? 'font-bold' : 'font-normal'
                      }`}
                      style={{ color: optionTextColor }}
                    >
                      {(
                        activeQuestion?.options ?? [
                          'Option A',
                          'Option B',
                          'Option C',
                          'Option D',
                        ]
                      ).map((opt, idx) => (
                        <p key={letters[idx]} className="break-words">
                          {formatOptionTag(idx, customStyle.optionStyle)}{' '}
                          {renderScriptedText(opt || '')}
                        </p>
                      ))}
                    </div>
                  )}
                </div>
              </div>
            ) : (
              /* Classic Alexandria Editorial 2-Column Card Preview */
              <div className="min-h-[260px] sm:aspect-video w-full rounded-xl bg-surface-container-lowest shadow-[0_12px_40px_rgba(0,0,0,0.12)] overflow-hidden flex flex-col justify-between p-4 sm:p-8 lg:p-10 relative border border-outline-variant/15">
                <div className="absolute top-0 left-0 right-0 h-1.5 bg-gradient-to-r from-primary to-primary-container" />

                <div className="flex items-center justify-between pb-3 gap-2">
                  <span className="text-xs font-label uppercase tracking-widest text-primary font-semibold truncate">
                    {activeSet?.subject ?? 'SSC CGL · Probability'}
                  </span>
                  <span className="text-xs font-label px-2.5 py-1 rounded bg-surface-container-low text-on-surface-variant font-medium tabular-nums shrink-0">
                    Question {clampedCurrent} of {totalSlides}
                  </span>
                </div>

                {includePassages && activeQuestion?.passageText && (
                  <div className="mb-3 px-3.5 py-2.5 rounded-lg bg-surface-container-low text-xs text-on-surface-variant leading-relaxed break-words">
                    <span className="font-label font-semibold text-primary mr-1.5">
                      {activeQuestion.passageTitle ?? 'Passage'}:
                    </span>
                    <span>{renderScriptedText(activeQuestion.passageText)}</span>
                  </div>
                )}

                <div className="my-auto py-1">
                  <h3
                    className="font-headline text-on-surface leading-relaxed font-semibold mb-4 sm:mb-5 break-words"
                    style={{
                      fontSize: `clamp(14px, 3.6vw, ${autoFit ? Math.min(fontSizePt, 20) : fontSizePt}px)`,
                    }}
                  >
                    {displayQNumber}.{' '}
                    {renderScriptedText(
                      activeQuestion?.stem ??
                        'Select or extract a question set to preview slide layout.',
                    )}
                  </h3>

                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 sm:gap-3 text-sm text-on-surface">
                    {(
                      activeQuestion?.options ?? [
                        'Option A',
                        'Option B',
                        'Option C',
                        'Option D',
                      ]
                    ).map((opt, idx) => (
                      <div
                        key={letters[idx]}
                        className="flex items-center gap-3 p-2.5 sm:p-3 rounded-lg bg-surface-container-low min-w-0"
                      >
                        <span className="w-6 h-6 rounded-full bg-primary-fixed text-on-primary-fixed font-label font-semibold text-xs flex items-center justify-center shrink-0">
                          {letters[idx]}
                        </span>
                        <span className="min-w-0 break-words sm:truncate">
                          {renderScriptedText(opt || '[Missing Option]')}
                        </span>
                      </div>
                    ))}
                  </div>
                </div>

                <div className="flex items-center justify-between pt-3 text-[11px] font-label text-on-surface-variant gap-2">
                  <span className="truncate">{template.fileName}</span>
                  <span className="shrink-0">Alexandria Editorial Suite</span>
                </div>
              </div>
            )}

            {/* Slide Navigation & Download Bar */}
            <div className="mt-5 sm:mt-6 flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-3 sm:gap-4">
              <div className="flex items-center justify-between sm:justify-start gap-3 bg-surface-container-lowest px-2.5 py-1.5 rounded-xl border border-outline-variant/15 tabular-nums">
                <button
                  type="button"
                  onClick={() => setCurrentSlide((c) => Math.max(1, c - 1))}
                  disabled={clampedCurrent <= 1}
                  className="w-10 h-10 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-low hover:text-primary transition-colors disabled:opacity-40 cursor-pointer"
                  aria-label="Previous slide"
                >
                  <span className="material-symbols-outlined text-[20px]">
                    chevron_left
                  </span>
                </button>
                <span className="text-sm font-label font-medium text-on-surface min-w-[96px] text-center">
                  Slide {clampedCurrent} of {totalSlides}
                </span>
                <button
                  type="button"
                  onClick={() =>
                    setCurrentSlide((c) => Math.min(totalSlides, c + 1))
                  }
                  disabled={clampedCurrent >= totalSlides}
                  className="w-10 h-10 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-low hover:text-primary transition-colors disabled:opacity-40 cursor-pointer"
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
                  onClick={() => void handleSaveToDrive()}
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
                  onClick={() => void handleGenerateAndDownload(true)}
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
    </main>
  );
}

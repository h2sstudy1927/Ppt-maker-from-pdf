import { useEffect, useRef, useState } from 'react';
import type { PptxTemplate, QuestionSet, ThemeMode } from '../types';
import {
  exportToPptx,
  parseUploadedPptxTemplate,
} from '../utils/documentEngine';

interface PptInserterViewProps {
  template: PptxTemplate;
  onUpdateTemplate: (tpl: PptxTemplate) => void;
  questionSets: QuestionSet[];
  selectedSetId: string;
  onSelectSetId: (id: string) => void;
  theme: ThemeMode;
  onRecordHistory: (deckName: string, slideCount: number, setId: string) => void;
  onToast: (message: string) => void;
}

export function PptInserterView({
  template,
  onUpdateTemplate,
  questionSets,
  selectedSetId,
  onSelectSetId,
  theme,
  onRecordHistory,
  onToast,
}: PptInserterViewProps) {
  const tplInputRef = useRef<HTMLInputElement>(null);
  const [selectedSlideIdx, setSelectedSlideIdx] = useState(3);
  const [fromNum, setFromNum] = useState(1);
  const [toNum, setToNum] = useState(25);
  const [fontSizePt, setFontSizePt] = useState(18);
  const [autoFit, setAutoFit] = useState(true);
  const [includePassages, setIncludePassages] = useState(false);
  const [currentSlide, setCurrentSlide] = useState(1);
  const [isGenerating, setIsGenerating] = useState(false);
  const [genProgress, setGenProgress] = useState(100);

  const activeSet =
    questionSets.find((s) => s.id === selectedSetId) ?? questionSets[0];

  useEffect(() => {
    setFromNum(1);
    setToNum(Math.max(1, activeSet?.totalCount ?? 25));
    setCurrentSlide(1);
  }, [activeSet?.id, activeSet?.totalCount]);

  const safeFrom = Math.max(1, Math.min(fromNum, activeSet?.totalCount ?? 25));
  const safeTo = Math.max(
    safeFrom,
    Math.min(toNum, activeSet?.totalCount ?? 25),
  );
  const totalSlides = Math.max(1, safeTo - safeFrom + 1);
  const clampedCurrent = Math.max(1, Math.min(currentSlide, totalSlides));

  const sampleList = activeSet?.questions ?? [];
  const activeQuestion =
    sampleList[(clampedCurrent - 1) % Math.max(1, sampleList.length)];
  const displayQNumber = safeFrom + clampedCurrent - 1;

  const handleTemplateUpload = async (files: FileList | null) => {
    const file = files?.[0];
    if (!file) return;
    const parsed = await parseUploadedPptxTemplate(file);
    onUpdateTemplate(parsed);
    setSelectedSlideIdx(parsed.slides[Math.min(2, parsed.slides.length - 1)]?.index ?? 1);
    onToast(`Loaded master template: ${parsed.fileName} (${parsed.slideCount} slides)`);
  };

  const buildDeckQuestions = () => {
    const list = [];
    for (let i = 0; i < totalSlides; i++) {
      const base = sampleList[i % Math.max(1, sampleList.length)];
      if (!base) break;
      list.push({
        ...base,
        number: safeFrom + i,
      });
    }
    return list;
  };

  const handleGenerateAndDownload = async (downloadImmediately: boolean) => {
    const deckQuestions = buildDeckQuestions();
    if (deckQuestions.length === 0) {
      onToast('No questions available in selected set.');
      return;
    }

    setIsGenerating(true);
    setGenProgress(24);
    const step1 = setTimeout(() => setGenProgress(68), 220);
    const step2 = setTimeout(() => setGenProgress(100), 480);

    const deckName = `${activeSet.sourceFileName.replace(/\.[^.]+$/, '')}_Slides_Q${safeFrom}-${safeTo}.pptx`;

    try {
      await exportToPptx({
        deckName,
        templateName: template.fileName,
        slideLayoutIndex: selectedSlideIdx,
        subjectLabel: activeSet.subject,
        questions: deckQuestions,
        fontSizePt,
        autoFit,
        includePassages,
        darkTheme: theme === 'dark',
      });

      if (downloadImmediately) {
        onToast(`Downloaded ${deckName} (${deckQuestions.length} slides)`);
      } else {
        onToast(`Generated ${deckName} and saved to History`);
      }
      onRecordHistory(deckName, deckQuestions.length, activeSet.id);
    } catch {
      onToast('Unable to generate PPTX file. Please try again.');
    } finally {
      clearTimeout(step1);
      clearTimeout(step2);
      setGenProgress(100);
      setIsGenerating(false);
    }
  };

  const letters = ['A', 'B', 'C', 'D'] as const;

  return (
    <main className="flex-1 w-full max-w-7xl mx-auto px-6 md:px-8 py-8">
      {/* Page Header */}
      <div className="mb-8 flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div>
          <p className="text-xs font-label uppercase tracking-wider text-tertiary font-semibold mb-1.5">
            Slide Automation Studio
          </p>
          <h1 className="text-3xl font-headline font-bold text-on-surface tracking-tight">
            PPT Inserter
          </h1>
        </div>
        <p className="text-sm text-on-surface-variant max-w-md">
          Populate curated question sets directly into your master presentation
          template while preserving typography, layouts, and visual hierarchy.
        </p>
      </div>

      {/* Two-Column Bento Layout */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-8 items-start">
        {/* Left Column: Controls (5 cols) */}
        <div className="lg:col-span-5 flex flex-col gap-6">
          {/* 1) Demo PPTX Template Upload Card */}
          <section className="bg-surface-container-lowest rounded-xl p-6 border border-outline-variant/15">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-sm font-label font-semibold text-on-surface">
                Demo PPTX Template
              </h2>
              <span className="text-xs font-label px-2.5 py-0.5 rounded-md bg-primary-fixed text-on-primary-fixed font-medium">
                Loaded
              </span>
            </div>
            <div className="bg-surface-container-low rounded-lg p-4 flex items-center justify-between gap-4">
              <div className="flex items-center gap-3.5 min-w-0">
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
                    {template.slideCount} slides · {template.aspect}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => tplInputRef.current?.click()}
                className="shrink-0 px-3.5 py-2 rounded-lg bg-surface-container-high text-primary text-xs font-label font-semibold hover:bg-surface-variant transition-colors active:scale-[0.98] cursor-pointer whitespace-nowrap"
              >
                Change File
              </button>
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
          </section>

          {/* 2) Select Template Slide Thumbnail Grid */}
          <section className="bg-surface-container-lowest rounded-xl p-6 border border-outline-variant/15">
            <div className="flex items-center justify-between mb-1.5">
              <h2 className="text-sm font-label font-semibold text-on-surface">
                Select Template Slide
              </h2>
              <span className="text-xs font-label text-primary font-medium tabular-nums">
                Slide {selectedSlideIdx} Selected
              </span>
            </div>
            <p className="text-xs text-on-surface-variant mb-4">
              Preserves original background, fonts, colors &amp; text-box
              positions
            </p>
            <div className="grid grid-cols-3 gap-3">
              {template.slides.map((slide) => {
                const isSelected = selectedSlideIdx === slide.index;
                return (
                  <button
                    key={slide.index}
                    type="button"
                    onClick={() => setSelectedSlideIdx(slide.index)}
                    className={`text-left rounded-lg p-2 transition-all cursor-pointer ${
                      isSelected
                        ? 'bg-primary-fixed/30 ring-2 ring-primary'
                        : 'bg-surface-container-low hover:bg-surface-container'
                    }`}
                  >
                    <div className="aspect-video rounded bg-surface-container-highest flex flex-col justify-between p-2 mb-1.5 relative">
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

                      {isSelected && (
                        <span className="absolute top-1 right-1 w-3.5 h-3.5 rounded-full bg-primary text-on-primary flex items-center justify-center">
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
          </section>

          {/* 3) Question Range & Fitting Panel */}
          <section className="bg-surface-container-lowest rounded-xl p-6 border border-outline-variant/15 space-y-5">
            <h2 className="text-sm font-label font-semibold text-on-surface">
              Question Range &amp; Fitting
            </h2>

            {/* Source Question Set Dropdown */}
            <div>
              <label
                className="block text-xs font-label text-on-surface-variant mb-1.5"
                htmlFor="source-set"
              >
                Source Question Set
              </label>
              <select
                id="source-set"
                value={activeSet?.id ?? ''}
                onChange={(e) => onSelectSetId(e.target.value)}
                className="w-full rounded-lg bg-surface-container-lowest border border-outline-variant/30 text-sm text-on-surface px-3.5 py-2.5 focus:border-primary focus:ring-0"
              >
                {questionSets.map((set) => (
                  <option key={set.id} value={set.id}>
                    {set.name}
                  </option>
                ))}
              </select>
            </div>

            {/* Question Range Inputs */}
            <div>
              <label className="block text-xs font-label text-on-surface-variant mb-1.5">
                Question Range
              </label>
              <div className="grid grid-cols-2 gap-3">
                <div className="flex items-center bg-surface-container-low rounded-lg px-3 py-2">
                  <span className="text-xs font-label text-on-surface-variant mr-2">
                    From:
                  </span>
                  <input
                    type="number"
                    min={1}
                    max={activeSet?.totalCount ?? 25}
                    value={fromNum}
                    onChange={(e) =>
                      setFromNum(Math.max(1, Number(e.target.value) || 1))
                    }
                    className="w-full bg-transparent border-0 p-0 text-sm font-medium text-on-surface focus:ring-0 tabular-nums"
                  />
                </div>
                <div className="flex items-center bg-surface-container-low rounded-lg px-3 py-2">
                  <span className="text-xs font-label text-on-surface-variant mr-2">
                    To:
                  </span>
                  <input
                    type="number"
                    min={1}
                    max={activeSet?.totalCount ?? 25}
                    value={toNum}
                    onChange={(e) =>
                      setToNum(Math.max(1, Number(e.target.value) || 1))
                    }
                    className="w-full bg-transparent border-0 p-0 text-sm font-medium text-on-surface focus:ring-0 tabular-nums"
                  />
                </div>
              </div>
            </div>

            {/* Font Size Adjustment Slider */}
            <div>
              <div className="flex items-center justify-between mb-1.5">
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
                max={26}
                value={fontSizePt}
                onChange={(e) => setFontSizePt(Number(e.target.value))}
                className="w-full h-1.5 bg-surface-container-high rounded-full appearance-none cursor-pointer"
              />
            </div>

            {/* Toggles */}
            <div className="space-y-3 pt-1">
              <label className="flex items-center justify-between cursor-pointer">
                <span className="text-sm text-on-surface">
                  Auto-fit text without clipping
                </span>
                <input
                  type="checkbox"
                  checked={autoFit}
                  onChange={(e) => setAutoFit(e.target.checked)}
                  className="sr-only peer"
                />
                <div className="w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary relative transition-colors after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
              </label>

              <label className="flex items-center justify-between cursor-pointer">
                <span className="text-sm text-on-surface">
                  Include Shared Passages
                </span>
                <input
                  type="checkbox"
                  checked={includePassages}
                  onChange={(e) => setIncludePassages(e.target.checked)}
                  className="sr-only peer"
                />
                <div className="w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary relative transition-colors after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
              </label>
            </div>
          </section>

          {/* 4) Primary Generate PowerPoint Button & Progress */}
          <section className="bg-surface-container-lowest rounded-xl p-6 border border-outline-variant/15">
            <button
              type="button"
              onClick={() => void handleGenerateAndDownload(false)}
              disabled={isGenerating}
              className="w-full py-3.5 px-5 rounded-xl bg-gradient-to-r from-primary to-primary-container text-on-primary font-label font-semibold text-sm flex items-center justify-center gap-2 shadow-sm hover:opacity-95 transition-all active:scale-[0.99] cursor-pointer disabled:opacity-60"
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
              <div className="flex items-center justify-between text-xs font-label mb-1.5 tabular-nums">
                <span className="text-on-surface-variant">
                  {isGenerating
                    ? `Duplicating template slide ${clampedCurrent} of ${totalSlides}...`
                    : `Template ready · ${totalSlides} slides configured`}
                </span>
                <span className="text-primary font-semibold">{genProgress}%</span>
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

        {/* Right Column: Widescreen 16:9 Slide Preview (7 cols) */}
        <div className="lg:col-span-7 flex flex-col gap-6 lg:sticky lg:top-24">
          <div className="bg-surface-container-low rounded-2xl p-6 sm:p-8 border border-outline-variant/15">
            {/* Preview Header */}
            <div className="flex items-center justify-between mb-5 gap-3">
              <div className="flex items-center gap-2.5 flex-wrap">
                <span className="text-xs font-label uppercase tracking-wider text-on-surface-variant font-semibold">
                  Live Template Preview
                </span>
                <span className="px-2 py-0.5 rounded bg-tertiary-fixed text-on-tertiary-fixed text-[11px] font-label font-medium tabular-nums">
                  Slide {selectedSlideIdx} Layout
                </span>
              </div>
              <span className="text-xs font-label text-on-surface-variant">
                16:9 Widescreen
              </span>
            </div>

            {/* 16:9 Slide Canvas */}
            <div className="aspect-video w-full rounded-xl bg-surface-container-lowest shadow-[0_12px_40px_rgba(0,0,0,0.12)] overflow-hidden flex flex-col justify-between p-6 sm:p-10 relative border border-outline-variant/15">
              {/* Top Accent Bar */}
              <div className="absolute top-0 left-0 right-0 h-1.5 bg-gradient-to-r from-primary to-primary-container" />

              {/* Slide Header */}
              <div className="flex items-center justify-between pb-3 gap-2">
                <span className="text-xs font-label uppercase tracking-widest text-primary font-semibold truncate">
                  {activeSet?.subject ?? 'AP Physics 1 · Kinematics'}
                </span>
                <span className="text-xs font-label px-2.5 py-1 rounded bg-surface-container-low text-on-surface-variant font-medium tabular-nums shrink-0">
                  Question {clampedCurrent} of {totalSlides}
                </span>
              </div>

              {/* Optional Shared Passage */}
              {includePassages && activeQuestion?.passageText && (
                <div className="mb-3 px-3.5 py-2.5 rounded-lg bg-surface-container-low text-xs text-on-surface-variant leading-relaxed">
                  <span className="font-label font-semibold text-primary mr-1.5">
                    {activeQuestion.passageTitle ?? 'Passage'}:
                  </span>
                  <span>{activeQuestion.passageText}</span>
                </div>
              )}

              {/* Question Stem */}
              <div className="my-auto py-1">
                <h3
                  className="font-headline text-on-surface leading-relaxed font-semibold mb-5"
                  style={{
                    fontSize: `${autoFit ? Math.min(fontSizePt, 20) : fontSizePt}px`,
                  }}
                >
                  {displayQNumber}.{' '}
                  {activeQuestion?.stem ??
                    'Select or extract a question set to preview slide layout.'}
                </h3>

                {/* Options (A)-(D) */}
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-sm text-on-surface">
                  {(activeQuestion?.options ?? ['Option A', 'Option B', 'Option C', 'Option D']).map(
                    (opt, idx) => (
                      <div
                        key={letters[idx]}
                        className="flex items-center gap-3 p-2.5 sm:p-3 rounded-lg bg-surface-container-low"
                      >
                        <span className="w-6 h-6 rounded-full bg-primary-fixed text-on-primary-fixed font-label font-semibold text-xs flex items-center justify-center shrink-0">
                          {letters[idx]}
                        </span>
                        <span className="truncate">{opt || '[Missing Option]'}</span>
                      </div>
                    ),
                  )}
                </div>
              </div>

              {/* Slide Footer */}
              <div className="flex items-center justify-between pt-3 text-[11px] font-label text-on-surface-variant">
                <span className="truncate">{template.fileName}</span>
                <span className="shrink-0">Alexandria Editorial Suite</span>
              </div>
            </div>

            {/* Slide Navigation & Download Bar */}
            <div className="mt-6 flex flex-col sm:flex-row items-center justify-between gap-4">
              <div className="flex items-center gap-3 bg-surface-container-lowest px-3 py-1.5 rounded-xl border border-outline-variant/15 tabular-nums">
                <button
                  type="button"
                  onClick={() =>
                    setCurrentSlide((c) => Math.max(1, c - 1))
                  }
                  disabled={clampedCurrent <= 1}
                  className="w-8 h-8 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-low hover:text-primary transition-colors disabled:opacity-40 cursor-pointer"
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
                  className="w-8 h-8 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-low hover:text-primary transition-colors disabled:opacity-40 cursor-pointer"
                  aria-label="Next slide"
                >
                  <span className="material-symbols-outlined text-[20px]">
                    chevron_right
                  </span>
                </button>
              </div>

              <button
                type="button"
                onClick={() => void handleGenerateAndDownload(true)}
                disabled={isGenerating}
                className="w-full sm:w-auto px-6 py-3 rounded-xl bg-gradient-to-r from-primary to-primary-container text-on-primary font-label font-semibold text-sm flex items-center justify-center gap-2 shadow-sm hover:opacity-95 transition-all active:scale-[0.98] cursor-pointer disabled:opacity-60 whitespace-nowrap"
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
    </main>
  );
}

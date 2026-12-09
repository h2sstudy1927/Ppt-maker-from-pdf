import { useMemo, useState } from 'react';
import type { ExtractedQuestion, QuestionSet } from '../types';
import {
  buildDocxBlob,
  exportToDocx,
  exportToTxt,
} from '../utils/documentEngine';
import { renderScriptedText } from '../utils/mathText';

interface CompilationViewProps {
  questionSets: QuestionSet[];
  onSaveDocxToDrive: (params: {
    blob: Blob;
    fileName: string;
    totalQs: number;
    sourceCount: number;
  }) => void;
  onSendCompiledToInserter: (
    title: string,
    questions: ExtractedQuestion[],
  ) => void;
  onRecordHistory: (
    name: string,
    totalQs: number,
    sourceCount: number,
    sizeBytes?: number,
  ) => void;
  onToast: (message: string) => void;
}

export function CompilationView({
  questionSets,
  onSaveDocxToDrive,
  onSendCompiledToInserter,
  onRecordHistory,
  onToast,
}: CompilationViewProps) {
  const defaultCheckedIds = useMemo(() => {
    const preferred = ['set-ap-kinematics', 'set-chem-b', 'set-math-c'];
    const found = preferred.filter((id) =>
      questionSets.some((s) => s.id === id),
    );
    return found.length > 0 ? found : questionSets.map((s) => s.id);
  }, [questionSets]);

  const [orderedSetIds, setOrderedSetIds] = useState<string[]>(() =>
    questionSets.map((s) => s.id),
  );
  const [selectedSetIds, setSelectedSetIds] =
    useState<string[]>(defaultCheckedIds);
  const [compilationTitle, setCompilationTitle] = useState(
    'Combined Science & Mathematics Assessment',
  );
  const [optionFormat, setOptionFormat] = useState<'ABCD' | 'AE'>('ABCD');
  const [removeHindi, setRemoveHindi] = useState(true);
  const [deduplicate, setDeduplicate] = useState(true);
  const [includeExplanations, setIncludeExplanations] = useState(false);
  const [maintainNumbering, setMaintainNumbering] = useState(true);
  const [searchQuery, setSearchQuery] = useState('');
  const [isConfigOpen, setIsConfigOpen] = useState(false);

  // Keep orderedSetIds synced if new sets are added from Question Extractor
  const fullOrderedSets = useMemo(() => {
    const existing = orderedSetIds
      .map((id) => questionSets.find((s) => s.id === id))
      .filter((s): s is QuestionSet => Boolean(s));
    const newlyAdded = questionSets.filter(
      (s) => !orderedSetIds.includes(s.id),
    );
    return [...existing, ...newlyAdded];
  }, [orderedSetIds, questionSets]);

  const toggleSet = (id: string) => {
    setSelectedSetIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id],
    );
  };

  const moveSet = (id: string, dir: -1 | 1) => {
    const currentIds = fullOrderedSets.map((s) => s.id);
    const idx = currentIds.indexOf(id);
    const target = idx + dir;
    if (idx < 0 || target < 0 || target >= currentIds.length) return;
    const copy = [...currentIds];
    [copy[idx], copy[target]] = [copy[target], copy[idx]];
    setOrderedSetIds(copy);
  };

  const activeSets = fullOrderedSets.filter((s) =>
    selectedSetIds.includes(s.id),
  );

  const { baseQuestions, duplicatesRemoved } = useMemo(() => {
    const all = activeSets.flatMap((set) => set.questions);
    if (!deduplicate) {
      return { baseQuestions: all, duplicatesRemoved: 0 };
    }
    const seen = new Set<string>();
    const unique: ExtractedQuestion[] = [];
    let removed = 0;
    for (const item of all) {
      const normKey = item.stem
        .toLowerCase()
        .replace(/[^a-z0-9\u0900-\u097F]+/g, ' ')
        .trim();
      if (normKey && seen.has(normKey)) {
        removed += 1;
        continue;
      }
      if (normKey) seen.add(normKey);
      unique.push(item);
    }
    return { baseQuestions: unique, duplicatesRemoved: removed };
  }, [activeSets, deduplicate]);

  const totalSelectedCount = baseQuestions.length;

  const compiledQuestions: ExtractedQuestion[] = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return baseQuestions;
    return baseQuestions.filter((item) => {
      const haystack = `${item.number} ${item.stem} ${item.options.join(' ')} ${item.sourceSetName} ${item.explanation ?? ''}`.toLowerCase();
      return haystack.includes(q);
    });
  }, [baseQuestions, searchQuery]);

  const resolvedTitle =
    compilationTitle.trim() || 'Compiled Question Bank';

  const makeSafeFileName = (ext: 'docx' | 'txt') => {
    const slug = resolvedTitle
      .replace(/[^a-zA-Z0-9_\- ]+/g, '')
      .trim()
      .replace(/\s+/g, '_');
    return `${slug || 'Compiled_Question_Bank'}.${ext}`;
  };

  const handleExportDocx = async () => {
    if (compiledQuestions.length === 0) {
      onToast('Select at least one question set to export.');
      return;
    }
    const fileName = makeSafeFileName('docx');
    const blob = await exportToDocx({
      title: resolvedTitle,
      questions: compiledQuestions,
      includeOptionE: optionFormat === 'AE',
      includeExplanations,
      maintainOriginalNumbering: maintainNumbering,
      removeHindi,
      filename: fileName,
    });
    onRecordHistory(
      fileName,
      compiledQuestions.length,
      activeSets.length,
      blob.size,
    );
    onToast(`Exported ${fileName} (${compiledQuestions.length} questions)`);
  };

  const handleSaveDocxToDrive = async () => {
    if (compiledQuestions.length === 0) {
      onToast('Select at least one question set to save to Google Drive.');
      return;
    }
    const fileName = makeSafeFileName('docx');
    const blob = await buildDocxBlob({
      title: resolvedTitle,
      questions: compiledQuestions,
      includeOptionE: optionFormat === 'AE',
      includeExplanations,
      maintainOriginalNumbering: maintainNumbering,
      removeHindi,
    });
    onSaveDocxToDrive({
      blob,
      fileName,
      totalQs: compiledQuestions.length,
      sourceCount: activeSets.length,
    });
  };

  const handleExportTxt = () => {
    if (compiledQuestions.length === 0) {
      onToast('Select at least one question set to export.');
      return;
    }
    const fileName = makeSafeFileName('txt');
    const blob = exportToTxt({
      title: resolvedTitle,
      questions: compiledQuestions,
      includeOptionE: optionFormat === 'AE',
      includeExplanations,
      maintainOriginalNumbering: maintainNumbering,
      removeHindi,
      filename: fileName,
    });
    onRecordHistory(
      fileName,
      compiledQuestions.length,
      activeSets.length,
      blob.size,
    );
    onToast(`Exported ${fileName} (${compiledQuestions.length} questions)`);
  };

  const handleExportPdf = () => {
    if (compiledQuestions.length === 0) {
      onToast('Select at least one question set to print or export.');
      return;
    }
    window.print();
    onToast('Opened print / Save as PDF dialog for compiled assessment');
  };

  const handleSendToPpt = () => {
    if (compiledQuestions.length === 0) {
      onToast('Select at least one question set to send to PPT Inserter.');
      return;
    }
    const prepared = compiledQuestions.map((q, idx) => ({
      ...q,
      number: maintainNumbering ? q.number : idx + 1,
      stem: removeHindi ? q.stem.replace(/[\u0900-\u097F]+/g, ' ').replace(/\s+/g, ' ').trim() : q.stem,
    }));
    onSendCompiledToInserter(resolvedTitle, prepared);
  };

  const letters = ['A', 'B', 'C', 'D'] as const;

  return (
    <main className="max-w-7xl mx-auto px-4 sm:px-6 md:px-8 py-5 sm:py-8 w-full">
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 lg:gap-8 items-start">
        {/* Left Sidebar: Configuration (Collapsible Question Selection on mobile & tablet) */}
        <aside className="lg:col-span-4 min-w-0 space-y-4 sm:space-y-5 lg:space-y-6 lg:sticky lg:top-24 no-print">
          {/* Mobile & Tablet Collapsible Panel Trigger */}
          <button
            type="button"
            onClick={() => setIsConfigOpen((prev) => !prev)}
            aria-expanded={isConfigOpen}
            aria-controls="compilation-config-panel"
            className="lg:hidden w-full min-h-[56px] px-4 py-3.5 rounded-xl bg-surface-container-low border border-outline-variant/25 flex items-center justify-between gap-3 text-left transition-colors hover:bg-surface-container cursor-pointer"
          >
            <div className="flex items-center gap-3 min-w-0">
              <div className="w-9 h-9 rounded-lg bg-primary-fixed/60 text-primary flex items-center justify-center shrink-0">
                <span className="material-symbols-outlined text-[20px]">
                  tune
                </span>
              </div>
              <div className="min-w-0">
                <span className="block font-headline text-sm sm:text-base font-semibold text-on-surface truncate">
                  Question Selection &amp; Formatting
                </span>
                <span className="block font-label text-xs text-on-surface-variant tabular-nums truncate">
                  {activeSets.length} set{activeSets.length === 1 ? '' : 's'} ·{' '}
                  {totalSelectedCount} question{totalSelectedCount === 1 ? '' : 's'}
                  {duplicatesRemoved > 0 ? ` · ${duplicatesRemoved} dup removed` : ''}
                </span>
              </div>
            </div>
            <div className="flex items-center gap-1.5 shrink-0 text-primary font-label text-xs font-semibold">
              <span>{isConfigOpen ? 'Hide' : 'Select'}</span>
              <span
                className={`material-symbols-outlined text-[20px] transition-transform duration-200 ${
                  isConfigOpen ? 'rotate-180' : ''
                }`}
              >
                expand_more
              </span>
            </div>
          </button>

          {/* Collapsible Question Selection & Formatting Cards */}
          <div
            id="compilation-config-panel"
            className={
              isConfigOpen
                ? 'grid grid-cols-1 md:grid-cols-2 lg:grid-cols-1 gap-5 items-start'
                : 'hidden lg:grid lg:grid-cols-1 gap-6'
            }
          >
            {/* Section 1: Select Question Sets to Compile */}
            <section className="bg-surface-container-low rounded-xl p-4 sm:p-6 border border-outline-variant/20 min-w-0">
              <div className="flex items-center justify-between mb-4">
                <h2 className="font-headline text-base font-semibold text-on-surface">
                  Select Question Sets to Compile
                </h2>
              </div>

              <div className="space-y-2.5">
                {fullOrderedSets.map((set, idx) => {
                  const checked = selectedSetIds.includes(set.id);
                  return (
                    <div
                      key={set.id}
                      className="group flex items-center justify-between gap-2 p-2.5 sm:p-3 rounded-lg bg-surface-container-lowest border border-outline-variant/15 hover:border-primary/40 transition-colors"
                    >
                      <label className="flex items-center gap-3 min-w-0 cursor-pointer flex-1 min-h-[36px]">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSet(set.id)}
                          className="rounded border-outline-variant text-primary focus:ring-primary/30 h-4 w-4 shrink-0"
                        />
                        <span className="font-body text-sm font-medium text-on-surface truncate">
                          {set.name}
                        </span>
                      </label>
                      <div className="flex items-center gap-0.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => moveSet(set.id, -1)}
                          disabled={idx === 0}
                          aria-label={`Move ${set.name} up`}
                          className="w-9 h-9 rounded-lg flex items-center justify-center text-on-surface-variant hover:text-primary hover:bg-surface-container-low disabled:opacity-30 cursor-pointer"
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            arrow_upward
                          </span>
                        </button>
                        <button
                          type="button"
                          onClick={() => moveSet(set.id, 1)}
                          disabled={idx === fullOrderedSets.length - 1}
                          aria-label={`Move ${set.name} down`}
                          className="w-9 h-9 rounded-lg flex items-center justify-center text-on-surface-variant hover:text-primary hover:bg-surface-container-low disabled:opacity-30 cursor-pointer"
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            arrow_downward
                          </span>
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>

              <div className="mt-4 pt-3 border-t border-outline-variant/20 flex flex-wrap items-center justify-between gap-2">
                <span className="font-label text-xs text-on-surface-variant">
                  Total Selection
                </span>
                <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md bg-tertiary-fixed text-on-tertiary-fixed font-label text-xs font-semibold tabular-nums">
                  {totalSelectedCount} Question{totalSelectedCount === 1 ? '' : 's'}
                  {duplicatesRemoved > 0 ? ` (${duplicatesRemoved} dup removed)` : ''}
                </span>
              </div>
            </section>

            {/* Section 2: Formatting & Cleanup */}
            <section className="bg-surface-container-low rounded-xl p-4 sm:p-6 space-y-5 border border-outline-variant/20 min-w-0">
              <h2 className="font-headline text-base font-semibold text-on-surface">
                Formatting &amp; Cleanup
              </h2>

              {/* Editable Compilation Title */}
              <div className="space-y-1.5">
                <label
                  htmlFor="compilation-title"
                  className="block font-label text-xs font-medium text-on-surface-variant"
                >
                  Assessment / Document Title
                </label>
                <input
                  id="compilation-title"
                  type="text"
                  value={compilationTitle}
                  onChange={(e) => setCompilationTitle(e.target.value)}
                  placeholder="Compiled Question Bank"
                  className="w-full min-h-[44px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-3 py-2 text-sm font-body text-on-surface focus:border-primary focus:ring-0 focus:outline-none"
                />
              </div>

              {/* Option Format Selector */}
              <div className="space-y-2">
                <span className="block font-label text-xs font-medium text-on-surface-variant">
                  Option Format
                </span>
                <div className="grid grid-cols-2 gap-2 p-1 bg-surface-container rounded-lg">
                  <button
                    type="button"
                    onClick={() => setOptionFormat('ABCD')}
                    className={`min-h-[40px] px-3 py-2 rounded-lg text-xs font-label font-medium transition-all cursor-pointer ${
                      optionFormat === 'ABCD'
                        ? 'bg-surface-container-lowest text-primary shadow-sm'
                        : 'text-on-surface-variant hover:text-on-surface'
                    }`}
                  >
                    (A) (B) (C) (D)
                  </button>
                  <button
                    type="button"
                    onClick={() => setOptionFormat('AE')}
                    className={`min-h-[40px] px-3 py-2 rounded-lg text-xs font-label font-medium transition-all cursor-pointer ${
                      optionFormat === 'AE'
                        ? 'bg-surface-container-lowest text-primary shadow-sm'
                        : 'text-on-surface-variant hover:text-on-surface'
                    }`}
                  >
                    (A)-(E)
                  </button>
                </div>
              </div>

              {/* Toggles */}
              <div className="space-y-2 pt-1">
                <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                  <span className="font-body text-sm text-on-surface">
                    Remove Hindi Text
                  </span>
                  <input
                    type="checkbox"
                    checked={removeHindi}
                    onChange={(e) => setRemoveHindi(e.target.checked)}
                    className="sr-only peer"
                  />
                  <div className="relative w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                </label>

                <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                  <span className="font-body text-sm text-on-surface">
                    Include Answer Explanations
                  </span>
                  <input
                    type="checkbox"
                    checked={includeExplanations}
                    onChange={(e) => setIncludeExplanations(e.target.checked)}
                    className="sr-only peer"
                  />
                  <div className="relative w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                </label>

                <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                  <span className="font-body text-sm text-on-surface">
                    Remove Duplicate Questions
                  </span>
                  <input
                    type="checkbox"
                    checked={deduplicate}
                    onChange={(e) => setDeduplicate(e.target.checked)}
                    className="sr-only peer"
                  />
                  <div className="relative w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                </label>

                <label className="flex items-center justify-between cursor-pointer min-h-[40px] gap-3">
                  <span className="font-body text-sm text-on-surface">
                    Maintain Original Numbering
                  </span>
                  <input
                    type="checkbox"
                    checked={maintainNumbering}
                    onChange={(e) => setMaintainNumbering(e.target.checked)}
                    className="sr-only peer"
                  />
                  <div className="relative w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                </label>
              </div>
            </section>
          </div>

          {/* Section 3: Export Actions (Always accessible across viewports) */}
          <section className="space-y-2.5">
            <button
              type="button"
              onClick={() => void handleExportDocx()}
              className="w-full min-h-[46px] flex items-center justify-center gap-2 px-5 py-3 rounded-xl bg-gradient-to-r from-primary to-primary-container text-on-primary font-body text-sm font-semibold hover:opacity-95 active:scale-[0.99] transition-all cursor-pointer"
            >
              <span className="material-symbols-outlined text-[18px]">
                description
              </span>
              <span>Export DOCX</span>
            </button>

            <div className="grid grid-cols-2 gap-2.5">
              <button
                type="button"
                onClick={handleExportPdf}
                className="min-h-[44px] flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-surface-container-high text-primary font-body text-sm font-medium hover:bg-surface-container-highest active:scale-[0.99] transition-all cursor-pointer"
              >
                <span className="material-symbols-outlined text-[18px]">
                  picture_as_pdf
                </span>
                <span>Export PDF</span>
              </button>
              <button
                type="button"
                onClick={handleExportTxt}
                className="min-h-[44px] flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-surface-container-high text-primary font-body text-sm font-medium hover:bg-surface-container-highest active:scale-[0.99] transition-all cursor-pointer"
              >
                <span className="material-symbols-outlined text-[18px]">
                  text_snippet
                </span>
                <span>Export TXT</span>
              </button>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-1 gap-2.5">
              <button
                type="button"
                onClick={handleSendToPpt}
                className="w-full min-h-[44px] flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-surface-container-high hover:bg-primary-fixed/60 text-primary font-body text-sm font-semibold active:scale-[0.99] transition-all cursor-pointer border border-primary/25"
              >
                <span className="material-symbols-outlined text-[18px]">
                  slideshow
                </span>
                <span className="truncate">Send to PPT Inserter</span>
              </button>

              <button
                type="button"
                onClick={() => void handleSaveDocxToDrive()}
                className="w-full min-h-[44px] flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-surface-container-high hover:bg-surface-container-highest text-primary font-body text-sm font-semibold active:scale-[0.99] transition-all cursor-pointer border border-outline-variant/20"
              >
                <span className="material-symbols-outlined text-[18px]">
                  add_to_drive
                </span>
                <span className="truncate">Save DOCX to Google Drive</span>
              </button>
            </div>
          </section>
        </aside>

        {/* Right Main Area: Compiled Document Preview */}
        <section className="lg:col-span-8 min-w-0 space-y-5">
          {/* Search / Jump-to-Question Bar */}
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 sm:gap-4 bg-surface-container-low rounded-xl p-3.5 border border-outline-variant/15 no-print">
            <div className="relative flex-1 min-w-0">
              <span className="material-symbols-outlined absolute left-3 top-1/2 -translate-y-1/2 text-outline text-[20px]">
                search
              </span>
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search questions or jump to Q#..."
                className="w-full min-h-[44px] pl-10 pr-4 py-2 rounded-lg bg-surface-container-lowest text-sm font-body text-on-surface placeholder:text-outline border border-outline-variant/20 focus:border-primary focus:ring-0 focus:outline-none transition-colors"
              />
            </div>
            <div className="flex items-center justify-between sm:justify-start gap-2 px-1 sm:px-2 shrink-0">
              <span className="font-label text-xs text-on-surface-variant">
                Previewing
              </span>
              <span className="font-label text-xs font-semibold text-on-surface bg-surface-container-high px-2.5 py-1 rounded-md">
                Compiled Document Preview
              </span>
            </div>
          </div>

          {/* Editorial Document Canvas */}
          <article className="bg-surface-container-lowest rounded-xl p-4 sm:p-8 lg:p-12 space-y-8 sm:space-y-10 border border-outline-variant/15 min-w-0">
            {/* Document Header */}
            <header className="space-y-2 pb-5 sm:pb-6 bg-surface-container-low/60 -mx-1 sm:-mx-4 px-4 sm:px-6 py-4 sm:py-5 rounded-xl">
              <div className="flex items-center justify-between gap-2 flex-wrap">
                <span className="font-label text-xs uppercase tracking-wider text-tertiary font-semibold">
                  Archival Compilation · 2024 Series
                </span>
                <span className="font-label text-xs text-on-surface-variant tabular-nums">
                  {activeSets.length} Set{activeSets.length === 1 ? '' : 's'} ·{' '}
                  {compiledQuestions.length} Question
                  {compiledQuestions.length === 1 ? '' : 's'}
                </span>
              </div>
              <h1 className="font-headline text-xl sm:text-2xl lg:text-3xl font-bold text-on-surface tracking-tight leading-snug break-words">
                {resolvedTitle}
              </h1>
              <p className="font-body text-sm text-on-surface-variant leading-relaxed">
                Standardized editorial compilation with preserved mathematical
                notation and cleaned option formatting.
              </p>
            </header>

            {/* Questions List */}
            {compiledQuestions.length === 0 ? (
              <div className="py-12 text-center space-y-2">
                <span className="material-symbols-outlined text-4xl text-outline">
                  search_off
                </span>
                <p className="font-headline text-lg font-semibold text-on-surface">
                  No questions match your selection
                </p>
                <p className="font-body text-sm text-on-surface-variant">
                  Open Question Selection above or clear your search filter.
                </p>
              </div>
            ) : (
              <div className="space-y-8 sm:space-y-10">
                {compiledQuestions.map((q, idx) => {
                  const displayNum = maintainNumbering ? q.number : idx + 1;
                  const cleanStem = removeHindi
                    ? q.stem.replace(/[\u0900-\u097F]+/g, '')
                    : q.stem;

                  return (
                    <div key={`${q.id}-${idx}`} className="space-y-3.5 sm:space-y-4 min-w-0">
                      <div className="flex items-center justify-between">
                        <span className="font-label text-xs font-medium text-on-surface-variant bg-surface-container-low px-2.5 py-1 rounded-lg max-w-full truncate">
                          {q.sourceQuestionLabel ??
                            `${q.sourceSetName} · Q.${String(q.number).padStart(2, '0')}`}
                        </span>
                      </div>

                      <p className="font-headline text-base sm:text-lg text-on-surface leading-relaxed break-words">
                        <span className="font-semibold mr-2 tabular-nums">
                          {displayNum}.
                        </span>
                        {renderScriptedText(cleanStem)}
                      </p>

                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 sm:gap-3 pl-0 sm:pl-6 font-body text-sm text-on-surface">
                        {letters.map((letter, optIdx) => (
                          <div
                            key={letter}
                            className="p-3 rounded-lg bg-surface-container-low/70 min-w-0 break-words"
                          >
                            <span className="font-semibold text-primary mr-2">
                              ({letter})
                            </span>
                            <span>
                              {renderScriptedText(q.options[optIdx] || '[Missing]')}
                            </span>
                          </div>
                        ))}
                        {optionFormat === 'AE' && (
                          <div className="p-3 rounded-lg bg-surface-container-low/70 min-w-0 break-words">
                            <span className="font-semibold text-primary mr-2">
                              (E)
                            </span>
                            <span>
                              {renderScriptedText(
                                q.optionE ?? 'None of the above',
                              )}
                            </span>
                          </div>
                        )}
                      </div>

                      {includeExplanations && q.explanation && (
                        <div className="mt-3 sm:ml-6 p-3.5 sm:p-4 rounded-lg bg-primary-fixed/30 text-sm font-body text-on-surface-variant break-words">
                          <span className="font-label text-xs font-semibold text-primary block mb-1">
                            Answer Explanation
                          </span>
                          <p>{renderScriptedText(q.explanation)}</p>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </article>
        </section>
      </div>
    </main>
  );
}

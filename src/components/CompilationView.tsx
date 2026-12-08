import { useMemo, useState } from 'react';
import type { ExtractedQuestion, QuestionSet } from '../types';
import {
  buildDocxBlob,
  exportToDocx,
  exportToTxt,
} from '../utils/documentEngine';

interface CompilationViewProps {
  questionSets: QuestionSet[];
  onSaveDocxToDrive: (params: {
    blob: Blob;
    fileName: string;
    totalQs: number;
    sourceCount: number;
  }) => void;
  onRecordHistory: (
    name: string,
    totalQs: number,
    sourceCount: number,
  ) => void;
  onToast: (message: string) => void;
}

export function CompilationView({
  questionSets,
  onSaveDocxToDrive,
  onRecordHistory,
  onToast,
}: CompilationViewProps) {
  // Default checked sets matching the Stitch Compilation screen (Physics, Chemistry, Math = 80 Qs)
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
  const [optionFormat, setOptionFormat] = useState<'ABCD' | 'AE'>('ABCD');
  const [removeHindi, setRemoveHindi] = useState(true);
  const [includeExplanations, setIncludeExplanations] = useState(false);
  const [maintainNumbering, setMaintainNumbering] = useState(true);
  const [searchQuery, setSearchQuery] = useState('');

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
  const totalSelectedCount = activeSets.reduce(
    (acc, s) => acc + s.totalCount,
    0,
  );

  const compiledQuestions: ExtractedQuestion[] = useMemo(() => {
    const all = activeSets.flatMap((set) => set.questions);
    const q = searchQuery.trim().toLowerCase();
    if (!q) return all;
    return all.filter((item) => {
      const haystack = `${item.number} ${item.stem} ${item.options.join(' ')} ${item.sourceSetName} ${item.explanation ?? ''}`.toLowerCase();
      return haystack.includes(q);
    });
  }, [activeSets, searchQuery]);

  const handleExportDocx = async () => {
    if (compiledQuestions.length === 0) {
      onToast('Select at least one question set to export.');
      return;
    }
    await exportToDocx({
      title: 'Combined Science & Mathematics Assessment',
      questions: compiledQuestions,
      includeOptionE: optionFormat === 'AE',
      includeExplanations,
      maintainOriginalNumbering: maintainNumbering,
      removeHindi,
    });
    onRecordHistory(
      'Combined_Science_Bank_2024.docx',
      totalSelectedCount,
      activeSets.length,
    );
    onToast('Exported Combined_Science_Bank_2024.docx');
  };

  const handleSaveDocxToDrive = async () => {
    if (compiledQuestions.length === 0) {
      onToast('Select at least one question set to save to Google Drive.');
      return;
    }
    const blob = await buildDocxBlob({
      title: 'Combined Science & Mathematics Assessment',
      questions: compiledQuestions,
      includeOptionE: optionFormat === 'AE',
      includeExplanations,
      maintainOriginalNumbering: maintainNumbering,
      removeHindi,
    });
    onSaveDocxToDrive({
      blob,
      fileName: 'Combined_Science_Bank_2024.docx',
      totalQs: totalSelectedCount,
      sourceCount: activeSets.length,
    });
  };

  const handleExportTxt = () => {
    if (compiledQuestions.length === 0) {
      onToast('Select at least one question set to export.');
      return;
    }
    exportToTxt({
      title: 'Combined Science & Mathematics Assessment',
      questions: compiledQuestions,
      includeOptionE: optionFormat === 'AE',
      includeExplanations,
      maintainOriginalNumbering: maintainNumbering,
      removeHindi,
      filename: 'Combined_Science_Bank_2024.txt',
    });
    onRecordHistory(
      'Combined_Science_Bank_2024.txt',
      totalSelectedCount,
      activeSets.length,
    );
    onToast('Exported Combined_Science_Bank_2024.txt');
  };

  const handleExportPdf = () => {
    if (compiledQuestions.length === 0) {
      onToast('Select at least one question set to print or export.');
      return;
    }
    window.print();
    onToast('Opened print / Save as PDF dialog for compiled assessment');
  };

  const letters = ['A', 'B', 'C', 'D'] as const;

  return (
    <main className="max-w-7xl mx-auto px-6 md:px-8 py-8 w-full">
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-8 items-start">
        {/* Left Sidebar: Configuration */}
        <aside className="lg:col-span-4 space-y-6 lg:sticky lg:top-24 no-print">
          {/* Section 1: Select Question Sets to Compile */}
          <section className="bg-surface-container-low rounded-xl p-6 border border-outline-variant/20">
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
                    className="group flex items-center justify-between gap-2 p-3 rounded-lg bg-surface-container-lowest border border-outline-variant/15 hover:border-primary/40 transition-colors"
                  >
                    <label className="flex items-center gap-3 min-w-0 cursor-pointer flex-1">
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
                        className="p-1 text-on-surface-variant hover:text-primary disabled:opacity-30 cursor-pointer"
                      >
                        <span className="material-symbols-outlined text-[16px]">
                          arrow_upward
                        </span>
                      </button>
                      <button
                        type="button"
                        onClick={() => moveSet(set.id, 1)}
                        disabled={idx === fullOrderedSets.length - 1}
                        aria-label={`Move ${set.name} down`}
                        className="p-1 text-on-surface-variant hover:text-primary disabled:opacity-30 cursor-pointer"
                      >
                        <span className="material-symbols-outlined text-[16px]">
                          arrow_downward
                        </span>
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>

            <div className="mt-4 pt-3 border-t border-outline-variant/20 flex items-center justify-between">
              <span className="font-label text-xs text-on-surface-variant">
                Total Selection
              </span>
              <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md bg-tertiary-fixed text-on-tertiary-fixed font-label text-xs font-semibold tabular-nums">
                {totalSelectedCount} Questions Selected
              </span>
            </div>
          </section>

          {/* Section 2: Formatting & Cleanup */}
          <section className="bg-surface-container-low rounded-xl p-6 space-y-5 border border-outline-variant/20">
            <h2 className="font-headline text-base font-semibold text-on-surface">
              Formatting &amp; Cleanup
            </h2>

            {/* Option Format Selector */}
            <div className="space-y-2">
              <span className="block font-label text-xs font-medium text-on-surface-variant">
                Option Format
              </span>
              <div className="grid grid-cols-2 gap-2 p-1 bg-surface-container rounded-lg">
                <button
                  type="button"
                  onClick={() => setOptionFormat('ABCD')}
                  className={`px-3 py-1.5 rounded-lg text-xs font-label font-medium transition-all cursor-pointer ${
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
                  className={`px-3 py-1.5 rounded-lg text-xs font-label font-medium transition-all cursor-pointer ${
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
            <div className="space-y-3.5 pt-1">
              <label className="flex items-center justify-between cursor-pointer">
                <span className="font-body text-sm text-on-surface">
                  Remove Hindi Text
                </span>
                <input
                  type="checkbox"
                  checked={removeHindi}
                  onChange={(e) => setRemoveHindi(e.target.checked)}
                  className="sr-only peer"
                />
                <div className="relative w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary transition-colors after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
              </label>

              <label className="flex items-center justify-between cursor-pointer">
                <span className="font-body text-sm text-on-surface">
                  Include Answer Explanations
                </span>
                <input
                  type="checkbox"
                  checked={includeExplanations}
                  onChange={(e) => setIncludeExplanations(e.target.checked)}
                  className="sr-only peer"
                />
                <div className="relative w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary transition-colors after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
              </label>

              <label className="flex items-center justify-between cursor-pointer">
                <span className="font-body text-sm text-on-surface">
                  Maintain Original Numbering
                </span>
                <input
                  type="checkbox"
                  checked={maintainNumbering}
                  onChange={(e) => setMaintainNumbering(e.target.checked)}
                  className="sr-only peer"
                />
                <div className="relative w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary transition-colors after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
              </label>
            </div>
          </section>

          {/* Section 3: Export Actions */}
          <section className="space-y-2.5">
            <button
              type="button"
              onClick={() => void handleExportDocx()}
              className="w-full flex items-center justify-center gap-2 px-5 py-3 rounded-xl bg-gradient-to-r from-primary to-primary-container text-on-primary font-body text-sm font-semibold hover:opacity-95 active:scale-[0.99] transition-all cursor-pointer"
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
                className="flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-surface-container-high text-primary font-body text-sm font-medium hover:bg-surface-container-highest active:scale-[0.99] transition-all cursor-pointer"
              >
                <span className="material-symbols-outlined text-[18px]">
                  picture_as_pdf
                </span>
                <span>Export PDF</span>
              </button>
              <button
                type="button"
                onClick={handleExportTxt}
                className="flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-surface-container-high text-primary font-body text-sm font-medium hover:bg-surface-container-highest active:scale-[0.99] transition-all cursor-pointer"
              >
                <span className="material-symbols-outlined text-[18px]">
                  text_snippet
                </span>
                <span>Export TXT</span>
              </button>
            </div>

            <button
              type="button"
              onClick={() => void handleSaveDocxToDrive()}
              className="w-full flex items-center justify-center gap-2 px-5 py-2.5 rounded-xl bg-surface-container-high hover:bg-surface-container-highest text-primary font-body text-sm font-semibold active:scale-[0.99] transition-all cursor-pointer border border-outline-variant/20"
            >
              <span className="material-symbols-outlined text-[18px]">
                add_to_drive
              </span>
              <span>Save DOCX to Google Drive</span>
            </button>
          </section>
        </aside>

        {/* Right Main Area: Compiled Document Preview */}
        <section className="lg:col-span-8 space-y-5">
          {/* Search / Jump-to-Question Bar */}
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 bg-surface-container-low rounded-xl p-3.5 border border-outline-variant/15 no-print">
            <div className="relative flex-1">
              <span className="material-symbols-outlined absolute left-3 top-1/2 -translate-y-1/2 text-outline text-[20px]">
                search
              </span>
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search questions or jump to Q# (e.g., 14, thermodynamics, integral)..."
                className="w-full pl-10 pr-4 py-2 rounded-lg bg-surface-container-lowest text-sm font-body text-on-surface placeholder:text-outline border border-outline-variant/20 focus:border-primary focus:ring-0 focus:outline-none transition-colors"
              />
            </div>
            <div className="flex items-center gap-2 px-2 shrink-0">
              <span className="font-label text-xs text-on-surface-variant">
                Previewing
              </span>
              <span className="font-label text-xs font-semibold text-on-surface bg-surface-container-high px-2.5 py-1 rounded-md">
                Compiled Document Preview
              </span>
            </div>
          </div>

          {/* Editorial Document Canvas */}
          <article className="bg-surface-container-lowest rounded-xl p-6 sm:p-12 space-y-10 border border-outline-variant/15">
            {/* Document Header */}
            <header className="space-y-2 pb-6 bg-surface-container-low/60 -mx-2 sm:-mx-4 px-6 py-5 rounded-xl">
              <div className="flex items-center justify-between gap-2 flex-wrap">
                <span className="font-label text-xs uppercase tracking-wider text-tertiary font-semibold">
                  Archival Compilation · 2024 Series
                </span>
                <span className="font-label text-xs text-on-surface-variant tabular-nums">
                  {activeSets.length} Sets · {totalSelectedCount} Questions
                </span>
              </div>
              <h1 className="font-headline text-2xl sm:text-3xl font-bold text-on-surface tracking-tight leading-snug">
                Combined Science &amp; Mathematics Assessment
              </h1>
              <p className="font-body text-sm text-on-surface-variant">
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
                  Select a question set on the left or clear your search filter.
                </p>
              </div>
            ) : (
              <div className="space-y-10">
                {compiledQuestions.map((q, idx) => {
                  const displayNum = maintainNumbering ? q.number : idx + 1;
                  const cleanStem = removeHindi
                    ? q.stem.replace(/[\u0900-\u097F]+/g, '')
                    : q.stem;

                  return (
                    <div key={`${q.id}-${idx}`} className="space-y-4">
                      <div className="flex items-center justify-between">
                        <span className="font-label text-xs font-medium text-on-surface-variant bg-surface-container-low px-2.5 py-1 rounded-lg">
                          {q.sourceQuestionLabel ??
                            `${q.sourceSetName} · Q.${String(q.number).padStart(2, '0')}`}
                        </span>
                      </div>

                      <p className="font-headline text-base sm:text-lg text-on-surface leading-relaxed">
                        <span className="font-semibold mr-2 tabular-nums">
                          {displayNum}.
                        </span>
                        {cleanStem}
                      </p>

                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 pl-2 sm:pl-6 font-body text-sm text-on-surface">
                        {letters.map((letter, optIdx) => (
                          <div
                            key={letter}
                            className="p-2.5 rounded-lg bg-surface-container-low/70"
                          >
                            <span className="font-semibold text-primary mr-2">
                              ({letter})
                            </span>
                            <span>{q.options[optIdx] || '[Missing]'}</span>
                          </div>
                        ))}
                        {optionFormat === 'AE' && (
                          <div className="p-2.5 rounded-lg bg-surface-container-low/70">
                            <span className="font-semibold text-primary mr-2">
                              (E)
                            </span>
                            <span>{q.optionE ?? 'None of the above'}</span>
                          </div>
                        )}
                      </div>

                      {includeExplanations && q.explanation && (
                        <div className="mt-3 ml-2 sm:ml-6 p-4 rounded-lg bg-primary-fixed/30 text-sm font-body text-on-surface-variant">
                          <span className="font-label text-xs font-semibold text-primary block mb-1">
                            Answer Explanation
                          </span>
                          <p>{q.explanation}</p>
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

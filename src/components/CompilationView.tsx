import { useEffect, useMemo, useRef, useState } from 'react';
import type {
  CompilationExportFormat,
  CompilationHeaderFooterConfig,
  CompilationNumberingMode,
  CompilationOptionLayout,
  CompilationSnapshot,
  CompilationTitlePageConfig,
  ExtractedQuestion,
  QuestionSet,
} from '../types';
import {
  buildCompiledDocxBlob,
  buildCompiledPdfBlob,
  buildCompiledSections,
  buildCompiledTxtBlob,
  buildCompiledXlsxBlob,
  detectDuplicatesAndSimilarities,
  inferSetSubject,
  inferSetTopic,
  inferSetYear,
  mergeQuestionFields,
  triggerBlobDownload,
  type CompilationExportConfig,
  type DuplicateMatchPair,
} from '../utils/compilationEngine';
import { renderScriptedText } from '../utils/mathText';
import {
  loadCompilationDraft,
  saveCompilationDraft,
} from '../utils/storageEngine';

interface CompilationViewProps {
  questionSets: QuestionSet[];
  reopenedSnapshot?: CompilationSnapshot | null;
  reopenedVersionTick?: number;
  onSaveDocxToDrive: (params: {
    blob: Blob;
    fileName: string;
    totalQs: number;
    sourceCount: number;
    sourceFileNames: string[];
    snapshot: CompilationSnapshot;
  }) => void;
  onSendCompiledToInserter: (
    title: string,
    questions: ExtractedQuestion[],
  ) => void;
  onSaveProjectSnapshot: (params: {
    projectId?: string;
    name: string;
    fileType: CompilationExportFormat;
    totalQs: number;
    sourceCount: number;
    sourceFileNames: string[];
    sizeBytes: number;
    blob?: Blob;
    snapshot: CompilationSnapshot;
    note: string;
  }) => string;
  onToast: (message: string) => void;
}

const DEFAULT_TITLE_PAGE: CompilationTitlePageConfig = {
  enabled: false,
  subtitle: 'Standardized Academic Question Bank',
  institution: 'Alexandria Editorial Studio',
  dateLabel: `Academic Series ${new Date().getFullYear()}`,
  instructions:
    'Read each question carefully. Mathematical notation, tables, and units are preserved from source papers.',
};

const DEFAULT_HEADER_FOOTER: CompilationHeaderFooterConfig = {
  includeHeader: true,
  headerText: 'Combined Science & Mathematics Assessment',
  includeFooter: true,
  footerText: 'Alexandria Studio Compilation',
  includePageNumbers: true,
};

type ConfigTab = 'sets' | 'structure' | 'format';

export function CompilationView({
  questionSets,
  reopenedSnapshot,
  reopenedVersionTick = 0,
  onSaveDocxToDrive,
  onSendCompiledToInserter,
  onSaveProjectSnapshot,
  onToast,
}: CompilationViewProps) {
  const initialDraft = useMemo(
    () => reopenedSnapshot ?? loadCompilationDraft(),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [],
  );

  const defaultCheckedIds = useMemo(() => {
    if (initialDraft?.selectedSetIds?.length) {
      const valid = initialDraft.selectedSetIds.filter((id) =>
        questionSets.some((s) => s.id === id),
      );
      if (valid.length > 0) return valid;
    }
    const preferred = ['set-ap-kinematics', 'set-chem-b', 'set-math-c'];
    const found = preferred.filter((id) =>
      questionSets.some((s) => s.id === id),
    );
    return found.length > 0 ? found : questionSets.map((s) => s.id);
  }, [initialDraft, questionSets]);

  const [activeProjectId, setActiveProjectId] = useState<string | undefined>(
    initialDraft?.projectId,
  );
  const [orderedSetIds, setOrderedSetIds] = useState<string[]>(() =>
    initialDraft?.orderedSetIds?.length
      ? initialDraft.orderedSetIds
      : questionSets.map((s) => s.id),
  );
  const [selectedSetIds, setSelectedSetIds] =
    useState<string[]>(defaultCheckedIds);
  const [deselectedQuestionIds, setDeselectedQuestionIds] = useState<string[]>(
    () => initialDraft?.deselectedQuestionIds ?? [],
  );
  const [customSectionHeadings, setCustomSectionHeadings] = useState<
    Record<string, string>
  >(() => initialDraft?.customSectionHeadings ?? {});
  const [mergedQuestionOverrides, setMergedQuestionOverrides] = useState<
    Record<string, ExtractedQuestion>
  >(() => initialDraft?.mergedQuestionOverrides ?? {});

  // Filters
  const [subjectFilter, setSubjectFilter] = useState<string>(
    initialDraft?.subjectFilter ?? 'All',
  );
  const [topicFilter, setTopicFilter] = useState<string>(
    initialDraft?.topicFilter ?? 'All',
  );
  const [yearFilter, setYearFilter] = useState<string>(
    initialDraft?.yearFilter ?? 'All',
  );
  const [searchQuery, setSearchQuery] = useState('');

  // Document Structure & Formatting
  const [compilationTitle, setCompilationTitle] = useState(
    initialDraft?.title ?? 'Combined Science & Mathematics Assessment',
  );
  const [includeSectionHeadings, setIncludeSectionHeadings] = useState(
    initialDraft?.includeSectionHeadings ?? true,
  );
  const [pageBreaksBetweenSets, setPageBreaksBetweenSets] = useState(
    initialDraft?.pageBreaksBetweenSets ?? false,
  );
  const [includeSourceReferences, setIncludeSourceReferences] = useState(
    initialDraft?.includeSourceReferences ?? true,
  );
  const [numberingMode, setNumberingMode] = useState<CompilationNumberingMode>(
    initialDraft?.numberingMode ?? 'original',
  );
  const [customStartNumber, setCustomStartNumber] = useState<number>(
    initialDraft?.customStartNumber ?? 1,
  );
  const [customNumberPrefix, setCustomNumberPrefix] = useState<string>(
    initialDraft?.customNumberPrefix ?? '',
  );
  const [optionFormat, setOptionFormat] = useState<'ABCD' | 'AE'>(
    initialDraft?.optionFormat ?? 'ABCD',
  );
  const [optionLayout, setOptionLayout] = useState<CompilationOptionLayout>(
    initialDraft?.optionLayout ?? 'two-column',
  );
  const [paragraphSpacingPt, setParagraphSpacingPt] = useState<number>(
    initialDraft?.paragraphSpacingPt ?? 10,
  );
  const [removeHindi, setRemoveHindi] = useState(
    initialDraft?.removeHindi ?? true,
  );
  const [includeExplanations, setIncludeExplanations] = useState(
    initialDraft?.includeExplanations ?? false,
  );
  const [includePassages, setIncludePassages] = useState(
    initialDraft?.includePassages ?? true,
  );
  const [titlePage, setTitlePage] = useState<CompilationTitlePageConfig>(
    initialDraft?.titlePage ?? DEFAULT_TITLE_PAGE,
  );
  const [headerFooter, setHeaderFooter] =
    useState<CompilationHeaderFooterConfig>(
      initialDraft?.headerFooter ?? DEFAULT_HEADER_FOOTER,
    );

  // UI state
  const [configTab, setConfigTab] = useState<ConfigTab>('sets');
  const [isConfigOpen, setIsConfigOpen] = useState(false);
  const [previewMode, setPreviewMode] = useState<'selection' | 'document'>(
    'selection',
  );
  const [dupModalOpen, setDupModalOpen] = useState(false);
  const [dupModalTab, setDupModalTab] = useState<'exact' | 'similar'>('exact');
  const [dismissedPairs, setDismissedPairs] = useState<string[]>([]);
  const [isExportingFormat, setIsExportingFormat] =
    useState<CompilationExportFormat | null>(null);
  const [lastAutoSavedTime, setLastAutoSavedTime] = useState<string | null>(
    null,
  );

  // Sync when reopening a saved Compilation project from History
  const lastReopenedTick = useRef(0);
  useEffect(() => {
    if (!reopenedSnapshot || reopenedVersionTick === lastReopenedTick.current) {
      return;
    }
    lastReopenedTick.current = reopenedVersionTick;
    setActiveProjectId(reopenedSnapshot.projectId);
    setCompilationTitle(reopenedSnapshot.title);
    setOrderedSetIds(reopenedSnapshot.orderedSetIds);
    setSelectedSetIds(reopenedSnapshot.selectedSetIds);
    setDeselectedQuestionIds(reopenedSnapshot.deselectedQuestionIds ?? []);
    setCustomSectionHeadings(reopenedSnapshot.customSectionHeadings ?? {});
    setIncludeSectionHeadings(reopenedSnapshot.includeSectionHeadings ?? true);
    setPageBreaksBetweenSets(reopenedSnapshot.pageBreaksBetweenSets ?? false);
    setIncludeSourceReferences(reopenedSnapshot.includeSourceReferences ?? true);
    setNumberingMode(reopenedSnapshot.numberingMode ?? 'original');
    setCustomStartNumber(reopenedSnapshot.customStartNumber ?? 1);
    setCustomNumberPrefix(reopenedSnapshot.customNumberPrefix ?? '');
    setOptionFormat(reopenedSnapshot.optionFormat ?? 'ABCD');
    setOptionLayout(reopenedSnapshot.optionLayout ?? 'two-column');
    setParagraphSpacingPt(reopenedSnapshot.paragraphSpacingPt ?? 10);
    setRemoveHindi(reopenedSnapshot.removeHindi ?? true);
    setIncludeExplanations(reopenedSnapshot.includeExplanations ?? false);
    setIncludePassages(reopenedSnapshot.includePassages ?? true);
    setTitlePage(reopenedSnapshot.titlePage ?? DEFAULT_TITLE_PAGE);
    setHeaderFooter(reopenedSnapshot.headerFooter ?? DEFAULT_HEADER_FOOTER);
    setMergedQuestionOverrides(reopenedSnapshot.mergedQuestionOverrides ?? {});
    setSubjectFilter(reopenedSnapshot.subjectFilter ?? 'All');
    setTopicFilter(reopenedSnapshot.topicFilter ?? 'All');
    setYearFilter(reopenedSnapshot.yearFilter ?? 'All');
  }, [reopenedSnapshot, reopenedVersionTick]);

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

  // Derived filter options (subject, topic, year)
  const setMetaList = useMemo(
    () =>
      fullOrderedSets.map((set) => ({
        set,
        subject: inferSetSubject(set),
        topic: inferSetTopic(set),
        year: inferSetYear(set),
      })),
    [fullOrderedSets],
  );

  const availableSubjects = useMemo(
    () => Array.from(new Set(setMetaList.map((m) => m.subject))).sort(),
    [setMetaList],
  );
  const availableTopics = useMemo(
    () =>
      Array.from(
        new Set(
          setMetaList
            .filter(
              (m) => subjectFilter === 'All' || m.subject === subjectFilter,
            )
            .map((m) => m.topic),
        ),
      ).sort(),
    [setMetaList, subjectFilter],
  );
  const availableYears = useMemo(
    () =>
      Array.from(new Set(setMetaList.map((m) => m.year))).sort((a, b) =>
        b.localeCompare(a),
      ),
    [setMetaList],
  );

  const filteredOrderedSets = useMemo(
    () =>
      setMetaList
        .filter((m) => {
          if (subjectFilter !== 'All' && m.subject !== subjectFilter) {
            return false;
          }
          if (topicFilter !== 'All' && m.topic !== topicFilter) {
            return false;
          }
          if (yearFilter !== 'All' && m.year !== yearFilter) {
            return false;
          }
          return true;
        })
        .map((m) => m.set),
    [setMetaList, subjectFilter, topicFilter, yearFilter],
  );

  const activeSets = useMemo(
    () => filteredOrderedSets.filter((s) => selectedSetIds.includes(s.id)),
    [filteredOrderedSets, selectedSetIds],
  );

  const deselectedKeySet = useMemo(
    () => new Set(deselectedQuestionIds),
    [deselectedQuestionIds],
  );

  const { allCandidateItems, sections, selectedItems } = useMemo(
    () =>
      buildCompiledSections({
        activeSets,
        deselectedKeys: deselectedKeySet,
        customSectionHeadings,
        mergedQuestionOverrides,
        numberingMode,
        customStartNumber,
        customNumberPrefix,
        removeHindi,
      }),
    [
      activeSets,
      deselectedKeySet,
      customSectionHeadings,
      mergedQuestionOverrides,
      numberingMode,
      customStartNumber,
      customNumberPrefix,
      removeHindi,
    ],
  );

  // Bulk duplicate & similarity analysis on currently selected questions
  const duplicateReport = useMemo(() => {
    const raw = detectDuplicatesAndSimilarities(selectedItems);
    const dismissed = new Set(dismissedPairs);
    return {
      ...raw,
      exactMatches: raw.exactMatches.filter((m) => !dismissed.has(m.id)),
      similarMatches: raw.similarMatches.filter((m) => !dismissed.has(m.id)),
    };
  }, [selectedItems, dismissedPairs]);

  // Search filtering for preview
  const visibleSections = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const sourceSections =
      previewMode === 'selection'
        ? activeSets.map((set) => {
            const setItems = allCandidateItems.filter(
              (item) => item.setId === set.id,
            );
            const first = setItems[0];
            return {
              setId: set.id,
              setName: set.name,
              sourceFileName: set.sourceFileName,
              sectionHeading:
                first?.sectionHeading ??
                customSectionHeadings[set.id] ??
                set.name,
              subject: first?.subject ?? inferSetSubject(set),
              topic: first?.topic ?? inferSetTopic(set),
              year: first?.year ?? inferSetYear(set),
              items: setItems,
            };
          })
        : sections;

    if (!q) return sourceSections;
    return sourceSections
      .map((sec) => ({
        ...sec,
        items: sec.items.filter((item) => {
          const hay = `${item.displayNumberLabel} ${item.originalNumber} ${item.question.stem} ${item.question.options.join(' ')} ${item.sourceFileName} ${item.sectionHeading} ${item.subject} ${item.topic} ${item.year} ${item.question.explanation ?? ''}`.toLowerCase();
          return hay.includes(q);
        }),
      }))
      .filter((sec) => sec.items.length > 0);
  }, [
    searchQuery,
    previewMode,
    activeSets,
    allCandidateItems,
    sections,
    customSectionHeadings,
  ]);

  const resolvedTitle =
    compilationTitle.trim() || 'Compiled Question Bank';

  const currentSnapshot: CompilationSnapshot = useMemo(
    () => ({
      projectId: activeProjectId,
      title: resolvedTitle,
      orderedSetIds: fullOrderedSets.map((s) => s.id),
      selectedSetIds,
      deselectedQuestionIds,
      customSectionHeadings,
      includeSectionHeadings,
      pageBreaksBetweenSets,
      includeSourceReferences,
      numberingMode,
      customStartNumber,
      customNumberPrefix,
      optionFormat,
      optionLayout,
      paragraphSpacingPt,
      removeHindi,
      includeExplanations,
      includePassages,
      titlePage,
      headerFooter,
      mergedQuestionOverrides,
      subjectFilter,
      topicFilter,
      yearFilter,
    }),
    [
      activeProjectId,
      resolvedTitle,
      fullOrderedSets,
      selectedSetIds,
      deselectedQuestionIds,
      customSectionHeadings,
      includeSectionHeadings,
      pageBreaksBetweenSets,
      includeSourceReferences,
      numberingMode,
      customStartNumber,
      customNumberPrefix,
      optionFormat,
      optionLayout,
      paragraphSpacingPt,
      removeHindi,
      includeExplanations,
      includePassages,
      titlePage,
      headerFooter,
      mergedQuestionOverrides,
      subjectFilter,
      topicFilter,
      yearFilter,
    ],
  );

  // Automatic debounced draft saving to localStorage
  useEffect(() => {
    const timer = setTimeout(() => {
      const ok = saveCompilationDraft(currentSnapshot);
      if (ok) {
        setLastAutoSavedTime(
          new Date().toLocaleTimeString('en-US', {
            hour: 'numeric',
            minute: '2-digit',
            second: '2-digit',
          }),
        );
      }
    }, 600);
    return () => clearTimeout(timer);
  }, [currentSnapshot]);

  const exportConfig: CompilationExportConfig = useMemo(
    () => ({
      title: resolvedTitle,
      includeSectionHeadings,
      pageBreaksBetweenSets,
      includeSourceReferences,
      numberingMode,
      customStartNumber,
      customNumberPrefix,
      optionFormat,
      optionLayout,
      paragraphSpacingPt,
      removeHindi,
      includeExplanations,
      includePassages,
      titlePage,
      headerFooter,
    }),
    [
      resolvedTitle,
      includeSectionHeadings,
      pageBreaksBetweenSets,
      includeSourceReferences,
      numberingMode,
      customStartNumber,
      customNumberPrefix,
      optionFormat,
      optionLayout,
      paragraphSpacingPt,
      removeHindi,
      includeExplanations,
      includePassages,
      titlePage,
      headerFooter,
    ],
  );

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

  const toggleQuestionSelection = (compositeKey: string) => {
    setDeselectedQuestionIds((prev) =>
      prev.includes(compositeKey)
        ? prev.filter((k) => k !== compositeKey)
        : [...prev, compositeKey],
    );
  };

  const setAllQuestionsInSet = (setId: string, selectAll: boolean) => {
    const keysInSet = allCandidateItems
      .filter((item) => item.setId === setId)
      .map((item) => item.compositeKey);
    if (selectAll) {
      const removeSet = new Set(keysInSet);
      setDeselectedQuestionIds((prev) => prev.filter((k) => !removeSet.has(k)));
    } else {
      setDeselectedQuestionIds((prev) =>
        Array.from(new Set([...prev, ...keysInSet])),
      );
    }
  };

  const handleResolveDuplicate = (
    pair: DuplicateMatchPair,
    action: 'keep-left' | 'keep-right' | 'merge-left' | 'keep-both',
  ) => {
    if (action === 'keep-left') {
      setDeselectedQuestionIds((prev) =>
        prev.includes(pair.rightKey) ? prev : [...prev, pair.rightKey],
      );
      onToast(
        `Kept Q.${pair.left.originalNumber} (${pair.left.sourceFileName}) and deselected duplicate.`,
      );
    } else if (action === 'keep-right') {
      setDeselectedQuestionIds((prev) =>
        prev.includes(pair.leftKey) ? prev : [...prev, pair.leftKey],
      );
      onToast(
        `Kept Q.${pair.right.originalNumber} (${pair.right.sourceFileName}) and deselected duplicate.`,
      );
    } else if (action === 'merge-left') {
      const merged = mergeQuestionFields(pair.left.question, pair.right.question);
      setMergedQuestionOverrides((prev) => ({
        ...prev,
        [pair.leftKey]: merged,
      }));
      setDeselectedQuestionIds((prev) =>
        prev.includes(pair.rightKey) ? prev : [...prev, pair.rightKey],
      );
      onToast(
        `Merged best fields into Q.${pair.left.originalNumber} and removed duplicate entry.`,
      );
    } else {
      setDismissedPairs((prev) =>
        prev.includes(pair.id) ? prev : [...prev, pair.id],
      );
      onToast('Kept both questions in the compilation.');
    }
  };

  const handleAutoDeselectExactDuplicates = () => {
    if (duplicateReport.exactMatches.length === 0) {
      onToast('No exact duplicates remaining.');
      return;
    }
    const toDeselect = new Set<string>();
    for (const match of duplicateReport.exactMatches) {
      if (!toDeselect.has(match.leftKey)) {
        toDeselect.add(match.rightKey);
      }
    }
    setDeselectedQuestionIds((prev) =>
      Array.from(new Set([...prev, ...Array.from(toDeselect)])),
    );
    onToast(
      `Deselected ${toDeselect.size} exact duplicate question${toDeselect.size === 1 ? '' : 's'}.`,
    );
  };

  const makeSafeFileName = (ext: 'docx' | 'pdf' | 'txt' | 'xlsx') => {
    const slug = resolvedTitle
      .replace(/[^a-zA-Z0-9_\- ]+/g, '')
      .trim()
      .replace(/\s+/g, '_');
    return `${slug || 'Compiled_Question_Bank'}.${ext}`;
  };

  const activeSourceFiles = useMemo(
    () => sections.map((s) => s.sourceFileName),
    [sections],
  );

  const handleExport = async (format: CompilationExportFormat) => {
    if (selectedItems.length === 0) {
      onToast('Select at least one question to export.');
      return;
    }
    setIsExportingFormat(format);
    try {
      let blob: Blob;
      let fileName: string;
      if (format === 'DOCX') {
        fileName = makeSafeFileName('docx');
        blob = await buildCompiledDocxBlob(sections, exportConfig);
      } else if (format === 'PDF') {
        fileName = makeSafeFileName('pdf');
        blob = await buildCompiledPdfBlob(sections, exportConfig);
      } else if (format === 'XLSX') {
        fileName = makeSafeFileName('xlsx');
        blob = await buildCompiledXlsxBlob(sections, exportConfig);
      } else {
        fileName = makeSafeFileName('txt');
        blob = buildCompiledTxtBlob(sections, exportConfig);
      }

      triggerBlobDownload(blob, fileName);
      const savedId = onSaveProjectSnapshot({
        projectId: activeProjectId,
        name: fileName,
        fileType: format,
        totalQs: selectedItems.length,
        sourceCount: sections.length,
        sourceFileNames: activeSourceFiles,
        sizeBytes: blob.size,
        blob,
        snapshot: currentSnapshot,
        note: `Exported ${format} (${selectedItems.length} Qs from ${sections.length} set${sections.length === 1 ? '' : 's'})`,
      });
      setActiveProjectId(savedId);
      onToast(
        `Exported ${fileName} (${selectedItems.length} questions · ${(blob.size / 1024).toFixed(1)} KB)`,
      );
    } catch (err) {
      onToast(
        err instanceof Error
          ? `Export failed: ${err.message}`
          : `Unable to export ${format} right now.`,
      );
    } finally {
      setIsExportingFormat(null);
    }
  };

  const handleSaveCompilationProject = () => {
    if (selectedItems.length === 0) {
      onToast('Select at least one question before saving the compilation.');
      return;
    }
    const payloadBytes = new TextEncoder().encode(
      JSON.stringify({ snapshot: currentSnapshot, items: selectedItems }),
    ).length;
    const savedId = onSaveProjectSnapshot({
      projectId: activeProjectId,
      name: makeSafeFileName('docx'),
      fileType: 'DOCX',
      totalQs: selectedItems.length,
      sourceCount: sections.length,
      sourceFileNames: activeSourceFiles,
      sizeBytes: payloadBytes,
      snapshot: currentSnapshot,
      note: activeProjectId
        ? `Updated compilation snapshot (${selectedItems.length} Qs)`
        : `Saved new compilation project (${selectedItems.length} Qs)`,
    });
    setActiveProjectId(savedId);
    onToast(`Saved "${resolvedTitle}" to History with version snapshot`);
  };

  const handleSaveDocxToDrive = async () => {
    if (selectedItems.length === 0) {
      onToast('Select at least one question to save to Google Drive.');
      return;
    }
    setIsExportingFormat('DOCX');
    try {
      const fileName = makeSafeFileName('docx');
      const blob = await buildCompiledDocxBlob(sections, exportConfig);
      onSaveDocxToDrive({
        blob,
        fileName,
        totalQs: selectedItems.length,
        sourceCount: sections.length,
        sourceFileNames: activeSourceFiles,
        snapshot: currentSnapshot,
      });
    } finally {
      setIsExportingFormat(null);
    }
  };

  const handleSendToPpt = () => {
    if (selectedItems.length === 0) {
      onToast('Select at least one question to send to PPT Inserter.');
      return;
    }
    const prepared: ExtractedQuestion[] = selectedItems.map((item) => ({
      ...item.question,
      number: item.compiledNumber,
      sourceFileName: item.sourceFileName,
      sourceQuestionLabel: `${item.sourceFileName} · Original Q.${String(item.originalNumber).padStart(2, '0')}`,
    }));
    onSendCompiledToInserter(resolvedTitle, prepared);
  };

  const letters = ['A', 'B', 'C', 'D'] as const;
  const totalDupAlerts =
    duplicateReport.exactMatches.length + duplicateReport.similarMatches.length;

  return (
    <main className="max-w-7xl mx-auto px-4 sm:px-6 md:px-8 py-5 sm:py-8 w-full">
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 lg:gap-8 items-start">
        {/* Left Sidebar: Collapsible on mobile/tablet, sticky on desktop */}
        <aside className="lg:col-span-4 min-w-0 space-y-4 lg:sticky lg:top-24 no-print">
          {/* Mobile & Tablet Collapsible Trigger */}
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
                  Question Selection, Filters &amp; Layout
                </span>
                <span className="block font-label text-xs text-on-surface-variant tabular-nums truncate">
                  {activeSets.length} set{activeSets.length === 1 ? '' : 's'} ·{' '}
                  {selectedItems.length}/{allCandidateItems.length} Qs selected
                  {totalDupAlerts > 0 ? ` · ${totalDupAlerts} duplicate alert${totalDupAlerts === 1 ? '' : 's'}` : ''}
                </span>
              </div>
            </div>
            <div className="flex items-center gap-1.5 shrink-0 text-primary font-label text-xs font-semibold">
              <span>{isConfigOpen ? 'Hide' : 'Configure'}</span>
              <span
                className={`material-symbols-outlined text-[20px] transition-transform duration-200 ${
                  isConfigOpen ? 'rotate-180' : ''
                }`}
              >
                expand_more
              </span>
            </div>
          </button>

          {/* Config Container */}
          <div
            id="compilation-config-panel"
            className={isConfigOpen ? 'space-y-4' : 'hidden lg:block space-y-4'}
          >
            {/* Sidebar Sub-Navigation Tabs */}
            <div className="grid grid-cols-3 gap-1 p-1 rounded-xl bg-surface-container-low border border-outline-variant/20">
              {(
                [
                  { id: 'sets', label: 'Sets & Filters', icon: 'checklist' },
                  { id: 'structure', label: 'Document', icon: 'article' },
                  { id: 'format', label: 'Formatting', icon: 'format_size' },
                ] as const
              ).map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setConfigTab(tab.id)}
                  className={`min-h-[40px] px-2 py-2 rounded-lg font-label text-xs font-semibold flex items-center justify-center gap-1.5 transition-all cursor-pointer ${
                    configTab === tab.id
                      ? 'bg-surface-container-lowest text-primary shadow-xs'
                      : 'text-on-surface-variant hover:text-on-surface'
                  }`}
                >
                  <span className="material-symbols-outlined text-[15px]">
                    {tab.icon}
                  </span>
                  <span className="truncate">{tab.label}</span>
                </button>
              ))}
            </div>

            {/* TAB 1: Sets, Ordering & Academic Filters */}
            {configTab === 'sets' && (
              <section className="bg-surface-container-low rounded-xl p-4 sm:p-5 border border-outline-variant/20 space-y-4 min-w-0">
                <div className="flex items-center justify-between gap-2">
                  <h2 className="font-headline text-base font-semibold text-on-surface">
                    Select &amp; Order Question Sets
                  </h2>
                  {lastAutoSavedTime && (
                    <span className="font-label text-[11px] text-on-surface-variant tabular-nums">
                      Saved {lastAutoSavedTime}
                    </span>
                  )}
                </div>

                {/* Subject / Topic / Year Filters */}
                <div className="grid grid-cols-1 sm:grid-cols-3 lg:grid-cols-1 xl:grid-cols-3 gap-2">
                  <label className="block space-y-1 min-w-0">
                    <span className="font-label text-[11px] font-medium text-on-surface-variant">
                      Subject
                    </span>
                    <select
                      value={subjectFilter}
                      onChange={(e) => {
                        setSubjectFilter(e.target.value);
                        setTopicFilter('All');
                      }}
                      className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 py-1.5 text-xs font-body text-on-surface focus:border-primary focus:outline-none"
                    >
                      <option value="All">All Subjects</option>
                      {availableSubjects.map((s) => (
                        <option key={s} value={s}>
                          {s}
                        </option>
                      ))}
                    </select>
                  </label>

                  <label className="block space-y-1 min-w-0">
                    <span className="font-label text-[11px] font-medium text-on-surface-variant">
                      Topic
                    </span>
                    <select
                      value={topicFilter}
                      onChange={(e) => setTopicFilter(e.target.value)}
                      className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 py-1.5 text-xs font-body text-on-surface focus:border-primary focus:outline-none"
                    >
                      <option value="All">All Topics</option>
                      {availableTopics.map((t) => (
                        <option key={t} value={t}>
                          {t}
                        </option>
                      ))}
                    </select>
                  </label>

                  <label className="block space-y-1 min-w-0">
                    <span className="font-label text-[11px] font-medium text-on-surface-variant">
                      Year
                    </span>
                    <select
                      value={yearFilter}
                      onChange={(e) => setYearFilter(e.target.value)}
                      className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 py-1.5 text-xs font-body text-on-surface focus:border-primary focus:outline-none"
                    >
                      <option value="All">All Years</option>
                      {availableYears.map((y) => (
                        <option key={y} value={y}>
                          {y}
                        </option>
                      ))}
                    </select>
                  </label>
                </div>

                {(subjectFilter !== 'All' ||
                  topicFilter !== 'All' ||
                  yearFilter !== 'All') && (
                  <button
                    type="button"
                    onClick={() => {
                      setSubjectFilter('All');
                      setTopicFilter('All');
                      setYearFilter('All');
                    }}
                    className="text-xs font-label font-semibold text-primary hover:underline cursor-pointer"
                  >
                    Clear academic filters
                  </button>
                )}

                {/* Ordered Question Sets List */}
                <div className="space-y-2.5 max-h-[360px] overflow-y-auto pr-0.5">
                  {filteredOrderedSets.length === 0 ? (
                    <div className="p-4 rounded-lg bg-surface-container-lowest border border-outline-variant/15 text-center text-xs font-body text-on-surface-variant">
                      No question sets match the active Subject/Topic/Year filter.
                    </div>
                  ) : (
                    filteredOrderedSets.map((set) => {
                      const checked = selectedSetIds.includes(set.id);
                      const fullIdx = fullOrderedSets.findIndex(
                        (s) => s.id === set.id,
                      );
                      const setSubj = inferSetSubject(set);
                      const setYear = inferSetYear(set);
                      const selectedInSet = set.questions.filter(
                        (q, qi) =>
                          !deselectedKeySet.has(
                            `${set.id}::${q.id || `q-${qi}`}`,
                          ),
                      ).length;

                      return (
                        <div
                          key={set.id}
                          className={`rounded-lg p-2.5 sm:p-3 bg-surface-container-lowest border transition-colors space-y-2 ${
                            checked
                              ? 'border-primary/40'
                              : 'border-outline-variant/15 opacity-80'
                          }`}
                        >
                          <div className="flex items-start justify-between gap-2">
                            <label className="flex items-start gap-2.5 min-w-0 cursor-pointer flex-1">
                              <input
                                type="checkbox"
                                checked={checked}
                                onChange={() => toggleSet(set.id)}
                                className="mt-0.5 rounded border-outline-variant text-primary focus:ring-primary/30 h-4 w-4 shrink-0"
                              />
                              <div className="min-w-0">
                                <span className="block font-body text-sm font-semibold text-on-surface truncate">
                                  {set.name}
                                </span>
                                <span className="block font-label text-[11px] text-on-surface-variant truncate">
                                  {set.sourceFileName} · {setSubj} · {setYear}
                                </span>
                                <span className="block font-label text-[11px] text-primary tabular-nums mt-0.5">
                                  {checked
                                    ? `${selectedInSet}/${set.questions.length} questions selected`
                                    : `${set.questions.length} questions`}
                                </span>
                              </div>
                            </label>

                            <div className="flex items-center gap-0.5 shrink-0">
                              <button
                                type="button"
                                onClick={() => moveSet(set.id, -1)}
                                disabled={fullIdx <= 0}
                                aria-label={`Move ${set.name} up`}
                                className="w-8 h-8 rounded-lg flex items-center justify-center text-on-surface-variant hover:text-primary hover:bg-surface-container-low disabled:opacity-30 cursor-pointer"
                              >
                                <span className="material-symbols-outlined text-[16px]">
                                  arrow_upward
                                </span>
                              </button>
                              <button
                                type="button"
                                onClick={() => moveSet(set.id, 1)}
                                disabled={fullIdx >= fullOrderedSets.length - 1}
                                aria-label={`Move ${set.name} down`}
                                className="w-8 h-8 rounded-lg flex items-center justify-center text-on-surface-variant hover:text-primary hover:bg-surface-container-low disabled:opacity-30 cursor-pointer"
                              >
                                <span className="material-symbols-outlined text-[16px]">
                                  arrow_downward
                                </span>
                              </button>
                            </div>
                          </div>

                          {/* Custom Section Heading Input when checked */}
                          {checked && includeSectionHeadings && (
                            <div className="pt-1.5 border-t border-outline-variant/15">
                              <input
                                type="text"
                                value={
                                  customSectionHeadings[set.id] ??
                                  `${setSubj} — ${inferSetTopic(set)}`
                                }
                                onChange={(e) =>
                                  setCustomSectionHeadings((prev) => ({
                                    ...prev,
                                    [set.id]: e.target.value,
                                  }))
                                }
                                placeholder="Custom section heading..."
                                aria-label={`Section heading for ${set.name}`}
                                className="w-full min-h-[34px] rounded-md bg-surface-container-low border border-outline-variant/20 px-2.5 py-1 text-xs font-body text-on-surface focus:border-primary focus:outline-none"
                              />
                            </div>
                          )}
                        </div>
                      );
                    })
                  )}
                </div>

                {/* Duplicate & Similarity Bulk Inspector Box */}
                <div className="pt-3 border-t border-outline-variant/20 space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-label text-xs font-semibold text-on-surface">
                      Bulk Duplicate Inspector
                    </span>
                    <span className="font-label text-xs text-primary font-semibold tabular-nums">
                      {selectedItems.length} / {allCandidateItems.length} Qs
                    </span>
                  </div>

                  <div className="grid grid-cols-2 gap-2">
                    <div className="rounded-lg p-2.5 bg-surface-container-lowest border border-outline-variant/15">
                      <span className="block font-label text-[11px] text-on-surface-variant">
                        Exact Duplicates
                      </span>
                      <span
                        className={`font-headline text-base font-bold tabular-nums ${
                          duplicateReport.exactMatches.length > 0
                            ? 'text-error'
                            : 'text-secondary'
                        }`}
                      >
                        {duplicateReport.exactMatches.length}
                      </span>
                    </div>
                    <div className="rounded-lg p-2.5 bg-surface-container-lowest border border-outline-variant/15">
                      <span className="block font-label text-[11px] text-on-surface-variant">
                        Similar Pairs
                      </span>
                      <span
                        className={`font-headline text-base font-bold tabular-nums ${
                          duplicateReport.similarMatches.length > 0
                            ? 'text-tertiary'
                            : 'text-secondary'
                        }`}
                      >
                        {duplicateReport.similarMatches.length}
                      </span>
                    </div>
                  </div>

                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        setDupModalTab(
                          duplicateReport.exactMatches.length > 0
                            ? 'exact'
                            : 'similar',
                        );
                        setDupModalOpen(true);
                      }}
                      className="flex-1 min-h-[38px] px-3 py-1.5 rounded-lg bg-surface-container-high hover:bg-primary-fixed/40 text-primary font-label text-xs font-semibold flex items-center justify-center gap-1.5 transition-colors cursor-pointer"
                    >
                      <span className="material-symbols-outlined text-[16px]">
                        compare_arrows
                      </span>
                      <span>
                        Compare &amp; Merge ({totalDupAlerts})
                      </span>
                    </button>
                    {duplicateReport.exactMatches.length > 0 && (
                      <button
                        type="button"
                        onClick={handleAutoDeselectExactDuplicates}
                        title="Keep first copy of each exact duplicate"
                        className="min-h-[38px] px-3 py-1.5 rounded-lg bg-error-container/70 text-on-error-container font-label text-xs font-semibold hover:opacity-90 transition-opacity cursor-pointer shrink-0"
                      >
                        Dedupe Exact
                      </button>
                    )}
                  </div>
                </div>
              </section>
            )}

            {/* TAB 2: Document Structure (Title Page, Headers/Footers, Sections, Page Breaks, Numbering) */}
            {configTab === 'structure' && (
              <section className="bg-surface-container-low rounded-xl p-4 sm:p-5 border border-outline-variant/20 space-y-4 min-w-0">
                <h2 className="font-headline text-base font-semibold text-on-surface">
                  Document Structure &amp; Numbering
                </h2>

                {/* Document Title */}
                <div className="space-y-1.5">
                  <label
                    htmlFor="compilation-title"
                    className="block font-label text-xs font-medium text-on-surface-variant"
                  >
                    Compiled Document Title
                  </label>
                  <input
                    id="compilation-title"
                    type="text"
                    value={compilationTitle}
                    onChange={(e) => setCompilationTitle(e.target.value)}
                    placeholder="Compiled Question Bank"
                    className="w-full min-h-[42px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-3 py-2 text-sm font-body text-on-surface focus:border-primary focus:outline-none"
                  />
                </div>

                {/* Question Numbering Mode */}
                <div className="space-y-2">
                  <span className="block font-label text-xs font-medium text-on-surface-variant">
                    Question Numbering
                  </span>
                  <div className="grid grid-cols-3 gap-1 p-1 bg-surface-container rounded-lg">
                    {(
                      [
                        { id: 'original', label: 'Original' },
                        { id: 'sequential', label: 'Sequential' },
                        { id: 'per-set', label: 'Per Set' },
                      ] as const
                    ).map((m) => (
                      <button
                        key={m.id}
                        type="button"
                        onClick={() => setNumberingMode(m.id)}
                        className={`min-h-[36px] px-2 py-1.5 rounded-md font-label text-xs font-medium transition-all cursor-pointer ${
                          numberingMode === m.id
                            ? 'bg-surface-container-lowest text-primary shadow-xs font-semibold'
                            : 'text-on-surface-variant hover:text-on-surface'
                        }`}
                      >
                        {m.label}
                      </button>
                    ))}
                  </div>
                  <div className="grid grid-cols-2 gap-2">
                    <label className="block space-y-1">
                      <span className="font-label text-[11px] text-on-surface-variant">
                        Start Number
                      </span>
                      <input
                        type="number"
                        min={1}
                        max={9999}
                        disabled={numberingMode === 'original'}
                        value={customStartNumber}
                        onChange={(e) =>
                          setCustomStartNumber(
                            Math.max(1, Number(e.target.value) || 1),
                          )
                        }
                        className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 py-1.5 text-xs font-body text-on-surface disabled:opacity-45"
                      />
                    </label>
                    <label className="block space-y-1">
                      <span className="font-label text-[11px] text-on-surface-variant">
                        Number Prefix
                      </span>
                      <input
                        type="text"
                        value={customNumberPrefix}
                        onChange={(e) => setCustomNumberPrefix(e.target.value)}
                        placeholder="e.g. Q. or blank"
                        className="w-full min-h-[38px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 py-1.5 text-xs font-body text-on-surface"
                      />
                    </label>
                  </div>
                </div>

                {/* Structural Toggles */}
                <div className="space-y-2 pt-1 border-t border-outline-variant/15">
                  {[
                    {
                      label: 'Custom Section Headings',
                      checked: includeSectionHeadings,
                      onChange: setIncludeSectionHeadings,
                    },
                    {
                      label: 'Page Breaks Between Question Sets',
                      checked: pageBreaksBetweenSets,
                      onChange: setPageBreaksBetweenSets,
                    },
                    {
                      label: 'Show Source References (File + Q#)',
                      checked: includeSourceReferences,
                      onChange: setIncludeSourceReferences,
                    },
                    {
                      label: 'Include Title Page',
                      checked: titlePage.enabled,
                      onChange: (val: boolean) =>
                        setTitlePage((prev) => ({ ...prev, enabled: val })),
                    },
                  ].map((item) => (
                    <label
                      key={item.label}
                      className="flex items-center justify-between cursor-pointer min-h-[36px] gap-3"
                    >
                      <span className="font-body text-xs sm:text-sm text-on-surface">
                        {item.label}
                      </span>
                      <input
                        type="checkbox"
                        checked={item.checked}
                        onChange={(e) => item.onChange(e.target.checked)}
                        className="sr-only peer"
                      />
                      <div className="relative w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                    </label>
                  ))}
                </div>

                {/* Title Page Fields */}
                {titlePage.enabled && (
                  <div className="p-3 rounded-lg bg-surface-container-lowest border border-outline-variant/20 space-y-2.5">
                    <span className="block font-label text-[11px] font-semibold uppercase tracking-wider text-primary">
                      Title Page Details
                    </span>
                    <input
                      type="text"
                      value={titlePage.subtitle}
                      onChange={(e) =>
                        setTitlePage((p) => ({ ...p, subtitle: e.target.value }))
                      }
                      placeholder="Subtitle / Examination Series"
                      className="w-full min-h-[36px] rounded-md bg-surface-container-low border border-outline-variant/20 px-2.5 py-1.5 text-xs font-body text-on-surface"
                    />
                    <div className="grid grid-cols-2 gap-2">
                      <input
                        type="text"
                        value={titlePage.institution}
                        onChange={(e) =>
                          setTitlePage((p) => ({
                            ...p,
                            institution: e.target.value,
                          }))
                        }
                        placeholder="Institution / Author"
                        className="w-full min-h-[36px] rounded-md bg-surface-container-low border border-outline-variant/20 px-2.5 py-1.5 text-xs font-body text-on-surface"
                      />
                      <input
                        type="text"
                        value={titlePage.dateLabel}
                        onChange={(e) =>
                          setTitlePage((p) => ({
                            ...p,
                            dateLabel: e.target.value,
                          }))
                        }
                        placeholder="Date / Series"
                        className="w-full min-h-[36px] rounded-md bg-surface-container-low border border-outline-variant/20 px-2.5 py-1.5 text-xs font-body text-on-surface"
                      />
                    </div>
                    <textarea
                      rows={2}
                      value={titlePage.instructions}
                      onChange={(e) =>
                        setTitlePage((p) => ({
                          ...p,
                          instructions: e.target.value,
                        }))
                      }
                      placeholder="General exam instructions..."
                      className="w-full rounded-md bg-surface-container-low border border-outline-variant/20 px-2.5 py-1.5 text-xs font-body text-on-surface resize-none"
                    />
                  </div>
                )}

                {/* Headers & Footers */}
                <div className="p-3 rounded-lg bg-surface-container-lowest border border-outline-variant/20 space-y-2.5">
                  <span className="block font-label text-[11px] font-semibold uppercase tracking-wider text-primary">
                    Headers &amp; Footers
                  </span>
                  <div className="space-y-2">
                    <label className="flex items-center gap-2 text-xs font-body text-on-surface cursor-pointer">
                      <input
                        type="checkbox"
                        checked={headerFooter.includeHeader}
                        onChange={(e) =>
                          setHeaderFooter((p) => ({
                            ...p,
                            includeHeader: e.target.checked,
                          }))
                        }
                        className="rounded border-outline-variant text-primary"
                      />
                      <span>Running Header</span>
                    </label>
                    {headerFooter.includeHeader && (
                      <input
                        type="text"
                        value={headerFooter.headerText}
                        onChange={(e) =>
                          setHeaderFooter((p) => ({
                            ...p,
                            headerText: e.target.value,
                          }))
                        }
                        placeholder="Header text..."
                        className="w-full min-h-[36px] rounded-md bg-surface-container-low border border-outline-variant/20 px-2.5 py-1.5 text-xs font-body text-on-surface"
                      />
                    )}

                    <label className="flex items-center gap-2 text-xs font-body text-on-surface cursor-pointer">
                      <input
                        type="checkbox"
                        checked={headerFooter.includeFooter}
                        onChange={(e) =>
                          setHeaderFooter((p) => ({
                            ...p,
                            includeFooter: e.target.checked,
                          }))
                        }
                        className="rounded border-outline-variant text-primary"
                      />
                      <span>Running Footer</span>
                    </label>
                    {headerFooter.includeFooter && (
                      <input
                        type="text"
                        value={headerFooter.footerText}
                        onChange={(e) =>
                          setHeaderFooter((p) => ({
                            ...p,
                            footerText: e.target.value,
                          }))
                        }
                        placeholder="Footer text..."
                        className="w-full min-h-[36px] rounded-md bg-surface-container-low border border-outline-variant/20 px-2.5 py-1.5 text-xs font-body text-on-surface"
                      />
                    )}

                    <label className="flex items-center gap-2 text-xs font-body text-on-surface cursor-pointer">
                      <input
                        type="checkbox"
                        checked={headerFooter.includePageNumbers}
                        onChange={(e) =>
                          setHeaderFooter((p) => ({
                            ...p,
                            includePageNumbers: e.target.checked,
                          }))
                        }
                        className="rounded border-outline-variant text-primary"
                      />
                      <span>Include Page Numbers (Page X of Y)</span>
                    </label>
                  </div>
                </div>
              </section>
            )}

            {/* TAB 3: Formatting & Cleanup */}
            {configTab === 'format' && (
              <section className="bg-surface-container-low rounded-xl p-4 sm:p-5 border border-outline-variant/20 space-y-4 min-w-0">
                <h2 className="font-headline text-base font-semibold text-on-surface">
                  Formatting &amp; Content Cleanup
                </h2>

                {/* Option Format */}
                <div className="space-y-1.5">
                  <span className="block font-label text-xs font-medium text-on-surface-variant">
                    Option Labels
                  </span>
                  <div className="grid grid-cols-2 gap-2 p-1 bg-surface-container rounded-lg">
                    <button
                      type="button"
                      onClick={() => setOptionFormat('ABCD')}
                      className={`min-h-[38px] px-3 py-1.5 rounded-lg text-xs font-label font-medium transition-all cursor-pointer ${
                        optionFormat === 'ABCD'
                          ? 'bg-surface-container-lowest text-primary shadow-sm font-semibold'
                          : 'text-on-surface-variant hover:text-on-surface'
                      }`}
                    >
                      (A) (B) (C) (D)
                    </button>
                    <button
                      type="button"
                      onClick={() => setOptionFormat('AE')}
                      className={`min-h-[38px] px-3 py-1.5 rounded-lg text-xs font-label font-medium transition-all cursor-pointer ${
                        optionFormat === 'AE'
                          ? 'bg-surface-container-lowest text-primary shadow-sm font-semibold'
                          : 'text-on-surface-variant hover:text-on-surface'
                      }`}
                    >
                      (A)–(E)
                    </button>
                  </div>
                </div>

                {/* Option Layout */}
                <div className="space-y-1.5">
                  <span className="block font-label text-xs font-medium text-on-surface-variant">
                    Options Layout
                  </span>
                  <div className="grid grid-cols-2 gap-2 p-1 bg-surface-container rounded-lg">
                    <button
                      type="button"
                      onClick={() => setOptionLayout('two-column')}
                      className={`min-h-[38px] px-3 py-1.5 rounded-lg text-xs font-label font-medium transition-all cursor-pointer ${
                        optionLayout === 'two-column'
                          ? 'bg-surface-container-lowest text-primary shadow-sm font-semibold'
                          : 'text-on-surface-variant hover:text-on-surface'
                      }`}
                    >
                      Two Columns
                    </button>
                    <button
                      type="button"
                      onClick={() => setOptionLayout('stacked')}
                      className={`min-h-[38px] px-3 py-1.5 rounded-lg text-xs font-label font-medium transition-all cursor-pointer ${
                        optionLayout === 'stacked'
                          ? 'bg-surface-container-lowest text-primary shadow-sm font-semibold'
                          : 'text-on-surface-variant hover:text-on-surface'
                      }`}
                    >
                      Stacked List
                    </button>
                  </div>
                </div>

                {/* Paragraph Spacing */}
                <div className="space-y-1.5">
                  <div className="flex items-center justify-between">
                    <span className="font-label text-xs font-medium text-on-surface-variant">
                      Paragraph Spacing
                    </span>
                    <span className="font-label text-xs font-semibold text-primary tabular-nums">
                      {paragraphSpacingPt} pt
                    </span>
                  </div>
                  <input
                    type="range"
                    min={4}
                    max={24}
                    step={2}
                    value={paragraphSpacingPt}
                    onChange={(e) =>
                      setParagraphSpacingPt(Number(e.target.value))
                    }
                    className="w-full accent-primary"
                  />
                </div>

                {/* Content Toggles */}
                <div className="space-y-2 pt-1 border-t border-outline-variant/15">
                  {[
                    {
                      label: 'Remove Hindi Text',
                      checked: removeHindi,
                      onChange: setRemoveHindi,
                    },
                    {
                      label: 'Include Shared Passages',
                      checked: includePassages,
                      onChange: setIncludePassages,
                    },
                    {
                      label: 'Include Answer Explanations',
                      checked: includeExplanations,
                      onChange: setIncludeExplanations,
                    },
                  ].map((item) => (
                    <label
                      key={item.label}
                      className="flex items-center justify-between cursor-pointer min-h-[38px] gap-3"
                    >
                      <span className="font-body text-sm text-on-surface">
                        {item.label}
                      </span>
                      <input
                        type="checkbox"
                        checked={item.checked}
                        onChange={(e) => item.onChange(e.target.checked)}
                        className="sr-only peer"
                      />
                      <div className="relative w-10 h-5 bg-surface-container-highest rounded-full peer peer-checked:bg-primary transition-colors shrink-0 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:bg-surface-container-lowest after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-5" />
                    </label>
                  ))}
                </div>
              </section>
            )}
          </div>

          {/* Export & Project Actions (Always Accessible) */}
          <section className="bg-surface-container-low rounded-xl p-4 border border-outline-variant/20 space-y-2.5">
            <div className="flex items-center justify-between mb-1">
              <span className="font-label text-xs font-semibold text-on-surface uppercase tracking-wider">
                Export Compiled Bank
              </span>
              <span className="font-label text-xs text-primary font-semibold tabular-nums">
                {selectedItems.length} Qs
              </span>
            </div>

            <div className="grid grid-cols-2 gap-2">
              <button
                type="button"
                disabled={isExportingFormat !== null}
                onClick={() => void handleExport('DOCX')}
                className="min-h-[44px] flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl bg-gradient-to-r from-primary to-primary-container text-on-primary font-body text-xs sm:text-sm font-semibold hover:opacity-95 active:scale-[0.99] transition-all cursor-pointer disabled:opacity-60"
              >
                <span className="material-symbols-outlined text-[18px]">
                  description
                </span>
                <span>{isExportingFormat === 'DOCX' ? 'Building...' : 'DOCX'}</span>
              </button>

              <button
                type="button"
                disabled={isExportingFormat !== null}
                onClick={() => void handleExport('PDF')}
                className="min-h-[44px] flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl bg-surface-container-high text-primary font-body text-xs sm:text-sm font-semibold hover:bg-surface-container-highest active:scale-[0.99] transition-all cursor-pointer border border-outline-variant/20 disabled:opacity-60"
              >
                <span className="material-symbols-outlined text-[18px]">
                  picture_as_pdf
                </span>
                <span>{isExportingFormat === 'PDF' ? 'Building...' : 'PDF'}</span>
              </button>

              <button
                type="button"
                disabled={isExportingFormat !== null}
                onClick={() => void handleExport('XLSX')}
                className="min-h-[44px] flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl bg-surface-container-high text-primary font-body text-xs sm:text-sm font-semibold hover:bg-surface-container-highest active:scale-[0.99] transition-all cursor-pointer border border-outline-variant/20 disabled:opacity-60"
              >
                <span className="material-symbols-outlined text-[18px]">
                  table_chart
                </span>
                <span>{isExportingFormat === 'XLSX' ? 'Building...' : 'XLSX'}</span>
              </button>

              <button
                type="button"
                disabled={isExportingFormat !== null}
                onClick={() => void handleExport('TXT')}
                className="min-h-[44px] flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl bg-surface-container-high text-primary font-body text-xs sm:text-sm font-semibold hover:bg-surface-container-highest active:scale-[0.99] transition-all cursor-pointer border border-outline-variant/20 disabled:opacity-60"
              >
                <span className="material-symbols-outlined text-[18px]">
                  text_snippet
                </span>
                <span>{isExportingFormat === 'TXT' ? 'Building...' : 'TXT'}</span>
              </button>
            </div>

            <div className="pt-1 space-y-2">
              <button
                type="button"
                onClick={handleSaveCompilationProject}
                className="w-full min-h-[42px] flex items-center justify-center gap-2 px-4 py-2 rounded-xl bg-surface-container-lowest hover:bg-surface-container-high text-on-surface font-body text-xs sm:text-sm font-semibold transition-all cursor-pointer border border-outline-variant/25"
              >
                <span className="material-symbols-outlined text-[18px] text-secondary">
                  bookmark_added
                </span>
                <span>
                  {activeProjectId
                    ? 'Save New Version to History'
                    : 'Save Compilation Project'}
                </span>
              </button>

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-1 gap-2">
                <button
                  type="button"
                  onClick={handleSendToPpt}
                  className="w-full min-h-[42px] flex items-center justify-center gap-2 px-4 py-2 rounded-xl bg-surface-container-high hover:bg-primary-fixed/50 text-primary font-body text-xs sm:text-sm font-semibold transition-all cursor-pointer border border-primary/25"
                >
                  <span className="material-symbols-outlined text-[18px]">
                    slideshow
                  </span>
                  <span className="truncate">Send to PPT Inserter</span>
                </button>

                <button
                  type="button"
                  disabled={isExportingFormat !== null}
                  onClick={() => void handleSaveDocxToDrive()}
                  className="w-full min-h-[42px] flex items-center justify-center gap-2 px-4 py-2 rounded-xl bg-surface-container-high hover:bg-surface-container-highest text-primary font-body text-xs sm:text-sm font-semibold transition-all cursor-pointer border border-outline-variant/20"
                >
                  <span className="material-symbols-outlined text-[18px]">
                    add_to_drive
                  </span>
                  <span className="truncate">Save DOCX to Google Drive</span>
                </button>
              </div>
            </div>
          </section>
        </aside>

        {/* Right Main Area: Interactive Selection & Final Compilation Preview */}
        <section className="lg:col-span-8 min-w-0 space-y-4">
          {/* Toolbar: Search, Mode Switcher, Duplicate Alert */}
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 bg-surface-container-low rounded-xl p-3.5 border border-outline-variant/15 no-print">
            <div className="relative flex-1 min-w-0">
              <span className="material-symbols-outlined absolute left-3 top-1/2 -translate-y-1/2 text-outline text-[20px]">
                search
              </span>
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search questions, source files, topics, or Q#..."
                className="w-full min-h-[42px] pl-10 pr-4 py-2 rounded-lg bg-surface-container-lowest text-sm font-body text-on-surface placeholder:text-outline border border-outline-variant/20 focus:border-primary focus:outline-none"
              />
            </div>

            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <div className="inline-flex items-center p-1 rounded-lg bg-surface-container border border-outline-variant/20">
                <button
                  type="button"
                  onClick={() => setPreviewMode('selection')}
                  className={`min-h-[34px] px-3 py-1 rounded-md font-label text-xs font-semibold transition-all cursor-pointer ${
                    previewMode === 'selection'
                      ? 'bg-surface-container-lowest text-primary shadow-xs'
                      : 'text-on-surface-variant hover:text-on-surface'
                  }`}
                >
                  Select Qs
                </button>
                <button
                  type="button"
                  onClick={() => setPreviewMode('document')}
                  className={`min-h-[34px] px-3 py-1 rounded-md font-label text-xs font-semibold transition-all cursor-pointer ${
                    previewMode === 'document'
                      ? 'bg-surface-container-lowest text-primary shadow-xs'
                      : 'text-on-surface-variant hover:text-on-surface'
                  }`}
                >
                  Final Preview
                </button>
              </div>

              {totalDupAlerts > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setDupModalTab(
                      duplicateReport.exactMatches.length > 0
                        ? 'exact'
                        : 'similar',
                    );
                    setDupModalOpen(true);
                  }}
                  className="min-h-[38px] px-3 py-1.5 rounded-lg bg-tertiary-fixed/80 text-on-tertiary-fixed font-label text-xs font-semibold inline-flex items-center gap-1.5 hover:opacity-90 cursor-pointer"
                >
                  <span className="material-symbols-outlined text-[16px]">
                    content_copy
                  </span>
                  <span>
                    {duplicateReport.exactMatches.length} Exact ·{' '}
                    {duplicateReport.similarMatches.length} Similar
                  </span>
                </button>
              )}
            </div>
          </div>

          {/* Editorial Document Canvas */}
          <article className="bg-surface-container-lowest rounded-xl p-4 sm:p-8 lg:p-10 space-y-8 border border-outline-variant/15 min-w-0">
            {/* Running Header Bar Preview */}
            {headerFooter.includeHeader && (
              <div className="flex items-center justify-between gap-2 pb-3 border-b border-outline-variant/20 font-label text-xs text-on-surface-variant">
                <span className="uppercase tracking-wider text-[10px] font-semibold text-outline">
                  Running Header
                </span>
                <span className="truncate font-medium">
                  {headerFooter.headerText || resolvedTitle}
                </span>
              </div>
            )}

            {/* Optional Title Page Preview */}
            {titlePage.enabled ? (
              <div className="rounded-xl border border-outline-variant/25 bg-surface-container-low/50 p-6 sm:p-10 text-center space-y-4">
                <p className="font-label text-xs uppercase tracking-[0.2em] text-primary font-semibold">
                  {titlePage.institution || 'ALEXANDRIA EDITORIAL STUDIO'}
                </p>
                <h1 className="font-headline text-2xl sm:text-3xl lg:text-4xl font-bold text-on-surface tracking-tight leading-snug break-words">
                  {resolvedTitle}
                </h1>
                {titlePage.subtitle.trim() && (
                  <p className="font-headline italic text-base sm:text-lg text-on-surface-variant">
                    {titlePage.subtitle}
                  </p>
                )}
                <p className="font-label text-xs text-on-surface-variant tabular-nums">
                  {sections.length} Question Set{sections.length === 1 ? '' : 's'}{' '}
                  · {selectedItems.length} Questions
                  {titlePage.dateLabel.trim() ? ` · ${titlePage.dateLabel}` : ''}
                </p>
                {titlePage.instructions.trim() && (
                  <div className="max-w-xl mx-auto text-left p-4 rounded-lg bg-surface-container-lowest border border-outline-variant/20 text-xs sm:text-sm font-body text-on-surface-variant">
                    <span className="font-semibold text-on-surface">
                      Instructions:{' '}
                    </span>
                    {titlePage.instructions}
                  </div>
                )}
                <div className="pt-3 flex items-center justify-center gap-2 text-[11px] font-label text-outline uppercase tracking-wider">
                  <span className="h-px w-12 bg-outline-variant/40" />
                  <span>Page Break After Title Page</span>
                  <span className="h-px w-12 bg-outline-variant/40" />
                </div>
              </div>
            ) : (
              <header className="space-y-2 pb-5 bg-surface-container-low/60 -mx-1 sm:-mx-3 px-4 sm:px-6 py-4 sm:py-5 rounded-xl">
                <div className="flex items-center justify-between gap-2 flex-wrap">
                  <span className="font-label text-xs uppercase tracking-wider text-tertiary font-semibold">
                    Archival Compilation ·{' '}
                    {numberingMode === 'original'
                      ? 'Original Numbering'
                      : numberingMode === 'sequential'
                        ? `Sequential from ${customStartNumber}`
                        : `Per-Set Reset from ${customStartNumber}`}
                  </span>
                  <span className="font-label text-xs text-on-surface-variant tabular-nums">
                    {sections.length} Set{sections.length === 1 ? '' : 's'} ·{' '}
                    {selectedItems.length} Selected Q
                    {selectedItems.length === 1 ? '' : 's'}
                  </span>
                </div>
                <h1 className="font-headline text-xl sm:text-2xl lg:text-3xl font-bold text-on-surface tracking-tight leading-snug break-words">
                  {resolvedTitle}
                </h1>
                <p className="font-body text-xs sm:text-sm text-on-surface-variant leading-relaxed">
                  Preserves mathematical notation, tables, diagram references,
                  options layout, and source provenance across DOCX, PDF, XLSX,
                  and TXT exports.
                </p>
              </header>
            )}

            {/* Sections & Questions */}
            {visibleSections.length === 0 ? (
              <div className="py-12 text-center space-y-2">
                <span className="material-symbols-outlined text-4xl text-outline">
                  search_off
                </span>
                <p className="font-headline text-lg font-semibold text-on-surface">
                  No questions in current view
                </p>
                <p className="font-body text-sm text-on-surface-variant">
                  Select one or more question sets or clear your search/academic
                  filters.
                </p>
              </div>
            ) : (
              <div className="space-y-8">
                {visibleSections.map((sec, secIdx) => {
                  let lastPassageId: string | undefined;
                  const selectedInSec = sec.items.filter(
                    (it) => !deselectedKeySet.has(it.compositeKey),
                  ).length;

                  return (
                    <div
                      key={sec.setId}
                      className={`space-y-6 ${
                        pageBreaksBetweenSets && secIdx > 0
                          ? 'print-page-break'
                          : ''
                      }`}
                    >
                      {/* Visual Page Break Divider between sets */}
                      {pageBreaksBetweenSets && secIdx > 0 && (
                        <div className="flex items-center gap-3 py-1 text-[11px] font-label uppercase tracking-wider text-primary no-print">
                          <span className="h-px flex-1 border-t border-dashed border-primary/40" />
                          <span className="px-2.5 py-0.5 rounded bg-primary-fixed/40 text-primary font-semibold">
                            Page Break Before Next Set
                          </span>
                          <span className="h-px flex-1 border-t border-dashed border-primary/40" />
                        </div>
                      )}

                      {/* Section Heading Header */}
                      {(includeSectionHeadings || previewMode === 'selection') && (
                        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 pb-3 border-b border-outline-variant/25">
                          <div className="min-w-0">
                            {includeSectionHeadings && (
                              <h2 className="font-headline text-lg sm:text-xl font-bold text-primary break-words">
                                {sec.sectionHeading}
                              </h2>
                            )}
                            {includeSourceReferences && (
                              <p className="font-label text-xs text-on-surface-variant mt-0.5">
                                Source: <span className="font-medium text-on-surface">{sec.sourceFileName}</span> · {sec.subject} · {sec.topic} · {sec.year}
                              </p>
                            )}
                          </div>

                          {previewMode === 'selection' && (
                            <div className="flex items-center gap-2 shrink-0 no-print">
                              <span className="font-label text-xs text-on-surface-variant tabular-nums">
                                {selectedInSec}/{sec.items.length} included
                              </span>
                              <button
                                type="button"
                                onClick={() =>
                                  setAllQuestionsInSet(
                                    sec.setId,
                                    selectedInSec < sec.items.length,
                                  )
                                }
                                className="min-h-[32px] px-2.5 py-1 rounded-md bg-surface-container-high text-primary font-label text-xs font-semibold hover:bg-primary-fixed/40 cursor-pointer"
                              >
                                {selectedInSec < sec.items.length
                                  ? 'Select All'
                                  : 'Deselect All'}
                              </button>
                            </div>
                          )}
                        </div>
                      )}

                      {/* Questions inside this Section */}
                      <div
                        style={{
                          display: 'flex',
                          flexDirection: 'column',
                          gap: `${Math.max(16, paragraphSpacingPt * 2.2)}px`,
                        }}
                      >
                        {sec.items.map((item) => {
                          const q = item.question;
                          const isSelected = !deselectedKeySet.has(
                            item.compositeKey,
                          );
                          const isExactDup = duplicateReport.exactKeySet.has(
                            item.compositeKey,
                          );
                          const isSimilarDup =
                            !isExactDup &&
                            duplicateReport.similarKeySet.has(
                              item.compositeKey,
                            );

                          const showPassage =
                            includePassages &&
                            Boolean(q.passageText) &&
                            q.passageId !== lastPassageId;
                          if (showPassage) lastPassageId = q.passageId;

                          return (
                            <div
                              key={item.compositeKey}
                              className={`rounded-xl transition-all min-w-0 ${
                                previewMode === 'selection'
                                  ? isSelected
                                    ? 'p-4 bg-surface-container-low/40 border border-outline-variant/20'
                                    : 'p-4 bg-surface-container-low/20 border border-dashed border-outline-variant/25 opacity-55'
                                  : 'py-1'
                              }`}
                            >
                              {/* Shared Passage Block */}
                              {showPassage && q.passageText && (
                                <div className="mb-3.5 p-3.5 rounded-lg bg-primary-fixed/20 border-l-3 border-primary text-xs sm:text-sm font-body text-on-surface-variant">
                                  <span className="font-label text-xs font-semibold text-primary block mb-1">
                                    {q.passageTitle || 'Shared Passage'}
                                  </span>
                                  <p className="italic leading-relaxed">
                                    {renderScriptedText(q.passageText)}
                                  </p>
                                </div>
                              )}

                              {/* Question Meta Row (Selection Checkbox + Source Ref + Dup Badges) */}
                              {(previewMode === 'selection' ||
                                includeSourceReferences) && (
                                <div className="flex flex-wrap items-center justify-between gap-2 mb-2.5">
                                  <div className="flex flex-wrap items-center gap-2 min-w-0">
                                    {previewMode === 'selection' && (
                                      <label className="inline-flex items-center gap-2 cursor-pointer no-print">
                                        <input
                                          type="checkbox"
                                          checked={isSelected}
                                          onChange={() =>
                                            toggleQuestionSelection(
                                              item.compositeKey,
                                            )
                                          }
                                          className="rounded border-outline-variant text-primary h-4 w-4"
                                        />
                                        <span className="font-label text-xs font-semibold text-on-surface">
                                          {isSelected ? 'Included' : 'Excluded'}
                                        </span>
                                      </label>
                                    )}

                                    {includeSourceReferences && (
                                      <span className="font-label text-xs font-medium text-on-surface-variant bg-surface-container-low px-2.5 py-0.5 rounded-md border border-outline-variant/15 truncate max-w-full">
                                        {item.sourceFileName} · Original Q.
                                        {String(item.originalNumber).padStart(
                                          2,
                                          '0',
                                        )}
                                        {q.marks ? ` · ${q.marks}` : ''}
                                      </span>
                                    )}
                                  </div>

                                  {previewMode === 'selection' &&
                                    isSelected &&
                                    (isExactDup || isSimilarDup) && (
                                      <button
                                        type="button"
                                        onClick={() => {
                                          setDupModalTab(
                                            isExactDup ? 'exact' : 'similar',
                                          );
                                          setDupModalOpen(true);
                                        }}
                                        className={`px-2 py-0.5 rounded font-label text-[11px] font-semibold cursor-pointer no-print ${
                                          isExactDup
                                            ? 'bg-error-container text-on-error-container'
                                            : 'bg-tertiary-fixed text-on-tertiary-fixed'
                                        }`}
                                      >
                                        {isExactDup
                                          ? 'Exact Duplicate · Compare'
                                          : 'Similar Question · Compare'}
                                      </button>
                                    )}
                                </div>
                              )}

                              {/* Question Stem */}
                              <p className="font-headline text-base sm:text-lg text-on-surface leading-relaxed break-words">
                                <span className="font-semibold mr-2 tabular-nums text-primary">
                                  {isSelected
                                    ? item.displayNumberLabel
                                    : `[Q.${item.originalNumber}]`}
                                </span>
                                {renderScriptedText(q.stem)}
                              </p>

                              {/* Embedded Image or Diagram Note */}
                              {q.diagramImageDataUrl ? (
                                <div className="my-3 pl-0 sm:pl-6">
                                  <img
                                    src={q.diagramImageDataUrl}
                                    alt={q.diagramNote || 'Question diagram'}
                                    className="max-h-56 rounded-lg border border-outline-variant/25 object-contain bg-white"
                                  />
                                </div>
                              ) : (
                                (q.hasDiagram || q.diagramNote) && (
                                  <div className="my-2.5 sm:ml-6 px-3 py-2 rounded-lg bg-surface-container-low border border-outline-variant/20 text-xs font-body italic text-on-surface-variant flex items-center gap-2">
                                    <span className="material-symbols-outlined text-[16px] text-primary">
                                      image
                                    </span>
                                    <span>
                                      {q.diagramNote ||
                                        'Diagram referenced in source paper'}
                                    </span>
                                  </div>
                                )
                              )}

                              {/* Embedded Table */}
                              {q.tableData && q.tableData.length > 0 && (
                                <div className="my-3 sm:ml-6 overflow-x-auto">
                                  <table className="w-full text-xs sm:text-sm font-body border-collapse border border-outline-variant/30 rounded-lg overflow-hidden">
                                    <tbody>
                                      {q.tableData.map((row, rIdx) => (
                                        <tr
                                          key={rIdx}
                                          className={
                                            rIdx === 0
                                              ? 'bg-surface-container-high font-semibold'
                                              : 'bg-surface-container-lowest'
                                          }
                                        >
                                          {row.map((cell, cIdx) => (
                                            <td
                                              key={cIdx}
                                              className="border border-outline-variant/25 px-3 py-1.5 text-on-surface"
                                            >
                                              {renderScriptedText(cell)}
                                            </td>
                                          ))}
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                </div>
                              )}

                              {/* Options Grid or Stacked */}
                              <div
                                className={`mt-3 grid gap-2.5 pl-0 sm:pl-6 font-body text-sm text-on-surface ${
                                  optionLayout === 'two-column'
                                    ? 'grid-cols-1 sm:grid-cols-2'
                                    : 'grid-cols-1'
                                }`}
                              >
                                {letters.map((letter, optIdx) => (
                                  <div
                                    key={letter}
                                    className="p-2.5 sm:p-3 rounded-lg bg-surface-container-low/70 min-w-0 break-words"
                                  >
                                    <span className="font-semibold text-primary mr-2">
                                      ({letter})
                                    </span>
                                    <span>
                                      {renderScriptedText(
                                        q.options[optIdx] || '[Missing]',
                                      )}
                                    </span>
                                  </div>
                                ))}
                                {optionFormat === 'AE' && (
                                  <div className="p-2.5 sm:p-3 rounded-lg bg-surface-container-low/70 min-w-0 break-words">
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

                              {/* Explanation */}
                              {includeExplanations && q.explanation && (
                                <div className="mt-3 sm:ml-6 p-3.5 rounded-lg bg-primary-fixed/25 text-xs sm:text-sm font-body text-on-surface-variant break-words">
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
                    </div>
                  );
                })}
              </div>
            )}

            {/* Running Footer Bar Preview */}
            {(headerFooter.includeFooter || headerFooter.includePageNumbers) && (
              <div className="pt-4 mt-6 border-t border-outline-variant/20 flex items-center justify-between gap-2 font-label text-xs text-on-surface-variant">
                <span className="truncate">
                  {headerFooter.includeFooter ? headerFooter.footerText : ''}
                </span>
                {headerFooter.includePageNumbers && (
                  <span className="tabular-nums shrink-0 font-medium">
                    Page 1 of {Math.max(1, sections.length + (titlePage.enabled ? 1 : 0))}
                  </span>
                )}
              </div>
            )}
          </article>
        </section>
      </div>

      {/* Duplicate & Similarity Side-by-Side Comparison Modal */}
      {dupModalOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Compare Duplicate and Similar Questions"
          className="fixed inset-0 z-50 bg-black/65 backdrop-blur-xs flex items-center justify-center p-3 sm:p-6 no-print"
        >
          <div className="bg-surface-container-low border border-outline-variant/30 rounded-2xl w-full max-w-4xl max-h-[88vh] flex flex-col overflow-hidden shadow-2xl">
            <div className="p-4 sm:p-5 border-b border-outline-variant/20 flex items-center justify-between gap-3">
              <div className="min-w-0">
                <h2 className="font-headline text-lg sm:text-xl font-bold text-on-surface">
                  Duplicate &amp; Similarity Comparison
                </h2>
                <p className="font-body text-xs sm:text-sm text-on-surface-variant">
                  Review exact duplicates and similar questions side-by-side
                  before merging or removing.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setDupModalOpen(false)}
                aria-label="Close comparison dialog"
                className="w-9 h-9 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-high cursor-pointer shrink-0"
              >
                <span className="material-symbols-outlined">close</span>
              </button>
            </div>

            {/* Exact vs Similar Tabs */}
            <div className="px-4 sm:px-5 pt-3 pb-2 flex flex-wrap items-center justify-between gap-2 border-b border-outline-variant/15">
              <div className="inline-flex items-center p-1 rounded-lg bg-surface-container">
                <button
                  type="button"
                  onClick={() => setDupModalTab('exact')}
                  className={`min-h-[36px] px-3.5 py-1.5 rounded-md font-label text-xs font-semibold cursor-pointer ${
                    dupModalTab === 'exact'
                      ? 'bg-surface-container-lowest text-error shadow-xs'
                      : 'text-on-surface-variant hover:text-on-surface'
                  }`}
                >
                  Exact Duplicates ({duplicateReport.exactMatches.length})
                </button>
                <button
                  type="button"
                  onClick={() => setDupModalTab('similar')}
                  className={`min-h-[36px] px-3.5 py-1.5 rounded-md font-label text-xs font-semibold cursor-pointer ${
                    dupModalTab === 'similar'
                      ? 'bg-surface-container-lowest text-tertiary shadow-xs'
                      : 'text-on-surface-variant hover:text-on-surface'
                  }`}
                >
                  Similar Questions ({duplicateReport.similarMatches.length})
                </button>
              </div>

              {dupModalTab === 'exact' &&
                duplicateReport.exactMatches.length > 0 && (
                  <button
                    type="button"
                    onClick={handleAutoDeselectExactDuplicates}
                    className="min-h-[36px] px-3 py-1.5 rounded-lg bg-error-container text-on-error-container font-label text-xs font-semibold cursor-pointer"
                  >
                    Auto-Remove All Exact Duplicates
                  </button>
                )}
            </div>

            {/* Pairs List */}
            <div className="flex-1 overflow-y-auto p-4 sm:p-5 space-y-4">
              {(dupModalTab === 'exact'
                ? duplicateReport.exactMatches
                : duplicateReport.similarMatches
              ).length === 0 ? (
                <div className="py-12 text-center space-y-2">
                  <span className="material-symbols-outlined text-4xl text-secondary">
                    verified
                  </span>
                  <p className="font-headline text-base font-semibold text-on-surface">
                    {dupModalTab === 'exact'
                      ? 'No exact duplicate questions detected'
                      : 'No similar question pairs detected'}
                  </p>
                  <p className="font-body text-xs sm:text-sm text-on-surface-variant">
                    All currently selected questions are clean in this category.
                  </p>
                </div>
              ) : (
                (dupModalTab === 'exact'
                  ? duplicateReport.exactMatches
                  : duplicateReport.similarMatches
                ).map((pair) => (
                  <div
                    key={pair.id}
                    className="rounded-xl bg-surface-container-lowest border border-outline-variant/25 p-4 space-y-3"
                  >
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <span
                        className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md font-label text-xs font-semibold ${
                          pair.kind === 'exact'
                            ? 'bg-error-container text-on-error-container'
                            : 'bg-tertiary-fixed text-on-tertiary-fixed'
                        }`}
                      >
                        {pair.kind === 'exact'
                          ? 'Exact Duplicate · 100%'
                          : `Similar · ${pair.similarityPct}%`}
                      </span>
                      <span className="font-label text-xs text-on-surface-variant">
                        {pair.reason}
                      </span>
                    </div>

                    {/* Side-by-side comparison */}
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                      {[
                        { side: 'Left (Primary)', item: pair.left },
                        { side: 'Right (Candidate)', item: pair.right },
                      ].map(({ side, item }) => (
                        <div
                          key={`${pair.id}-${side}`}
                          className="p-3 rounded-lg bg-surface-container-low/70 border border-outline-variant/15 space-y-2 min-w-0"
                        >
                          <div className="flex items-center justify-between gap-2 font-label text-[11px]">
                            <span className="font-semibold text-primary">
                              {side}
                            </span>
                            <span className="text-on-surface-variant truncate">
                              {item.sourceFileName} · Q.{item.originalNumber}
                            </span>
                          </div>
                          <p className="font-headline text-sm text-on-surface leading-snug break-words">
                            {renderScriptedText(item.question.stem)}
                          </p>
                          <div className="space-y-1 font-body text-xs text-on-surface-variant">
                            {letters.map((l, idx) => (
                              <div key={l} className="truncate">
                                <span className="font-semibold text-primary mr-1">
                                  ({l})
                                </span>
                                {item.question.options[idx] || '[Missing]'}
                              </div>
                            ))}
                          </div>
                          {item.question.explanation && (
                            <p className="text-[11px] font-label text-secondary">
                              Includes answer explanation
                            </p>
                          )}
                        </div>
                      ))}
                    </div>

                    {/* Merge / Keep Action Buttons */}
                    <div className="flex flex-wrap items-center gap-2 pt-1">
                      <button
                        type="button"
                        onClick={() =>
                          handleResolveDuplicate(pair, 'merge-left')
                        }
                        className="min-h-[36px] px-3 py-1.5 rounded-lg bg-primary text-on-primary font-label text-xs font-semibold hover:opacity-90 cursor-pointer"
                      >
                        Merge Best Fields
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          handleResolveDuplicate(pair, 'keep-left')
                        }
                        className="min-h-[36px] px-3 py-1.5 rounded-lg bg-surface-container-high text-on-surface font-label text-xs font-semibold hover:bg-surface-container-highest cursor-pointer"
                      >
                        Keep Left Only
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          handleResolveDuplicate(pair, 'keep-right')
                        }
                        className="min-h-[36px] px-3 py-1.5 rounded-lg bg-surface-container-high text-on-surface font-label text-xs font-semibold hover:bg-surface-container-highest cursor-pointer"
                      >
                        Keep Right Only
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          handleResolveDuplicate(pair, 'keep-both')
                        }
                        className="min-h-[36px] px-3 py-1.5 rounded-lg border border-outline-variant/25 text-on-surface-variant font-label text-xs font-medium hover:text-on-surface cursor-pointer"
                      >
                        Keep Both
                      </button>
                    </div>
                  </div>
                ))
              )}
            </div>
          </div>
        </div>
      )}
    </main>
  );
}

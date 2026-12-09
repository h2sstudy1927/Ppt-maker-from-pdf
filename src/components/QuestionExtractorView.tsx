import { useMemo, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import type {
  ExtractedQuestion,
  ExtractionOptions,
  ExtractionProgressInfo,
  QualityFlagType,
  QuestionType,
  QueuedDocument,
} from '../types';
import {
  analyzeQuestionQuality,
  parseUploadedQuestionFile,
  reparseQuestionPages,
  reparseQuestionText,
} from '../utils/documentEngine';
import { buildApiUrl, hasBackendApi } from '../utils/apiConfig';
import { renderScriptedText } from '../utils/mathText';
import {
  ALL_QUESTION_TYPES,
  QUALITY_FLAG_LABELS,
  QUESTION_TYPE_LABELS,
} from '../utils/questionParser';
import { GoogleSignInButton } from './GoogleSignInButton';

const ALLOWED_DOC_EXTENSIONS = new Set(['PDF', 'DOCX', 'TXT']);
const MAX_UPLOAD_BYTES = 50 * 1024 * 1024; // 50 MB

interface QuestionExtractorViewProps {
  queuedDocs: QueuedDocument[];
  onAddQueuedDoc: (doc: QueuedDocument) => void;
  onUpdateQueuedDoc: (id: string, patch: Partial<QueuedDocument>) => void;
  activeDocId: string;
  onSelectActiveDoc: (id: string) => void;
  questions: ExtractedQuestion[];
  onUpdateQuestions: (questions: ExtractedQuestion[]) => void;
  onSaveSet: (
    setName: string,
    docName: string,
    questions: ExtractedQuestion[],
  ) => void;
  onSendToInserter: (questions: ExtractedQuestion[]) => void;
  onOpenDriveImport: () => void;
  driveUser: User | null;
  hasDriveToken: boolean;
  isSigningIn: boolean;
  onDriveSignIn: () => void;
  onDriveLogout: () => void;
  onToast: (message: string) => void;
}

type ConfidenceFilter =
  | 'all'
  | 'high'
  | 'medium'
  | 'low'
  | 'unverified'
  | 'verified';

type QcFilter = 'all' | 'low-conf' | 'verified' | QualityFlagType;

const STAGE_BADGE_LABELS: Record<ExtractionProgressInfo['stage'], string> = {
  idle: 'Idle',
  'reading-file': 'Reading File',
  'extracting-pages': 'Extracting Pages',
  'detecting-boundaries': 'Boundary Detection',
  'analyzing-math': 'Math & Tables',
  'running-qc': 'Quality Control',
  completed: 'Completed',
  failed: 'Failed',
};

function renderHighlightedPageText(
  pageText: string,
  selectedQuestion: ExtractedQuestion | null,
) {
  if (!pageText) return null;
  if (!selectedQuestion) {
    return <span>{pageText}</span>;
  }

  // Try matching the exact first 42 chars of the selected question's stem or snippet
  const probeCandidates = [
    selectedQuestion.stem.split('\n')[0]?.trim().slice(0, 48),
    selectedQuestion.sourceSnippet?.split('\n')[0]?.trim().slice(0, 48),
  ].filter((p): p is string => Boolean(p && p.length >= 10));

  for (const probe of probeCandidates) {
    const idx = pageText.toLowerCase().indexOf(probe.toLowerCase());
    if (idx >= 0) {
      // Highlight from the start of that line through ~260 chars or next double-newline
      const lineStart = Math.max(0, pageText.lastIndexOf('\n', idx) + 1);
      const blockEndCandidate = pageText.indexOf('\n\n', idx + probe.length);
      const highlightEnd =
        blockEndCandidate > idx
          ? Math.min(blockEndCandidate, idx + 360)
          : Math.min(pageText.length, idx + 280);

      return (
        <>
          <span>{pageText.slice(0, lineStart)}</span>
          <mark className="bg-primary/25 text-on-surface rounded px-1 py-0.5 ring-1 ring-primary/50">
            {pageText.slice(lineStart, highlightEnd)}
          </mark>
          <span>{pageText.slice(highlightEnd)}</span>
        </>
      );
    }
  }

  return <span>{pageText}</span>;
}

export function QuestionExtractorView({
  queuedDocs,
  onAddQueuedDoc,
  onUpdateQueuedDoc,
  activeDocId,
  onSelectActiveDoc,
  questions,
  onUpdateQuestions,
  onSaveSet,
  onSendToInserter,
  onOpenDriveImport,
  driveUser,
  hasDriveToken,
  isSigningIn,
  onDriveSignIn,
  onDriveLogout,
  onToast,
}: QuestionExtractorViewProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [isExtracting, setIsExtracting] = useState(false);
  const [isRunningVisionOcr, setIsRunningVisionOcr] = useState(false);
  const [progressInfo, setProgressInfo] =
    useState<ExtractionProgressInfo | null>(null);
  const [currentPage, setCurrentPage] = useState(1);
  const [sourceViewMode, setSourceViewMode] = useState<'visual' | 'text'>(
    'visual',
  );
  const [mobilePane, setMobilePane] = useState<'source' | 'questions'>(
    'questions',
  );
  const [showPasteBox, setShowPasteBox] = useState(false);
  const [pasteTitle, setPasteTitle] = useState('Pasted_Exam_Questions.txt');
  const [pasteContent, setPasteContent] = useState('');
  const [options, setOptions] = useState<ExtractionOptions>({
    excludeHindi: true,
    ignoreHandwritten: true,
    preserveMath: true,
    detectPassages: true,
  });

  // Source Verification & Selection
  const [selectedQuestionId, setSelectedQuestionId] = useState<string | null>(
    questions[0]?.id ?? null,
  );
  const [showSourceCompare, setShowSourceCompare] = useState(false);

  // Search, Filters & Quality Control
  const [searchQuery, setSearchQuery] = useState('');
  const [confidenceFilter, setConfidenceFilter] =
    useState<ConfidenceFilter>('all');
  const [typeFilter, setTypeFilter] = useState<'all' | QuestionType>('all');
  const [qcFilter, setQcFilter] = useState<QcFilter>('all');

  // Bulk Editing & Deleted Trash
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [showBulkEditPanel, setShowBulkEditPanel] = useState(false);
  const [bulkType, setBulkType] = useState<'' | QuestionType>('');
  const [bulkMarks, setBulkMarks] = useState('');
  const [bulkPassageTitle, setBulkPassageTitle] = useState('');
  const [bulkPassageText, setBulkPassageText] = useState('');
  const [bulkFind, setBulkFind] = useState('');
  const [bulkReplace, setBulkReplace] = useState('');
  const [renumberStart, setRenumberStart] = useState('1');
  const [deletedQuestions, setDeletedQuestions] = useState<
    Array<{ question: ExtractedQuestion; originalIndex: number }>
  >([]);
  const [showDeletedDrawer, setShowDeletedDrawer] = useState(false);

  const activeDoc =
    queuedDocs.find((d) => d.id === activeDocId) ?? queuedDocs[0];
  const totalPages = Math.max(1, activeDoc?.pageCount ?? 1);
  const clampedPage = Math.max(1, Math.min(currentPage, totalPages));

  // Live QC pass over the current question list (non-destructive: never edits user text)
  const analyzedQuestions = useMemo(
    () => analyzeQuestionQuality(questions),
    [questions],
  );

  const selectedQuestion = useMemo(
    () =>
      analyzedQuestions.find((q) => q.id === selectedQuestionId) ??
      analyzedQuestions[0] ??
      null,
    [analyzedQuestions, selectedQuestionId],
  );

  // QC Statistics
  const qcStats = useMemo(() => {
    let missing = 0;
    let uncertainMath = 0;
    let unreadable = 0;
    let duplicates = 0;
    let unclearNum = 0;
    let diagrams = 0;
    let lowConf = 0;
    let verified = 0;

    for (const q of analyzedQuestions) {
      const flags = q.qualityFlags ?? [];
      if (flags.includes('missing-option')) missing += 1;
      if (flags.includes('uncertain-math')) uncertainMath += 1;
      if (flags.includes('unreadable-text')) unreadable += 1;
      if (flags.includes('duplicate')) duplicates += 1;
      if (flags.includes('unclear-numbering')) unclearNum += 1;
      if (flags.includes('diagram-detected')) diagrams += 1;
      if (q.confidence < 85) lowConf += 1;
      if (q.ocrVerified) verified += 1;
    }

    return {
      missing,
      uncertainMath,
      unreadable,
      duplicates,
      unclearNum,
      diagrams,
      lowConf,
      verified,
      cleanCount: analyzedQuestions.filter(
        (q) =>
          !(q.qualityFlags ?? []).some((f) =>
            [
              'missing-option',
              'uncertain-math',
              'unreadable-text',
              'duplicate',
              'unclear-numbering',
            ].includes(f),
          ),
      ).length,
    };
  }, [analyzedQuestions]);

  // Filtered Questions for display
  const filteredQuestions = useMemo(() => {
    const query = searchQuery.trim().toLowerCase();
    return analyzedQuestions.filter((q) => {
      const flags = q.qualityFlags ?? [];

      if (qcFilter === 'low-conf' && q.confidence >= 85) return false;
      if (qcFilter === 'verified' && !q.ocrVerified) return false;
      if (
        qcFilter !== 'all' &&
        qcFilter !== 'low-conf' &&
        qcFilter !== 'verified' &&
        !flags.includes(qcFilter)
      ) {
        return false;
      }

      if (confidenceFilter === 'high' && q.confidence < 95) return false;
      if (
        confidenceFilter === 'medium' &&
        (q.confidence < 80 || q.confidence >= 95)
      ) {
        return false;
      }
      if (confidenceFilter === 'low' && q.confidence >= 80) return false;
      if (confidenceFilter === 'verified' && !q.ocrVerified) return false;
      if (confidenceFilter === 'unverified' && q.ocrVerified) return false;

      if (typeFilter !== 'all' && (q.questionType ?? 'mcq') !== typeFilter) {
        return false;
      }

      if (query) {
        const hay = [
          `q${q.number}`,
          `question ${q.number}`,
          q.stem,
          ...q.options,
          q.optionE ?? '',
          q.passageTitle ?? '',
          q.passageText ?? '',
          q.numericalAnswer ?? '',
          QUESTION_TYPE_LABELS[q.questionType ?? 'mcq'],
        ]
          .join(' ')
          .toLowerCase();
        if (!hay.includes(query)) return false;
      }

      return true;
    });
  }, [analyzedQuestions, searchQuery, confidenceFilter, typeFilter, qcFilter]);

  const missingQuestion = analyzedQuestions.find((q) =>
    (q.qualityFlags ?? []).includes('missing-option'),
  );

  const commitQuestions = (next: ExtractedQuestion[]) => {
    onUpdateQuestions(analyzeQuestionQuality(next));
  };

  const formatFileSizeLabel = (bytes: number): string => {
    if (bytes >= 1024 * 1024) {
      return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
    }
    return `${Math.max(1, Math.round(bytes / 1024))} KB`;
  };

  const handleSelectQuestionForSource = (
    q: ExtractedQuestion,
    switchToSourceOnMobile = false,
  ) => {
    setSelectedQuestionId(q.id);
    if (q.sourcePage && q.sourcePage >= 1) {
      setCurrentPage(Math.min(totalPages, q.sourcePage));
    }
    if (switchToSourceOnMobile) {
      setMobilePane('source');
    }
  };

  const handleFiles = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    const rawList = Array.from(files);
    const fileList: File[] = [];
    const rejected: string[] = [];

    for (const file of rawList) {
      const ext = file.name.split('.').pop()?.toUpperCase() ?? '';
      if (!ALLOWED_DOC_EXTENSIONS.has(ext)) {
        rejected.push(`${file.name} (unsupported type)`);
        continue;
      }
      if (file.size === 0) {
        rejected.push(`${file.name} (empty file)`);
        continue;
      }
      if (file.size > MAX_UPLOAD_BYTES) {
        rejected.push(`${file.name} (exceeds 50 MB limit)`);
        continue;
      }
      fileList.push(file);
    }

    if (rejected.length > 0) {
      onToast(
        `Skipped invalid file${rejected.length === 1 ? '' : 's'}: ${rejected.slice(0, 2).join(', ')}. Supported: PDF, DOCX, TXT (max 50 MB).`,
      );
    }
    if (fileList.length === 0) return;

    setIsExtracting(true);
    setSelectedIds(new Set());
    setProgressInfo({
      stage: 'reading-file',
      stageLabel: `Opening ${fileList[0].name}`,
      pagesProcessed: 0,
      totalPages: 1,
      questionsDetected: 0,
      failedPages: [],
      percent: 4,
    });

    let lastDocId = activeDocId;
    let lastExtracted: ExtractedQuestion[] = [];
    let lastHadVisualImages = false;

    for (const file of fileList) {
      const ext = file.name.split('.').pop()?.toUpperCase();
      const fileType: 'PDF' | 'DOCX' | 'TXT' =
        ext === 'DOCX' ? 'DOCX' : ext === 'TXT' ? 'TXT' : 'PDF';
      const newId = `doc-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      const sizeStr = formatFileSizeLabel(file.size);

      const newDoc: QueuedDocument = {
        id: newId,
        name: file.name,
        fileType,
        pageCount: 1,
        sizeLabel: `Parsing · ${fileType} · ${sizeStr}`,
        status: 'Processing',
        progress: 4,
      };
      onAddQueuedDoc(newDoc);
      lastDocId = newId;

      try {
        const parsed = await parseUploadedQuestionFile(file, options, (info) => {
          // Never display 100% until stage is truly 'completed'
          const safePercent =
            info.stage === 'completed'
              ? 100
              : Math.min(99, Math.max(1, info.percent));
          const normalized: ExtractionProgressInfo = {
            ...info,
            percent: safePercent,
          };
          setProgressInfo(normalized);
          onUpdateQueuedDoc(newId, {
            pageCount: Math.max(1, info.totalPages),
            progress: safePercent,
            questionsDetected: info.questionsDetected,
            failedPages: info.failedPages,
            extractionStats: normalized,
          });
        });

        lastExtracted = parsed.questions;
        lastHadVisualImages = parsed.pageImages.some(Boolean);

        onUpdateQueuedDoc(newId, {
          pageCount: parsed.pageCount,
          sizeLabel: `${parsed.pageCount} page${parsed.pageCount === 1 ? '' : 's'} · ${parsed.fileType} · ${sizeStr}`,
          status:
            parsed.failedPages.length === parsed.pageCount
              ? 'Failed'
              : 'Completed',
          progress: 100,
          rawTextPreview: parsed.rawTextPreview,
          rawFullText: parsed.rawFullText,
          pageTexts: parsed.pageTexts,
          pageImages: parsed.pageImages,
          failedPages: parsed.failedPages,
          questionsDetected: parsed.questions.length,
          extractionStats: parsed.extractionStats,
        });
      } catch (err) {
        const failedStats: ExtractionProgressInfo = {
          stage: 'failed',
          stageLabel:
            err instanceof Error
              ? err.message
              : `Failed to parse ${file.name}`,
          pagesProcessed: 0,
          totalPages: 1,
          questionsDetected: 0,
          failedPages: [1],
          percent: 0,
        };
        setProgressInfo(failedStats);
        onUpdateQueuedDoc(newId, {
          status: 'Failed',
          progress: 0,
          failedPages: [1],
          extractionStats: failedStats,
        });
        onToast(`Could not parse ${file.name}`);
      }
    }

    setIsExtracting(false);
    onSelectActiveDoc(lastDocId);
    setCurrentPage(1);
    setSourceViewMode(lastHadVisualImages ? 'visual' : 'text');
    if (lastExtracted.length > 0) {
      commitQuestions(lastExtracted);
      setSelectedQuestionId(lastExtracted[0].id);
      onToast(
        `Extracted ${lastExtracted.length} question${lastExtracted.length === 1 ? '' : 's'} from ${fileList[fileList.length - 1].name}`,
      );
    }
  };

  const handleRunExtraction = () => {
    setIsExtracting(true);
    const total = Math.max(1, activeDoc?.pageCount ?? 1);
    setProgressInfo({
      stage: 'detecting-boundaries',
      stageLabel: 'Re-running boundary detection & math rules',
      pagesProcessed: total,
      totalPages: total,
      questionsDetected: questions.length,
      failedPages: activeDoc?.failedPages ?? [],
      percent: 62,
    });

    try {
      if (activeDoc?.pageTexts && activeDoc.pageTexts.some((t) => t.trim())) {
        const reparsed = reparseQuestionPages(
          activeDoc.pageTexts,
          activeDoc.name,
          options,
        );
        commitQuestions(reparsed);
        setSelectedQuestionId(reparsed[0]?.id ?? null);
        const finalStats: ExtractionProgressInfo = {
          stage: 'completed',
          stageLabel: 'Re-extraction & Quality Control complete',
          pagesProcessed: total - (activeDoc.failedPages?.length ?? 0),
          totalPages: total,
          questionsDetected: reparsed.length,
          failedPages: activeDoc.failedPages ?? [],
          percent: 100,
        };
        setProgressInfo(finalStats);
        onUpdateQueuedDoc(activeDoc.id, {
          status: 'Completed',
          progress: 100,
          questionsDetected: reparsed.length,
          extractionStats: finalStats,
        });
        onToast(
          `Re-extracted ${reparsed.length} question${reparsed.length === 1 ? '' : 's'} from ${activeDoc.name}`,
        );
      } else if (activeDoc?.rawFullText && activeDoc.rawFullText.trim()) {
        const reparsed = reparseQuestionText(
          activeDoc.rawFullText,
          activeDoc.name,
          options,
        );
        commitQuestions(reparsed);
        setSelectedQuestionId(reparsed[0]?.id ?? null);
        const finalStats: ExtractionProgressInfo = {
          stage: 'completed',
          stageLabel: 'Re-extraction & Quality Control complete',
          pagesProcessed: total,
          totalPages: total,
          questionsDetected: reparsed.length,
          failedPages: activeDoc.failedPages ?? [],
          percent: 100,
        };
        setProgressInfo(finalStats);
        onUpdateQueuedDoc(activeDoc.id, {
          status: 'Completed',
          progress: 100,
          questionsDetected: reparsed.length,
          extractionStats: finalStats,
        });
        onToast(
          `Re-extracted ${reparsed.length} question${reparsed.length === 1 ? '' : 's'} from ${activeDoc.name}`,
        );
      } else {
        // Apply explicit filters (Hindi / handwritten only) without altering wording
        const cleaned = questions.map((q) => {
          const applyClean = (text: string) => {
            let out = text;
            if (options.excludeHindi) {
              out = out.replace(/[\u0900-\u097F]+/g, ' ');
            }
            if (options.ignoreHandwritten) {
              out = out.replace(
                /\[(?:handwritten|rough work|note)[^\]]*\]/gi,
                ' ',
              );
            }
            return out.replace(/[ \t]+/g, ' ').trim();
          };
          const nextOpts: [string, string, string, string] = [
            applyClean(q.options[0]),
            applyClean(q.options[1]),
            applyClean(q.options[2]),
            applyClean(q.options[3]),
          ];
          return {
            ...q,
            stem: applyClean(q.stem),
            options: nextOpts,
          };
        });
        commitQuestions(cleaned);
        const finalStats: ExtractionProgressInfo = {
          stage: 'completed',
          stageLabel: 'Applied extraction rules & Quality Control',
          pagesProcessed: total,
          totalPages: total,
          questionsDetected: cleaned.length,
          failedPages: activeDoc?.failedPages ?? [],
          percent: 100,
        };
        setProgressInfo(finalStats);
        if (activeDoc) {
          onUpdateQueuedDoc(activeDoc.id, {
            status: 'Completed',
            progress: 100,
            questionsDetected: cleaned.length,
            extractionStats: finalStats,
          });
        }
        onToast(
          `Applied extraction filters to ${cleaned.length} question${cleaned.length === 1 ? '' : 's'}`,
        );
      }
    } finally {
      setIsExtracting(false);
    }
  };

  const handleRunVisionOcrOnCurrentPage = async () => {
    const imgUrl = activeDoc?.pageImages?.[clampedPage - 1];
    if (!activeDoc || !imgUrl) {
      onToast('No rendered page image available for Vision OCR on this page.');
      return;
    }
    if (!hasBackendApi()) {
      onToast(
        'Vision OCR requires the Alexandria backend server (configure VITE_API_BASE_URL for GitHub Pages or run the Node server).',
      );
      return;
    }
    setIsRunningVisionOcr(true);
    try {
      const resp = await fetch(buildApiUrl('/api/ocr-page'), {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          imageDataUrl: imgUrl,
          pageNumber: clampedPage,
          excludeHindi: options.excludeHindi,
          ignoreHandwritten: options.ignoreHandwritten,
          preserveMath: options.preserveMath,
        }),
      });
      const contentType = resp.headers.get('content-type') ?? '';
      if (!contentType.includes('application/json')) {
        throw new Error(
          'Vision OCR requires the Alexandria server backend (unavailable in static GitHub Pages mode).',
        );
      }
      const data = (await resp.json()) as { text?: string; error?: string };
      if (!resp.ok || !data.text) {
        throw new Error(data.error || 'Vision OCR returned empty text.');
      }

      const nextPageTexts = [...(activeDoc.pageTexts ?? [''])];
      while (nextPageTexts.length < clampedPage) nextPageTexts.push('');
      nextPageTexts[clampedPage - 1] = data.text;
      const nextRaw = nextPageTexts.join('\n');

      const reparsed = reparseQuestionPages(
        nextPageTexts,
        activeDoc.name,
        options,
      );
      const nextFailed = (activeDoc.failedPages ?? []).filter(
        (p) => p !== clampedPage,
      );

      onUpdateQueuedDoc(activeDoc.id, {
        pageTexts: nextPageTexts,
        rawFullText: nextRaw,
        rawTextPreview: nextRaw.slice(0, 2400),
        failedPages: nextFailed,
        questionsDetected: reparsed.length,
      });
      commitQuestions(reparsed);
      setSelectedQuestionId(reparsed[0]?.id ?? null);
      onToast(
        `Vision OCR transcribed Page ${clampedPage} verbatim (${reparsed.length} questions detected)`,
      );
    } catch (err) {
      onToast(
        err instanceof Error ? err.message : 'Vision OCR failed on this page.',
      );
    } finally {
      setIsRunningVisionOcr(false);
    }
  };

  const handleParsePastedText = () => {
    const raw = pasteContent.trim();
    if (!raw) {
      onToast('Paste some question text before extracting.');
      return;
    }
    const cleanName = pasteTitle.trim() || 'Pasted_Exam_Questions.txt';
    const lines = raw.split(/\r?\n/);
    const linesPerPage = 36;
    const pageTexts: string[] = [];
    for (let i = 0; i < lines.length; i += linesPerPage) {
      pageTexts.push(lines.slice(i, i + linesPerPage).join('\n'));
    }
    const parsed = reparseQuestionPages(pageTexts, cleanName, options);
    const newId = `doc-paste-${Date.now()}`;
    const sizeKB = Math.max(1, Math.round(new Blob([raw]).size / 1024));
    const stats: ExtractionProgressInfo = {
      stage: 'completed',
      stageLabel: 'Extraction & Quality Control complete',
      pagesProcessed: Math.max(1, pageTexts.length),
      totalPages: Math.max(1, pageTexts.length),
      questionsDetected: parsed.length,
      failedPages: [],
      percent: 100,
    };
    const newDoc: QueuedDocument = {
      id: newId,
      name: cleanName,
      fileType: 'TXT',
      pageCount: Math.max(1, pageTexts.length),
      sizeLabel: `${Math.max(1, pageTexts.length)} page${pageTexts.length === 1 ? '' : 's'} · Pasted · ${sizeKB} KB`,
      status: 'Completed',
      progress: 100,
      rawTextPreview: raw.slice(0, 2400),
      rawFullText: raw,
      pageTexts,
      failedPages: [],
      questionsDetected: parsed.length,
      extractionStats: stats,
    };
    onAddQueuedDoc(newDoc);
    onSelectActiveDoc(newId);
    commitQuestions(parsed);
    setSelectedQuestionId(parsed[0]?.id ?? null);
    setProgressInfo(stats);
    setSourceViewMode('text');
    setCurrentPage(1);
    setShowPasteBox(false);
    setPasteContent('');
    onToast(
      `Extracted ${parsed.length} question${parsed.length === 1 ? '' : 's'} from pasted text`,
    );
  };

  const handleAddQuestion = () => {
    const maxNum = questions.reduce((m, q) => Math.max(m, q.number), 0);
    const nextNum = maxNum + 1;
    const baseName = (activeDoc?.name ?? 'Manual_Set').replace(/\.[^.]+$/, '');
    const newQ: ExtractedQuestion = {
      id: `manual-${Date.now()}-${nextNum}`,
      number: nextNum,
      stem: '',
      options: ['', '', '', ''],
      questionType: 'mcq',
      confidence: 100,
      sourceSetName: baseName,
      sourceQuestionLabel: `${baseName} · Q.${String(nextNum).padStart(2, '0')}`,
      sourcePage: clampedPage,
    };
    commitQuestions([...questions, newQ]);
    setSelectedQuestionId(newQ.id);
    onToast(`Added Question ${nextNum}`);
  };

  const handleDeleteQuestion = (id: string, num: number) => {
    const idx = questions.findIndex((q) => q.id === id);
    if (idx < 0) return;
    const removed = questions[idx];
    setDeletedQuestions((prev) => [
      { question: removed, originalIndex: idx },
      ...prev,
    ]);
    const next = questions.filter((q) => q.id !== id);
    commitQuestions(next);
    setSelectedIds((prev) => {
      const copy = new Set(prev);
      copy.delete(id);
      return copy;
    });
    if (selectedQuestionId === id) {
      setSelectedQuestionId(next[0]?.id ?? null);
    }
    onToast(`Deleted Question ${num} (available in Restore Deleted)`);
  };

  const handleMoveQuestion = (id: string, dir: -1 | 1) => {
    const idx = questions.findIndex((q) => q.id === id);
    if (idx < 0) return;
    const target = idx + dir;
    if (target < 0 || target >= questions.length) return;
    const copy = [...questions];
    [copy[idx], copy[target]] = [copy[target], copy[idx]];
    commitQuestions(copy);
  };

  const updateQuestionField = (
    id: string,
    patch: Partial<ExtractedQuestion>,
  ) => {
    commitQuestions(
      questions.map((q) => (q.id === id ? { ...q, ...patch } : q)),
    );
  };

  const updateOption = (qId: string, optIdx: number, val: string) => {
    commitQuestions(
      questions.map((q) => {
        if (q.id !== qId) return q;
        const nextOpts = [...q.options] as [string, string, string, string];
        nextOpts[optIdx] = val;
        return {
          ...q,
          options: nextOpts,
        };
      }),
    );
  };

  // Bulk Editing Operations
  const toggleSelectOne = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const allFilteredSelected =
    filteredQuestions.length > 0 &&
    filteredQuestions.every((q) => selectedIds.has(q.id));

  const toggleSelectAllFiltered = () => {
    if (allFilteredSelected) {
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const q of filteredQuestions) next.delete(q.id);
        return next;
      });
    } else {
      setSelectedIds((prev) => {
        const next = new Set(prev);
        for (const q of filteredQuestions) next.add(q.id);
        return next;
      });
    }
  };

  const handleBulkMarkVerified = (verified: boolean) => {
    if (selectedIds.size === 0) return;
    commitQuestions(
      questions.map((q) =>
        selectedIds.has(q.id) ? { ...q, ocrVerified: verified } : q,
      ),
    );
    onToast(
      verified
        ? `Marked ${selectedIds.size} question${selectedIds.size === 1 ? '' : 's'} as verified`
        : `Cleared verified status on ${selectedIds.size} question${selectedIds.size === 1 ? '' : 's'}`,
    );
  };

  const handleBulkDelete = () => {
    if (selectedIds.size === 0) return;
    const toRemove: Array<{ question: ExtractedQuestion; originalIndex: number }> =
      [];
    questions.forEach((q, idx) => {
      if (selectedIds.has(q.id)) {
        toRemove.push({ question: q, originalIndex: idx });
      }
    });
    setDeletedQuestions((prev) => [...toRemove.reverse(), ...prev]);
    const remaining = questions.filter((q) => !selectedIds.has(q.id));
    commitQuestions(remaining);
    setSelectedIds(new Set());
    setShowBulkEditPanel(false);
    if (selectedQuestionId && selectedIds.has(selectedQuestionId)) {
      setSelectedQuestionId(remaining[0]?.id ?? null);
    }
    onToast(
      `Deleted ${toRemove.length} question${toRemove.length === 1 ? '' : 's'} — use Restore Deleted to undo`,
    );
  };

  const handleBulkMove = (dir: -1 | 1) => {
    if (selectedIds.size === 0) return;
    const copy = [...questions];
    if (dir === -1) {
      for (let i = 1; i < copy.length; i++) {
        if (selectedIds.has(copy[i].id) && !selectedIds.has(copy[i - 1].id)) {
          [copy[i - 1], copy[i]] = [copy[i], copy[i - 1]];
        }
      }
    } else {
      for (let i = copy.length - 2; i >= 0; i--) {
        if (selectedIds.has(copy[i].id) && !selectedIds.has(copy[i + 1].id)) {
          [copy[i], copy[i + 1]] = [copy[i + 1], copy[i]];
        }
      }
    }
    commitQuestions(copy);
  };

  const handleRenumber = () => {
    const start = Math.max(1, parseInt(renumberStart, 10) || 1);
    const targetIds =
      selectedIds.size > 0 ? selectedIds : new Set(questions.map((q) => q.id));
    let cursor = start;
    const updated = questions.map((q) => {
      if (!targetIds.has(q.id)) return q;
      const num = cursor++;
      return {
        ...q,
        number: num,
        unclearNumbering: false,
        sourceQuestionLabel: `${q.sourceSetName} · Q.${String(num).padStart(2, '0')}`,
      };
    });
    commitQuestions(updated);
    onToast(
      `Renumbered ${targetIds.size} question${targetIds.size === 1 ? '' : 's'} starting from Q.${start}`,
    );
  };

  const handleApplyBulkEdit = () => {
    if (selectedIds.size === 0) return;
    const hasFind = bulkFind.length > 0;
    const updated = questions.map((q) => {
      if (!selectedIds.has(q.id)) return q;
      let nextStem = q.stem;
      let nextOpts: [string, string, string, string] = [...q.options];
      if (hasFind) {
        nextStem = nextStem.split(bulkFind).join(bulkReplace);
        nextOpts = [
          nextOpts[0].split(bulkFind).join(bulkReplace),
          nextOpts[1].split(bulkFind).join(bulkReplace),
          nextOpts[2].split(bulkFind).join(bulkReplace),
          nextOpts[3].split(bulkFind).join(bulkReplace),
        ];
      }
      return {
        ...q,
        stem: nextStem,
        options: nextOpts,
        ...(bulkType ? { questionType: bulkType } : {}),
        ...(bulkMarks.trim() ? { marks: bulkMarks.trim() } : {}),
        ...(bulkPassageTitle.trim() || bulkPassageText.trim()
          ? {
              passageId: `passage-bulk-${Date.now()}`,
              passageTitle: bulkPassageTitle.trim() || 'Shared Passage',
              passageText: bulkPassageText.trim() || q.passageText,
            }
          : {}),
      };
    });
    commitQuestions(updated);
    setBulkType('');
    setBulkMarks('');
    setBulkPassageTitle('');
    setBulkPassageText('');
    setBulkFind('');
    setBulkReplace('');
    setShowBulkEditPanel(false);
    onToast(
      `Updated ${selectedIds.size} selected question${selectedIds.size === 1 ? '' : 's'}`,
    );
  };

  const handleRestoreOneDeleted = (delIndex: number) => {
    const entry = deletedQuestions[delIndex];
    if (!entry) return;
    const copy = [...questions];
    const insertAt = Math.min(entry.originalIndex, copy.length);
    copy.splice(insertAt, 0, entry.question);
    commitQuestions(copy);
    setDeletedQuestions((prev) => prev.filter((_, i) => i !== delIndex));
    onToast(`Restored Question ${entry.question.number}`);
  };

  const handleRestoreAllDeleted = () => {
    if (deletedQuestions.length === 0) return;
    const copy = [...questions];
    const sorted = [...deletedQuestions].sort(
      (a, b) => a.originalIndex - b.originalIndex,
    );
    for (const entry of sorted) {
      const insertAt = Math.min(entry.originalIndex, copy.length);
      copy.splice(insertAt, 0, entry.question);
    }
    commitQuestions(copy);
    setDeletedQuestions([]);
    setShowDeletedDrawer(false);
    onToast(
      `Restored ${sorted.length} deleted question${sorted.length === 1 ? '' : 's'}`,
    );
  };

  const isDefaultJeePaper =
    !activeDoc?.rawTextPreview &&
    !activeDoc?.pageTexts?.length &&
    (activeDoc?.name === 'JEE_Physics_Paper_2024.pdf' || !activeDoc);

  const currentPageRawText =
    activeDoc?.pageTexts && activeDoc.pageTexts.length > 0
      ? activeDoc.pageTexts[clampedPage - 1] ?? ''
      : activeDoc?.rawTextPreview || '';

  const currentPageImage = activeDoc?.pageImages?.[clampedPage - 1] || '';

  // Effective progress snapshot: active extraction or active document's real completed stats
  const effectiveProgress: ExtractionProgressInfo =
    isExtracting && progressInfo
      ? progressInfo
      : activeDoc?.extractionStats ?? {
          stage: activeDoc?.status === 'Failed' ? 'failed' : 'completed',
          stageLabel:
            activeDoc?.status === 'Failed'
              ? 'Extraction failed'
              : 'Extraction & Quality Control complete',
          pagesProcessed:
            totalPages - (activeDoc?.failedPages?.length ?? 0),
          totalPages,
          questionsDetected: analyzedQuestions.length,
          failedPages: activeDoc?.failedPages ?? [],
          percent: activeDoc?.status === 'Completed' ? 100 : activeDoc?.progress ?? 0,
        };

  return (
    <div className="flex-1 w-full max-w-7xl mx-auto px-4 sm:px-6 md:px-8 py-5 sm:py-8 flex flex-col gap-5 sm:gap-6 pb-32 sm:pb-28">
      {/* Page Header */}
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3 sm:gap-4">
        <div className="min-w-0">
          <p className="font-label text-xs text-tertiary font-semibold tracking-wide mb-1">
            Exact Extraction · Math &amp; Structure Verification
          </p>
          <h1 className="font-headline text-2xl sm:text-3xl font-bold text-on-surface tracking-tight">
            Question Extractor
          </h1>
        </div>
        <div className="flex flex-wrap items-center gap-3">
          {hasDriveToken && driveUser ? (
            <div className="flex items-center gap-2.5 font-label text-xs text-on-surface-variant min-w-0">
              <span className="material-symbols-outlined text-base text-secondary shrink-0">
                add_to_drive
              </span>
              <span className="truncate max-w-[180px]">{driveUser.email}</span>
              <span aria-hidden="true">·</span>
              <button
                type="button"
                onClick={onDriveLogout}
                className="text-primary hover:underline font-semibold cursor-pointer whitespace-nowrap py-1.5"
              >
                Sign out
              </button>
            </div>
          ) : (
            <GoogleSignInButton
              onClick={onDriveSignIn}
              loading={isSigningIn}
              compact
            />
          )}
        </div>
      </div>

      {/* Top Section: Multi-File Upload Dropzone + File Queue & Honest Multi-Stage Progress */}
      <section className="grid grid-cols-1 md:grid-cols-12 gap-4 sm:gap-5">
        {/* Dropzone */}
        <div
          onClick={() => fileInputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            void handleFiles(e.dataTransfer.files);
          }}
          className={`md:col-span-5 rounded-xl p-5 sm:p-6 flex flex-col items-center justify-center text-center cursor-pointer transition-colors duration-200 border border-dashed min-w-0 ${
            isDragging
              ? 'bg-primary-fixed/30 border-primary'
              : 'bg-surface-container-lowest hover:bg-surface-container-low border-outline-variant/40'
          }`}
        >
          <div className="w-11 h-11 rounded-full bg-primary-fixed/60 text-primary flex items-center justify-center mb-3">
            <span className="material-symbols-outlined text-2xl">
              upload_file
            </span>
          </div>
          <p className="font-headline text-base font-semibold text-on-surface mb-1">
            Drop examination papers here
          </p>
          <p className="font-body text-xs text-on-surface-variant mb-4">
            Supports PDF, DOCX, TXT, or Google Docs from Drive
          </p>
          <div className="flex flex-wrap items-center justify-center gap-2 w-full">
            <span className="inline-flex items-center justify-center font-label text-xs font-semibold text-primary bg-surface-container-high hover:bg-primary-fixed/70 px-3.5 min-h-[40px] rounded-lg transition-colors whitespace-nowrap">
              Browse Files
            </span>
            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                onOpenDriveImport();
              }}
              className="inline-flex items-center justify-center gap-1.5 font-label text-xs font-semibold text-on-primary bg-primary hover:opacity-95 px-3.5 min-h-[40px] rounded-lg transition-opacity cursor-pointer whitespace-nowrap"
            >
              <span className="material-symbols-outlined text-base">
                add_to_drive
              </span>
              <span>Import from Drive</span>
            </button>
            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                setShowPasteBox((v) => !v);
              }}
              className="inline-flex items-center justify-center gap-1.5 font-label text-xs font-semibold text-on-surface bg-surface-container-high hover:bg-surface-container-highest px-3.5 min-h-[40px] rounded-lg transition-colors cursor-pointer whitespace-nowrap"
            >
              <span className="material-symbols-outlined text-base">
                content_paste
              </span>
              <span>{showPasteBox ? 'Close Paste' : 'Paste Text'}</span>
            </button>
          </div>
          <input
            ref={fileInputRef}
            accept=".pdf,.docx,.txt"
            className="hidden"
            multiple
            type="file"
            onChange={(e) => {
              void handleFiles(e.target.files);
              e.target.value = '';
            }}
          />
        </div>

        {/* Uploaded Files & Honest Extraction Progress Telemetry */}
        <div className="md:col-span-7 bg-surface-container-low rounded-xl p-4 sm:p-6 flex flex-col justify-between gap-4 border border-outline-variant/15 min-w-0">
          <div className="flex items-center justify-between gap-2 flex-wrap">
            <h2 className="font-label text-xs font-semibold text-on-surface-variant uppercase tracking-wider tabular-nums">
              Queued Documents ({queuedDocs.length})
            </h2>
            <span className="font-label text-xs text-primary font-medium truncate">
              Exact Structural OCR · Verbatim Mode
            </span>
          </div>

          <div className="flex flex-col gap-2.5 max-h-36 overflow-y-auto pr-1">
            {queuedDocs.map((doc) => {
              const isSelected = doc.id === activeDoc?.id;
              return (
                <button
                  key={doc.id}
                  type="button"
                  onClick={() => {
                    onSelectActiveDoc(doc.id);
                    setCurrentPage(1);
                    setSourceViewMode(
                      doc.pageImages?.some(Boolean) ? 'visual' : 'text',
                    );
                  }}
                  className={`w-full text-left bg-surface-container-lowest rounded-lg px-4 py-3 flex items-center justify-between gap-3 transition-all cursor-pointer border ${
                    isSelected
                      ? 'border-primary/50 ring-1 ring-primary/20'
                      : 'border-outline-variant/15 hover:border-outline-variant/40'
                  }`}
                >
                  <div className="flex items-center gap-3 min-w-0">
                    <span
                      className={`material-symbols-outlined text-xl shrink-0 ${
                        doc.fileType === 'PDF'
                          ? 'text-primary'
                          : 'text-secondary'
                      }`}
                    >
                      {doc.fileType === 'PDF'
                        ? 'picture_as_pdf'
                        : 'description'}
                    </span>
                    <div className="min-w-0">
                      <p className="font-body text-sm font-medium text-on-surface truncate">
                        {doc.name}
                      </p>
                      <p className="font-label text-xs text-on-surface-variant tabular-nums">
                        {doc.sizeLabel}
                      </p>
                    </div>
                  </div>
                  <span
                    className={`font-label text-xs font-medium px-2.5 py-1 rounded-md shrink-0 ${
                      doc.status === 'Processing'
                        ? 'text-primary bg-primary-fixed/50'
                        : doc.status === 'Failed'
                          ? 'text-on-error-container bg-error-container'
                          : doc.status === 'Completed'
                            ? 'text-on-secondary-fixed bg-secondary-container'
                            : 'text-on-secondary-container bg-surface-container-high'
                    }`}
                  >
                    {doc.status === 'Processing'
                      ? `${Math.min(99, doc.progress)}%`
                      : doc.status}
                  </span>
                </button>
              );
            })}
          </div>

          {/* Honest Multi-Stage Progress Bar & Live Counters */}
          <div className="pt-1 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-x-3 gap-y-1 tabular-nums">
              <div className="flex items-center gap-2 min-w-0">
                <span
                  className={`font-label text-[11px] font-semibold px-2 py-0.5 rounded-md shrink-0 ${
                    effectiveProgress.stage === 'failed'
                      ? 'bg-error-container text-on-error-container'
                      : effectiveProgress.stage === 'completed'
                        ? 'bg-secondary-container text-on-secondary-fixed'
                        : 'bg-primary-fixed/60 text-primary'
                  }`}
                >
                  {STAGE_BADGE_LABELS[effectiveProgress.stage]}
                </span>
                <span className="font-label text-xs font-medium text-on-surface truncate">
                  {effectiveProgress.stageLabel}
                </span>
              </div>
              <span className="font-label text-xs font-bold text-primary shrink-0">
                {effectiveProgress.stage === 'completed'
                  ? '100%'
                  : `${Math.min(99, effectiveProgress.percent)}%`}
              </span>
            </div>

            <div className="w-full h-2 bg-surface-container-highest rounded-full overflow-hidden">
              <div
                className={`h-full rounded-full transition-all duration-300 ${
                  effectiveProgress.stage === 'failed'
                    ? 'bg-error'
                    : 'bg-gradient-to-r from-primary to-primary-container'
                }`}
                style={{
                  width: `${
                    effectiveProgress.stage === 'completed'
                      ? 100
                      : Math.min(99, effectiveProgress.percent)
                  }%`,
                }}
              />
            </div>

            <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-[11px] font-label text-on-surface-variant tabular-nums">
              <span>
                Pages:{' '}
                <strong className="text-on-surface">
                  {effectiveProgress.pagesProcessed}/
                  {effectiveProgress.totalPages}
                </strong>
              </span>
              <span>
                Questions detected:{' '}
                <strong className="text-on-surface">
                  {effectiveProgress.questionsDetected}
                </strong>
              </span>
              <span
                className={
                  effectiveProgress.failedPages.length > 0
                    ? 'text-error font-semibold'
                    : ''
                }
              >
                Failed pages:{' '}
                <strong>
                  {effectiveProgress.failedPages.length > 0
                    ? `${effectiveProgress.failedPages.length} (p.${effectiveProgress.failedPages.join(', ')})`
                    : '0'}
                </strong>
              </span>
            </div>
          </div>
        </div>
      </section>

      {/* Optional Paste Raw Text Drawer */}
      {showPasteBox && (
        <section className="bg-surface-container-low rounded-xl p-4 sm:p-5 border border-primary/30 space-y-3">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div>
              <h2 className="font-headline text-sm font-bold text-on-surface">
                Paste Exam Questions Directly
              </h2>
              <p className="font-body text-xs text-on-surface-variant">
                Supports MCQs, Assertion-Reason, Match the Following, Statements,
                True/False, Numerical, Passages, and pipe tables.
              </p>
            </div>
            <input
              type="text"
              value={pasteTitle}
              onChange={(e) => setPasteTitle(e.target.value)}
              placeholder="Document name (e.g. SSC_Mock_Set.txt)"
              className="rounded-lg bg-surface-container-lowest border border-outline-variant/30 px-3 min-h-[40px] text-xs font-label text-on-surface focus:border-primary focus:ring-0 w-full sm:w-64"
            />
          </div>
          <textarea
            rows={5}
            value={pasteContent}
            onChange={(e) => setPasteContent(e.target.value)}
            placeholder={`1. A six-sided die is rolled 10 times. What is the probability of getting a composite number exactly 3 times?\n(A) 5120/3⁹\n(B) 5120/3¹⁰\n(C) 1165 × 2⁸/3¹⁰\n(D) 1135 × 3⁸/8¹⁰`}
            className="w-full rounded-lg bg-surface-container-lowest border border-outline-variant/25 p-3 text-sm font-body text-on-surface placeholder:text-on-surface-variant/50 focus:border-primary focus:ring-0"
          />
          <div className="flex flex-wrap items-center justify-end gap-2">
            <button
              type="button"
              onClick={() => setShowPasteBox(false)}
              className="px-4 min-h-[42px] rounded-lg bg-surface-container-high text-on-surface-variant font-label text-xs font-semibold hover:text-on-surface cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={handleParsePastedText}
              className="px-4 min-h-[42px] rounded-lg bg-primary text-on-primary font-label text-xs font-semibold hover:opacity-95 cursor-pointer"
            >
              Parse Pasted Questions
            </button>
          </div>
        </section>
      )}

      {/* Extraction Options Bar */}
      <section className="bg-surface-container-low rounded-xl px-4 sm:px-6 py-4 flex flex-col lg:flex-row lg:items-center justify-between gap-4 border border-outline-variant/15">
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:flex lg:flex-wrap items-center gap-x-5 gap-y-2.5">
          {(
            [
              ['excludeHindi', 'Exclude Hindi Text'],
              ['ignoreHandwritten', 'Ignore Handwritten Marks'],
              ['preserveMath', 'Preserve Math & Tables'],
              ['detectPassages', 'Detect Shared Passages'],
            ] as const
          ).map(([key, label]) => (
            <label
              key={key}
              className="flex items-center gap-2.5 cursor-pointer select-none min-h-[36px]"
            >
              <input
                checked={options[key]}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, [key]: e.target.checked }))
                }
                className="w-4 h-4 rounded text-primary focus:ring-primary/30 border-outline-variant bg-surface-container-lowest shrink-0"
                type="checkbox"
              />
              <span className="font-label text-sm text-on-surface">{label}</span>
            </label>
          ))}
        </div>

        <button
          type="button"
          onClick={handleRunExtraction}
          disabled={isExtracting}
          className="w-full lg:w-auto bg-gradient-to-r from-primary to-primary-container text-on-primary font-label text-sm font-semibold px-5 min-h-[44px] rounded-lg flex items-center justify-center gap-2 hover:opacity-95 transition-opacity active:scale-[0.98] cursor-pointer disabled:opacity-60 whitespace-nowrap shrink-0"
        >
          <span className="material-symbols-outlined text-lg">auto_fix_high</span>
          <span>{isExtracting ? 'Extracting...' : 'Extract Questions'}</span>
        </button>
      </section>

      {/* Mobile Workspace Switcher (< 768px): Original PDF vs Extracted Questions */}
      <div
        role="tablist"
        aria-label="Extractor Workspace View"
        className="md:hidden grid grid-cols-2 gap-1.5 p-1 rounded-xl bg-surface-container-low border border-outline-variant/20"
      >
        <button
          type="button"
          role="tab"
          aria-selected={mobilePane === 'source'}
          onClick={() => setMobilePane('source')}
          className={`flex items-center justify-center gap-2 min-h-[44px] px-3 rounded-lg font-label text-xs font-semibold transition-all cursor-pointer whitespace-nowrap ${
            mobilePane === 'source'
              ? 'bg-primary text-on-primary shadow-xs'
              : 'text-on-surface-variant hover:text-on-surface'
          }`}
        >
          <span className="material-symbols-outlined text-[17px]">
            picture_as_pdf
          </span>
          <span>Original PDF</span>
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={mobilePane === 'questions'}
          onClick={() => setMobilePane('questions')}
          className={`flex items-center justify-center gap-2 min-h-[44px] px-3 rounded-lg font-label text-xs font-semibold transition-all cursor-pointer whitespace-nowrap ${
            mobilePane === 'questions'
              ? 'bg-primary text-on-primary shadow-xs'
              : 'text-on-surface-variant hover:text-on-surface'
          }`}
        >
          <span className="material-symbols-outlined text-[17px]">
            fact_check
          </span>
          <span className="tabular-nums">
            Extracted ({analyzedQuestions.length})
          </span>
        </button>
      </div>

      {/* Split-Pane Quality Control & Source Verification Workspace */}
      <section className="grid grid-cols-1 md:grid-cols-12 gap-5 lg:gap-6 items-start">
        {/* Left Pane: Original Source Preview & Verification */}
        <div
          className={`${
            mobilePane === 'source' ? 'flex' : 'hidden md:flex'
          } md:col-span-5 md:sticky md:top-20 bg-surface-container-low rounded-xl p-4 sm:p-5 flex-col gap-3.5 border border-outline-variant/15 min-w-0`}
        >
          <div className="flex items-center justify-between gap-2 flex-wrap">
            <div className="flex items-center gap-2 min-w-0">
              <span className="material-symbols-outlined text-on-surface-variant text-lg shrink-0">
                document_scanner
              </span>
              <h2 className="font-headline text-base font-bold text-on-surface truncate">
                Original Source Preview
              </h2>
            </div>

            <div className="flex items-center gap-1 font-label text-xs text-on-surface-variant bg-surface-container-lowest px-1.5 py-0.5 rounded-lg tabular-nums shrink-0">
              <button
                type="button"
                onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                disabled={clampedPage <= 1}
                className="w-9 h-9 flex items-center justify-center rounded-md hover:text-primary hover:bg-surface-container-low disabled:opacity-40 cursor-pointer"
                aria-label="Previous page"
              >
                <span className="material-symbols-outlined text-base">
                  chevron_left
                </span>
              </button>
              <span className="px-1">
                Page {clampedPage} / {totalPages}
              </span>
              <button
                type="button"
                onClick={() =>
                  setCurrentPage((p) => Math.min(totalPages, p + 1))
                }
                disabled={clampedPage >= totalPages}
                className="w-9 h-9 flex items-center justify-center rounded-md hover:text-primary hover:bg-surface-container-low disabled:opacity-40 cursor-pointer"
                aria-label="Next page"
              >
                <span className="material-symbols-outlined text-base">
                  chevron_right
                </span>
              </button>
            </div>
          </div>

          {/* Source Verification Controls: Visual vs Text Layer + Compare Toggle + Vision OCR */}
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-1.5 flex-wrap">
              {currentPageImage && (
                <div className="inline-flex rounded-lg bg-surface-container-lowest p-0.5 border border-outline-variant/20">
                  <button
                    type="button"
                    onClick={() => setSourceViewMode('visual')}
                    className={`px-2.5 py-1 rounded-md font-label text-[11px] font-semibold cursor-pointer ${
                      sourceViewMode === 'visual'
                        ? 'bg-primary text-on-primary'
                        : 'text-on-surface-variant hover:text-on-surface'
                    }`}
                  >
                    Visual PDF
                  </button>
                  <button
                    type="button"
                    onClick={() => setSourceViewMode('text')}
                    className={`px-2.5 py-1 rounded-md font-label text-[11px] font-semibold cursor-pointer ${
                      sourceViewMode === 'text'
                        ? 'bg-primary text-on-primary'
                        : 'text-on-surface-variant hover:text-on-surface'
                    }`}
                  >
                    Text Layer
                  </button>
                </div>
              )}

              <button
                type="button"
                onClick={() => setShowSourceCompare((v) => !v)}
                className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg font-label text-[11px] font-semibold border cursor-pointer ${
                  showSourceCompare
                    ? 'bg-primary-fixed/50 border-primary/40 text-primary'
                    : 'bg-surface-container-lowest border-outline-variant/20 text-on-surface-variant hover:text-on-surface'
                }`}
              >
                <span className="material-symbols-outlined text-[15px]">
                  compare
                </span>
                <span>Compare Verbatim</span>
              </button>
            </div>

            {currentPageImage && (
              <button
                type="button"
                disabled={isRunningVisionOcr}
                onClick={() => void handleRunVisionOcrOnCurrentPage()}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-tertiary-fixed/40 text-on-tertiary-fixed hover:bg-tertiary-fixed/60 font-label text-[11px] font-semibold cursor-pointer disabled:opacity-50"
              >
                <span className="material-symbols-outlined text-[15px]">
                  document_scanner
                </span>
                <span>
                  {isRunningVisionOcr
                    ? 'Running OCR...'
                    : `Vision OCR · p.${clampedPage}`}
                </span>
              </button>
            )}
          </div>

          {/* Active Selected Question Link Indicator */}
          {selectedQuestion && (
            <div className="flex items-center justify-between gap-2 px-3 py-2 rounded-lg bg-primary-fixed/25 border border-primary/25 font-label text-xs">
              <span className="text-on-surface truncate">
                Verifying{' '}
                <strong className="text-primary">
                  Q.{selectedQuestion.number}
                </strong>
                {selectedQuestion.sourcePage
                  ? ` · Source p.${selectedQuestion.sourcePage}${
                      selectedQuestion.sourceEndPage
                        ? `–${selectedQuestion.sourceEndPage}`
                        : ''
                    }`
                  : ''}
              </span>
              {selectedQuestion.sourcePage &&
                selectedQuestion.sourcePage !== clampedPage && (
                  <button
                    type="button"
                    onClick={() =>
                      setCurrentPage(selectedQuestion.sourcePage ?? 1)
                    }
                    className="text-primary font-semibold underline cursor-pointer shrink-0"
                  >
                    Jump to p.{selectedQuestion.sourcePage}
                  </button>
                )}
            </div>
          )}

          {/* Side-by-Side Verbatim Comparison Drawer */}
          {showSourceCompare && selectedQuestion && (
            <div className="rounded-lg bg-surface-container-lowest border border-primary/30 p-3 space-y-2.5 text-xs">
              <div className="flex items-center justify-between">
                <span className="font-label font-semibold text-primary">
                  Verbatim Comparison — Q.{selectedQuestion.number}
                </span>
                <span className="font-label text-[11px] text-on-surface-variant">
                  Exact Extraction Check
                </span>
              </div>
              <div className="grid grid-cols-1 gap-2">
                <div className="rounded bg-surface-container-low p-2.5 border border-outline-variant/15">
                  <p className="font-label text-[10px] uppercase tracking-wider text-on-surface-variant mb-1">
                    Original Source Text
                  </p>
                  <p className="font-body text-xs text-on-surface whitespace-pre-wrap break-words">
                    {selectedQuestion.sourceSnippet ||
                      currentPageRawText.slice(0, 420) ||
                      'Original snippet unavailable for this item.'}
                  </p>
                </div>
                <div className="rounded bg-surface-container-low p-2.5 border border-primary/20">
                  <p className="font-label text-[10px] uppercase tracking-wider text-primary mb-1">
                    Extracted Output
                  </p>
                  <p className="font-body text-xs text-on-surface whitespace-pre-wrap break-words">
                    {selectedQuestion.number}.{' '}
                    {renderScriptedText(selectedQuestion.stem)}
                    {selectedQuestion.questionType !== 'numerical' && (
                      <>
                        {'\n'}
                        {selectedQuestion.options
                          .map((opt, idx) =>
                            opt
                              ? `(${['A', 'B', 'C', 'D'][idx]}) ${opt}`
                              : `(${['A', 'B', 'C', 'D'][idx]}) [missing]`,
                          )
                          .join('   ')}
                      </>
                    )}
                  </p>
                </div>
              </div>
            </div>
          )}

          {/* Scanned Question Paper Simulation, Rendered PDF Page, or Highlighted Text Layer */}
          <div className="bg-surface-container-lowest rounded-lg p-4 sm:p-5 shadow-sm relative overflow-hidden font-headline text-on-surface/90 text-sm leading-relaxed border border-outline-variant/15 min-w-0 break-words">
            {isDefaultJeePaper ? (
              <>
                <div className="flex justify-between items-center text-[11px] font-label text-on-surface-variant pb-3 mb-4 border-b border-outline-variant/20">
                  <span>JEE (MAIN) — PHYSICS PAPER</span>
                  <span>SECTION A · SET B</span>
                </div>

                {options.detectPassages && (
                  <div
                    className={`mb-4 p-3 rounded transition-all ${
                      selectedQuestion?.number === 12 ||
                      selectedQuestion?.number === 13
                        ? 'bg-tertiary-fixed/25 ring-1 ring-tertiary/40'
                        : 'bg-surface-container-low/70'
                    }`}
                  >
                    <p className="font-label text-[11px] font-semibold text-on-surface-variant uppercase mb-1">
                      Paragraph for Q.12 &amp; Q.13
                    </p>
                    <p className="text-xs leading-relaxed">
                      A particle of mass <span className="italic">m</span> = 2 kg
                      moves along the x-axis under a conservative force. Its
                      velocity-time relation is given by{' '}
                      <span className="font-mono text-xs bg-tertiary-fixed/40 text-on-tertiary-fixed px-1 rounded">
                        v = u + at
                      </span>{' '}
                      where <span className="italic">u</span> = 4 m/s and{' '}
                      <span className="italic">a</span> = 2 m/s².
                    </p>
                  </div>
                )}

                <div
                  className={`mb-4 p-2.5 -mx-2.5 rounded-lg transition-all ${
                    selectedQuestion?.number === 12
                      ? 'bg-primary/15 ring-1 ring-primary/50'
                      : ''
                  }`}
                >
                  <p className="font-semibold mb-1.5">
                    12. Calculate the displacement of the particle during the
                    first 3 seconds of motion.
                  </p>
                  <div className="grid grid-cols-2 gap-1.5 text-xs pl-3">
                    <span>(A) 15 m</span>
                    <span>(B) 21 m</span>
                    <span>(C) 24 m</span>
                    <span>(D) 30 m</span>
                  </div>
                  {options.ignoreHandwritten && (
                    <div className="mt-2 flex items-center gap-2 text-[11px] font-label text-tertiary italic">
                      <span className="line-through text-error/80">
                        s = ut + 1/2at² = 12 + 9
                      </span>
                      <span className="bg-tertiary-fixed/50 text-on-tertiary-fixed px-1.5 py-0.5 rounded not-italic">
                        Ignored handwritten note
                      </span>
                    </div>
                  )}
                </div>

                <div
                  className={`mb-4 p-2.5 -mx-2.5 rounded-lg transition-all ${
                    selectedQuestion?.number === 13
                      ? 'bg-primary/15 ring-1 ring-primary/50'
                      : ''
                  }`}
                >
                  <p className="font-semibold mb-1.5">
                    13. What is the kinetic energy of the particle at t = 3 s?
                  </p>
                  <div className="grid grid-cols-2 gap-1.5 text-xs pl-3">
                    <span>(A) 64 J</span>
                    <span>(B) 100 J</span>
                    <span>(C) 144 J</span>
                    <span>(D) 196 J</span>
                  </div>
                </div>

                <div
                  className={`p-2.5 -mx-2.5 rounded-lg transition-all ${
                    selectedQuestion?.number === 14
                      ? 'bg-primary/15 ring-1 ring-primary/50'
                      : 'opacity-90'
                  }`}
                >
                  <p className="font-semibold mb-1.5">
                    14. A uniform rod of length L and mass M is pivoted at one
                    end. Its moment of inertia about the pivot is:
                  </p>
                  <div className="grid grid-cols-2 gap-1.5 text-xs pl-3">
                    <span>(A) ML² / 12</span>
                    <span>(B) ML² / 3</span>
                    <span>(C) ML² / 2</span>
                    <span className="text-error italic">
                      [smudged / cut off]
                    </span>
                  </div>
                </div>
              </>
            ) : currentPageImage && sourceViewMode === 'visual' ? (
              <div className="space-y-3">
                <div className="flex justify-between items-center text-[11px] font-label text-on-surface-variant pb-2 border-b border-outline-variant/20">
                  <span className="truncate">{activeDoc?.name}</span>
                  <span>
                    PDF PAGE {clampedPage} / {totalPages}
                  </span>
                </div>
                <div className="rounded-lg overflow-hidden border border-outline-variant/25 bg-white max-h-[540px] overflow-y-auto">
                  <img
                    src={currentPageImage}
                    alt={`${activeDoc?.name ?? 'Document'} Page ${clampedPage}`}
                    className="w-full h-auto block"
                  />
                </div>
              </div>
            ) : (
              <div className="space-y-3">
                <div className="flex justify-between items-center text-[11px] font-label text-on-surface-variant pb-2 border-b border-outline-variant/20">
                  <span className="truncate">{activeDoc?.name}</span>
                  <span>
                    {activeDoc?.fileType} · PAGE {clampedPage}
                  </span>
                </div>
                <pre className="whitespace-pre-wrap font-body text-xs text-on-surface-variant leading-relaxed max-h-[500px] overflow-y-auto">
                  {currentPageRawText
                    ? renderHighlightedPageText(
                        currentPageRawText,
                        selectedQuestion,
                      )
                    : 'No selectable text on this page. Switch to Visual PDF and run Vision OCR or paste text.'}
                </pre>
              </div>
            )}
          </div>
        </div>

        {/* Right Pane: Extracted Questions, Quality Control & Bulk Editing */}
        <div
          className={`${
            mobilePane === 'questions' ? 'flex' : 'hidden md:flex'
          } md:col-span-7 bg-surface-container-low rounded-xl p-4 sm:p-5 flex-col gap-4 border border-outline-variant/15 min-w-0`}
        >
          {/* Header Row */}
          <div className="flex items-center justify-between gap-2 flex-wrap">
            <div className="flex items-center gap-2 min-w-0">
              <span className="material-symbols-outlined text-primary text-lg shrink-0">
                fact_check
              </span>
              <h2 className="font-headline text-base font-bold text-on-surface truncate">
                Extracted Questions &amp; Quality Control
              </h2>
            </div>
            <div className="flex items-center gap-2 flex-wrap">
              {deletedQuestions.length > 0 && (
                <button
                  type="button"
                  onClick={() => setShowDeletedDrawer((v) => !v)}
                  className="inline-flex items-center gap-1 px-3 min-h-[38px] rounded-lg bg-tertiary-fixed/40 text-on-tertiary-fixed font-label text-xs font-semibold hover:bg-tertiary-fixed/60 transition-colors cursor-pointer whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[16px]">
                    restore_from_trash
                  </span>
                  <span>Restore Deleted ({deletedQuestions.length})</span>
                </button>
              )}
              <button
                type="button"
                onClick={handleAddQuestion}
                className="inline-flex items-center gap-1 px-3 min-h-[38px] rounded-lg bg-surface-container-high hover:bg-primary-fixed/60 text-primary font-label text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap"
              >
                <span className="material-symbols-outlined text-[16px]">
                  add
                </span>
                <span>Add Question</span>
              </button>
            </div>
          </div>

          {/* Restore Deleted Questions Drawer */}
          {showDeletedDrawer && deletedQuestions.length > 0 && (
            <div className="rounded-lg bg-surface-container-lowest border border-tertiary/30 p-3.5 space-y-2.5">
              <div className="flex items-center justify-between gap-2 flex-wrap">
                <span className="font-label text-xs font-semibold text-on-surface">
                  Deleted Questions ({deletedQuestions.length})
                </span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={handleRestoreAllDeleted}
                    className="font-label text-xs font-semibold text-primary hover:underline cursor-pointer"
                  >
                    Restore All
                  </button>
                  <button
                    type="button"
                    onClick={() => setShowDeletedDrawer(false)}
                    className="font-label text-xs text-on-surface-variant hover:text-on-surface cursor-pointer"
                  >
                    Close
                  </button>
                </div>
              </div>
              <div className="flex flex-col gap-1.5 max-h-44 overflow-y-auto">
                {deletedQuestions.map((item, idx) => (
                  <div
                    key={`${item.question.id}-${idx}`}
                    className="flex items-center justify-between gap-3 px-3 py-2 rounded-md bg-surface-container-low text-xs"
                  >
                    <span className="truncate font-body text-on-surface">
                      <strong className="font-label text-primary mr-1.5">
                        Q.{item.question.number}
                      </strong>
                      {item.question.stem || '[Empty stem]'}
                    </span>
                    <button
                      type="button"
                      onClick={() => handleRestoreOneDeleted(idx)}
                      className="font-label text-xs font-semibold text-primary hover:underline shrink-0 cursor-pointer"
                    >
                      Restore
                    </button>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Quality Control Diagnostic Filter Strip */}
          <div className="flex flex-wrap items-center gap-1.5">
            {(
              [
                ['all', `All (${analyzedQuestions.length})`, 'neutral'],
                ['missing-option', `Missing Options (${qcStats.missing})`, 'error'],
                ['uncertain-math', `Uncertain Math (${qcStats.uncertainMath})`, 'warn'],
                ['unreadable-text', `Unreadable (${qcStats.unreadable})`, 'error'],
                ['duplicate', `Duplicates (${qcStats.duplicates})`, 'warn'],
                ['unclear-numbering', `Unclear # (${qcStats.unclearNum})`, 'warn'],
                ['diagram-detected', `Diagrams (${qcStats.diagrams})`, 'info'],
                ['low-conf', `Low Conf (${qcStats.lowConf})`, 'warn'],
                ['verified', `Verified (${qcStats.verified})`, 'good'],
              ] as const
            ).map(([key, label, tone]) => {
              const active = qcFilter === key;
              const isZero =
                key !== 'all' && label.endsWith('(0)');
              const toneClass = active
                ? 'bg-primary text-on-primary border-primary'
                : tone === 'error' && !isZero
                  ? 'bg-error-container/50 text-on-error-container border-error/30 hover:bg-error-container/70'
                  : tone === 'warn' && !isZero
                    ? 'bg-tertiary-fixed/40 text-on-tertiary-fixed border-tertiary/30 hover:bg-tertiary-fixed/60'
                    : tone === 'good' && !isZero
                      ? 'bg-secondary-container/70 text-on-secondary-fixed border-secondary/30'
                      : 'bg-surface-container-lowest text-on-surface-variant border-outline-variant/20 hover:text-on-surface';

              return (
                <button
                  key={key}
                  type="button"
                  onClick={() => setQcFilter(key)}
                  className={`px-2.5 py-1.5 rounded-md font-label text-[11px] font-semibold border transition-colors cursor-pointer tabular-nums ${toneClass}`}
                >
                  {label}
                </button>
              );
            })}
          </div>

          {/* Search & Multi-Facet Filter Bar */}
          <div className="grid grid-cols-1 sm:grid-cols-12 gap-2.5">
            <div className="sm:col-span-5 relative">
              <span className="material-symbols-outlined text-base text-on-surface-variant absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none">
                search
              </span>
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search Q#, wording, formulas..."
                className="w-full rounded-lg bg-surface-container-lowest border border-outline-variant/25 pl-9 pr-3 min-h-[40px] text-xs font-body text-on-surface placeholder:text-on-surface-variant/60 focus:border-primary focus:ring-0"
              />
            </div>

            <select
              value={confidenceFilter}
              onChange={(e) =>
                setConfidenceFilter(e.target.value as ConfidenceFilter)
              }
              aria-label="Filter by confidence"
              className="sm:col-span-3 rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 min-h-[40px] text-xs font-label text-on-surface focus:border-primary focus:ring-0"
            >
              <option value="all">All Confidence</option>
              <option value="high">High (≥ 95%)</option>
              <option value="medium">Medium (80–94%)</option>
              <option value="low">Low (&lt; 80%)</option>
              <option value="unverified">Unverified Only</option>
              <option value="verified">Verified Only</option>
            </select>

            <select
              value={typeFilter}
              onChange={(e) =>
                setTypeFilter(e.target.value as 'all' | QuestionType)
              }
              aria-label="Filter by question type"
              className="sm:col-span-4 rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 min-h-[40px] text-xs font-label text-on-surface focus:border-primary focus:ring-0"
            >
              <option value="all">All Question Types</option>
              {ALL_QUESTION_TYPES.map((t) => (
                <option key={t} value={t}>
                  {QUESTION_TYPE_LABELS[t]}
                </option>
              ))}
            </select>
          </div>

          {/* Bulk Editing & Numbering Action Bar */}
          <div className="rounded-lg bg-surface-container-lowest border border-outline-variant/20 px-3 py-2.5 flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex items-center gap-3 flex-wrap">
              <label className="flex items-center gap-2 cursor-pointer select-none font-label text-xs text-on-surface">
                <input
                  type="checkbox"
                  checked={allFilteredSelected}
                  onChange={toggleSelectAllFiltered}
                  className="w-4 h-4 rounded text-primary border-outline-variant bg-surface-container-low"
                />
                <span className="tabular-nums">
                  {selectedIds.size > 0
                    ? `${selectedIds.size} selected`
                    : `Select all (${filteredQuestions.length})`}
                </span>
              </label>

              {/* Quick Renumbering Control */}
              <div className="flex items-center gap-1.5 font-label text-xs">
                <span className="text-on-surface-variant hidden sm:inline">
                  Start #:
                </span>
                <input
                  type="number"
                  min={1}
                  value={renumberStart}
                  onChange={(e) => setRenumberStart(e.target.value)}
                  aria-label="Starting question number"
                  className="w-14 rounded-md bg-surface-container-low border border-outline-variant/30 px-2 py-1 text-xs font-label text-on-surface tabular-nums focus:border-primary focus:ring-0"
                />
                <button
                  type="button"
                  onClick={handleRenumber}
                  className="px-2.5 py-1.5 rounded-md bg-surface-container-high hover:bg-primary-fixed/60 text-primary font-semibold cursor-pointer whitespace-nowrap"
                >
                  Renumber{selectedIds.size > 0 ? ` (${selectedIds.size})` : ' All'}
                </button>
              </div>
            </div>

            {selectedIds.size > 0 && (
              <div className="flex items-center gap-1.5 flex-wrap">
                <button
                  type="button"
                  onClick={() => setShowBulkEditPanel((v) => !v)}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-md bg-primary text-on-primary font-label text-xs font-semibold cursor-pointer whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[15px]">
                    edit_note
                  </span>
                  <span>Edit Multiple</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleBulkMarkVerified(true)}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-md bg-secondary-container text-on-secondary-fixed font-label text-xs font-semibold cursor-pointer whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[15px]">
                    verified
                  </span>
                  <span>Mark Verified</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleBulkMove(-1)}
                  title="Move selected up"
                  aria-label="Move selected questions up"
                  className="w-8 h-8 flex items-center justify-center rounded-md bg-surface-container-high text-on-surface hover:text-primary cursor-pointer"
                >
                  <span className="material-symbols-outlined text-base">
                    arrow_upward
                  </span>
                </button>
                <button
                  type="button"
                  onClick={() => handleBulkMove(1)}
                  title="Move selected down"
                  aria-label="Move selected questions down"
                  className="w-8 h-8 flex items-center justify-center rounded-md bg-surface-container-high text-on-surface hover:text-primary cursor-pointer"
                >
                  <span className="material-symbols-outlined text-base">
                    arrow_downward
                  </span>
                </button>
                <button
                  type="button"
                  onClick={handleBulkDelete}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-md bg-error-container text-on-error-container font-label text-xs font-semibold cursor-pointer whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[15px]">
                    delete
                  </span>
                  <span>Delete ({selectedIds.size})</span>
                </button>
              </div>
            )}
          </div>

          {/* Bulk Edit Multiple Questions Drawer */}
          {showBulkEditPanel && selectedIds.size > 0 && (
            <div className="rounded-xl bg-surface-container-lowest border border-primary/35 p-4 space-y-3">
              <div className="flex items-center justify-between gap-2">
                <h3 className="font-headline text-sm font-bold text-on-surface">
                  Batch Edit {selectedIds.size} Selected Question
                  {selectedIds.size === 1 ? '' : 's'}
                </h3>
                <button
                  type="button"
                  onClick={() => setShowBulkEditPanel(false)}
                  className="font-label text-xs text-on-surface-variant hover:text-on-surface cursor-pointer"
                >
                  Close
                </button>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <label className="space-y-1">
                  <span className="font-label text-[11px] text-on-surface-variant block">
                    Set Question Type
                  </span>
                  <select
                    value={bulkType}
                    onChange={(e) =>
                      setBulkType(e.target.value as '' | QuestionType)
                    }
                    className="w-full rounded-lg bg-surface-container-low border border-outline-variant/25 px-2.5 min-h-[38px] text-xs font-label text-on-surface"
                  >
                    <option value="">Keep existing types</option>
                    {ALL_QUESTION_TYPES.map((t) => (
                      <option key={t} value={t}>
                        {QUESTION_TYPE_LABELS[t]}
                      </option>
                    ))}
                  </select>
                </label>

                <label className="space-y-1">
                  <span className="font-label text-[11px] text-on-surface-variant block">
                    Set Marks Tag (optional)
                  </span>
                  <input
                    type="text"
                    value={bulkMarks}
                    onChange={(e) => setBulkMarks(e.target.value)}
                    placeholder="e.g. +4 / -1"
                    className="w-full rounded-lg bg-surface-container-low border border-outline-variant/25 px-3 min-h-[38px] text-xs font-body text-on-surface"
                  />
                </label>

                <label className="space-y-1">
                  <span className="font-label text-[11px] text-on-surface-variant block">
                    Find Text (stems &amp; options)
                  </span>
                  <input
                    type="text"
                    value={bulkFind}
                    onChange={(e) => setBulkFind(e.target.value)}
                    placeholder="Exact text to find..."
                    className="w-full rounded-lg bg-surface-container-low border border-outline-variant/25 px-3 min-h-[38px] text-xs font-body text-on-surface"
                  />
                </label>

                <label className="space-y-1">
                  <span className="font-label text-[11px] text-on-surface-variant block">
                    Replace With
                  </span>
                  <input
                    type="text"
                    value={bulkReplace}
                    onChange={(e) => setBulkReplace(e.target.value)}
                    placeholder="Replacement text..."
                    className="w-full rounded-lg bg-surface-container-low border border-outline-variant/25 px-3 min-h-[38px] text-xs font-body text-on-surface"
                  />
                </label>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <label className="space-y-1">
                  <span className="font-label text-[11px] text-on-surface-variant block">
                    Link Shared Passage Title
                  </span>
                  <input
                    type="text"
                    value={bulkPassageTitle}
                    onChange={(e) => setBulkPassageTitle(e.target.value)}
                    placeholder="e.g. Passage for Q.12-13"
                    className="w-full rounded-lg bg-surface-container-low border border-outline-variant/25 px-3 min-h-[38px] text-xs font-body text-on-surface"
                  />
                </label>
                <label className="sm:col-span-2 space-y-1">
                  <span className="font-label text-[11px] text-on-surface-variant block">
                    Shared Passage Text (optional)
                  </span>
                  <input
                    type="text"
                    value={bulkPassageText}
                    onChange={(e) => setBulkPassageText(e.target.value)}
                    placeholder="Paste shared passage paragraph to link across selected questions..."
                    className="w-full rounded-lg bg-surface-container-low border border-outline-variant/25 px-3 min-h-[38px] text-xs font-body text-on-surface"
                  />
                </label>
              </div>

              <div className="flex justify-end gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => setShowBulkEditPanel(false)}
                  className="px-3.5 min-h-[38px] rounded-lg bg-surface-container-high text-on-surface-variant font-label text-xs font-semibold cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  onClick={handleApplyBulkEdit}
                  className="px-4 min-h-[38px] rounded-lg bg-primary text-on-primary font-label text-xs font-semibold cursor-pointer"
                >
                  Apply to {selectedIds.size} Questions
                </button>
              </div>
            </div>
          )}

          {/* Missing Option Warning Banner */}
          {missingQuestion && (
            <div className="bg-error-container text-on-error-container rounded-lg px-4 py-3 flex items-center justify-between gap-3">
              <div className="flex items-center gap-2.5 min-w-0">
                <span className="material-symbols-outlined text-xl shrink-0">
                  warning
                </span>
                <div className="min-w-0">
                  <p className="font-label text-sm font-semibold">
                    Question {missingQuestion.number}: Missing Option (
                    {['A', 'B', 'C', 'D'][missingQuestion.missingOptionIndex ?? 3]}
                    )
                  </p>
                  <p className="font-body text-xs opacity-90">
                    Exact extraction kept this slot blank instead of inventing
                    content. Verify against the original page and enter manually.
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => {
                  setQcFilter('all');
                  handleSelectQuestionForSource(missingQuestion, false);
                  document
                    .getElementById(`q-${missingQuestion.id}`)
                    ?.scrollIntoView({ behavior: 'smooth', block: 'center' });
                }}
                className="font-label text-xs font-semibold underline whitespace-nowrap shrink-0 cursor-pointer"
              >
                Jump to Q{missingQuestion.number}
              </button>
            </div>
          )}

          {/* Question Cards */}
          {filteredQuestions.length === 0 ? (
            <div className="rounded-xl bg-surface-container-lowest border border-outline-variant/20 p-8 text-center space-y-2">
              <p className="font-headline text-sm font-semibold text-on-surface">
                No questions match the current filters
              </p>
              <p className="font-body text-xs text-on-surface-variant">
                Clear your search query or QC filter to view all{' '}
                {analyzedQuestions.length} extracted questions.
              </p>
              <button
                type="button"
                onClick={() => {
                  setSearchQuery('');
                  setConfidenceFilter('all');
                  setTypeFilter('all');
                  setQcFilter('all');
                }}
                className="mt-2 px-4 py-2 rounded-lg bg-surface-container-high text-primary font-label text-xs font-semibold cursor-pointer"
              >
                Reset Filters
              </button>
            </div>
          ) : (
            <div className="flex flex-col gap-4">
              {filteredQuestions.map((q) => {
                const fullIndex = questions.findIndex((item) => item.id === q.id);
                const qType: QuestionType = q.questionType ?? 'mcq';
                const flags = q.qualityFlags ?? [];
                const isSelectedCard = selectedQuestion?.id === q.id;
                const isChecked = selectedIds.has(q.id);
                const letters =
                  qType === 'true-false'
                    ? (['A', 'B'] as const)
                    : (['A', 'B', 'C', 'D'] as const);

                return (
                  <article
                    key={q.id}
                    id={`q-${q.id}`}
                    onClick={() => handleSelectQuestionForSource(q, false)}
                    className={`bg-surface-container-lowest rounded-xl p-4 sm:p-5 flex flex-col gap-3 border transition-colors min-w-0 ${
                      isSelectedCard
                        ? 'border-primary/60 ring-1 ring-primary/25'
                        : 'border-outline-variant/15 hover:border-outline-variant/40'
                    }`}
                  >
                    {/* Card Header: Checkbox, Editable Q#, Type Selector, Source Page Jump, Confidence & Actions */}
                    <div className="flex items-center justify-between gap-2 flex-wrap">
                      <div className="flex items-center gap-2 flex-wrap min-w-0">
                        <input
                          type="checkbox"
                          checked={isChecked}
                          onClick={(e) => e.stopPropagation()}
                          onChange={() => toggleSelectOne(q.id)}
                          aria-label={`Select Question ${q.number}`}
                          className="w-4 h-4 rounded text-primary border-outline-variant bg-surface-container-low shrink-0 cursor-pointer"
                        />

                        {/* Editable Question Number */}
                        <label
                          onClick={(e) => e.stopPropagation()}
                          className="inline-flex items-center gap-1 font-label text-xs font-bold text-primary bg-primary-fixed/60 px-2 py-0.5 rounded-md tabular-nums"
                        >
                          <span>Q.</span>
                          <input
                            type="number"
                            min={1}
                            value={q.number}
                            onChange={(e) => {
                              const nextNum = parseInt(e.target.value, 10);
                              if (!Number.isNaN(nextNum) && nextNum >= 0) {
                                updateQuestionField(q.id, {
                                  number: nextNum,
                                  unclearNumbering: false,
                                  sourceQuestionLabel: `${q.sourceSetName} · Q.${String(nextNum).padStart(2, '0')}`,
                                });
                              }
                            }}
                            aria-label={`Question number for ${q.id}`}
                            className="w-10 bg-transparent border-0 p-0 text-xs font-bold text-primary focus:ring-0 tabular-nums"
                          />
                        </label>

                        {/* 9-Type Question Classification Dropdown */}
                        <select
                          value={qType}
                          onClick={(e) => e.stopPropagation()}
                          onChange={(e) =>
                            updateQuestionField(q.id, {
                              questionType: e.target.value as QuestionType,
                            })
                          }
                          aria-label={`Question ${q.number} type`}
                          className="rounded-md bg-surface-container-low border border-outline-variant/25 px-2 py-1 font-label text-[11px] font-semibold text-on-surface focus:border-primary focus:ring-0 cursor-pointer"
                        >
                          {ALL_QUESTION_TYPES.map((t) => (
                            <option key={t} value={t}>
                              {QUESTION_TYPE_LABELS[t]}
                            </option>
                          ))}
                        </select>

                        {/* Source Page Verification Jump Button */}
                        {q.sourcePage && (
                          <button
                            type="button"
                            onClick={(e) => {
                              e.stopPropagation();
                              handleSelectQuestionForSource(q, true);
                            }}
                            title="Jump to this question's original PDF page"
                            className="inline-flex items-center gap-1 font-label text-[11px] font-semibold text-on-surface-variant hover:text-primary bg-surface-container-low px-2 py-1 rounded-md border border-outline-variant/20 cursor-pointer tabular-nums"
                          >
                            <span className="material-symbols-outlined text-[13px]">
                              find_in_page
                            </span>
                            <span>
                              p.{q.sourcePage}
                              {q.sourceEndPage ? `–${q.sourceEndPage}` : ''}
                            </span>
                          </button>
                        )}

                        {options.detectPassages && q.passageTitle && (
                          <span className="font-label text-[11px] font-medium text-on-tertiary-fixed bg-tertiary-fixed px-2 py-0.5 rounded-md flex items-center gap-1 max-w-[180px] truncate">
                            <span className="material-symbols-outlined text-[13px] shrink-0">
                              link
                            </span>
                            <span className="truncate">{q.passageTitle}</span>
                          </span>
                        )}

                        {q.marks && (
                          <span className="font-label text-[11px] font-medium text-on-surface-variant bg-surface-container-high px-2 py-0.5 rounded-md">
                            {q.marks}
                          </span>
                        )}
                      </div>

                      {/* Confidence, Verify Toggle & Reorder/Delete Controls */}
                      <div
                        className="flex items-center gap-1"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <span
                          className={`font-label text-xs font-semibold tabular-nums px-2 py-0.5 rounded-md ${
                            q.confidence >= 95
                              ? 'text-on-secondary-fixed bg-secondary-container/70'
                              : q.confidence >= 80
                                ? 'text-on-tertiary-fixed bg-tertiary-fixed/50'
                                : 'text-on-error-container bg-error-container/70'
                          }`}
                        >
                          {q.confidence}%
                        </span>

                        <button
                          type="button"
                          onClick={() =>
                            updateQuestionField(q.id, {
                              ocrVerified: !q.ocrVerified,
                            })
                          }
                          title={
                            q.ocrVerified
                              ? 'Verified (click to unverify)'
                              : 'Mark question verified'
                          }
                          aria-label={`Toggle verified for Question ${q.number}`}
                          className={`w-8 h-8 flex items-center justify-center rounded-lg cursor-pointer ${
                            q.ocrVerified
                              ? 'text-secondary bg-secondary-container/50'
                              : 'text-on-surface-variant hover:text-secondary hover:bg-surface-container-low'
                          }`}
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            {q.ocrVerified ? 'verified' : 'check_circle_outline'}
                          </span>
                        </button>

                        <button
                          type="button"
                          onClick={() => handleMoveQuestion(q.id, -1)}
                          disabled={fullIndex <= 0}
                          title="Move question up"
                          aria-label={`Move Question ${q.number} up`}
                          className="w-8 h-8 flex items-center justify-center rounded-lg text-on-surface-variant hover:text-primary hover:bg-surface-container-low disabled:opacity-30 cursor-pointer"
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            arrow_upward
                          </span>
                        </button>
                        <button
                          type="button"
                          onClick={() => handleMoveQuestion(q.id, 1)}
                          disabled={fullIndex >= questions.length - 1}
                          title="Move question down"
                          aria-label={`Move Question ${q.number} down`}
                          className="w-8 h-8 flex items-center justify-center rounded-lg text-on-surface-variant hover:text-primary hover:bg-surface-container-low disabled:opacity-30 cursor-pointer"
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            arrow_downward
                          </span>
                        </button>
                        <button
                          type="button"
                          onClick={() => handleDeleteQuestion(q.id, q.number)}
                          title="Delete question"
                          aria-label={`Delete Question ${q.number}`}
                          className="w-8 h-8 flex items-center justify-center rounded-lg text-on-surface-variant hover:text-error hover:bg-error-container/40 cursor-pointer"
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            delete
                          </span>
                        </button>
                      </div>
                    </div>

                    {/* Live Quality Control Flags Ribbon */}
                    {flags.length > 0 && (
                      <div className="flex flex-wrap items-center gap-1.5">
                        {flags.map((flag) => {
                          const isError =
                            flag === 'missing-option' ||
                            flag === 'unreadable-text';
                          const isInfo =
                            flag === 'diagram-detected' ||
                            flag === 'multi-page-span';
                          const label =
                            flag === 'duplicate' && q.duplicateOfNumber
                              ? `Duplicate of Q.${q.duplicateOfNumber}`
                              : QUALITY_FLAG_LABELS[flag];
                          return (
                            <span
                              key={flag}
                              className={`font-label text-[11px] font-semibold px-2 py-0.5 rounded-md ${
                                isError
                                  ? 'bg-error-container text-on-error-container'
                                  : isInfo
                                    ? 'bg-primary-fixed/40 text-primary'
                                    : 'bg-tertiary-fixed/50 text-on-tertiary-fixed'
                              }`}
                            >
                              {label}
                            </span>
                          );
                        })}
                      </div>
                    )}

                    {/* Detailed OCR / Uncertain Math / Unreadable / Diagram Diagnostic Notes */}
                    {((q.ocrCheckNote && !q.ocrVerified) ||
                      (q.uncertainMath && q.uncertainMath.length > 0) ||
                      (q.unreadableFragments &&
                        q.unreadableFragments.length > 0) ||
                      q.diagramNote) && (
                      <div className="bg-tertiary-fixed/30 text-on-tertiary-fixed rounded-lg px-3 py-2 flex flex-col gap-1 text-xs font-label">
                        {q.ocrCheckNote && !q.ocrVerified && (
                          <div className="flex items-center justify-between gap-2">
                            <span>{q.ocrCheckNote}</span>
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                updateQuestionField(q.id, {
                                  ocrVerified: true,
                                });
                                onToast(
                                  `Verified OCR content for Question ${q.number}`,
                                );
                              }}
                              className="text-on-tertiary-fixed-variant underline font-semibold shrink-0 cursor-pointer"
                            >
                              Confirm
                            </button>
                          </div>
                        )}
                        {q.uncertainMath?.map((issue, idx) => (
                          <div key={`m-${idx}`}>
                            Math QC: <span className="font-mono">{issue}</span>
                          </div>
                        ))}
                        {q.unreadableFragments?.map((frag, idx) => (
                          <div key={`u-${idx}`} className="text-error">
                            Unreadable: {frag}
                          </div>
                        ))}
                        {q.diagramNote && <div>Diagram: {q.diagramNote}</div>}
                      </div>
                    )}

                    {/* Linked Shared Passage Preview */}
                    {options.detectPassages && q.passageText && (
                      <div className="rounded-lg bg-surface-container-low/80 border border-outline-variant/20 px-3 py-2 text-xs text-on-surface-variant font-body leading-relaxed">
                        <span className="font-label text-[10px] uppercase font-bold text-primary block mb-0.5">
                          {q.passageTitle || 'Shared Passage'}
                        </span>
                        {renderScriptedText(q.passageText)}
                      </div>
                    )}

                    {/* Inline Editable Stem (Verbatim) */}
                    <textarea
                      value={q.stem}
                      rows={Math.min(
                        6,
                        Math.max(2, q.stem.split('\n').length + 1),
                      )}
                      onClick={(e) => e.stopPropagation()}
                      onChange={(e) =>
                        updateQuestionField(q.id, { stem: e.target.value })
                      }
                      className="editable-field w-full bg-transparent border-0 font-headline text-base text-on-surface leading-relaxed p-1.5 -m-1.5 resize-y focus:ring-0"
                      aria-label={`Question ${q.number} stem`}
                    />

                    {/* Rendered Mathematical Expressions Ribbon */}
                    {options.preserveMath &&
                      q.mathExpressions &&
                      q.mathExpressions.length > 0 && (
                        <div className="flex flex-wrap items-center gap-1.5 pt-0.5">
                          <span className="font-label text-[10px] uppercase tracking-wider text-on-surface-variant">
                            Math:
                          </span>
                          {q.mathExpressions.slice(0, 6).map((expr, idx) => (
                            <span
                              key={idx}
                              className="font-mono text-[11px] bg-surface-container-low text-on-surface px-2 py-0.5 rounded border border-outline-variant/20"
                            >
                              {renderScriptedText(expr)}
                            </span>
                          ))}
                        </div>
                      )}

                    {/* Preserved Mathematical / Match Table Preview */}
                    {options.preserveMath &&
                      q.tableData &&
                      q.tableData.length > 0 && (
                        <div className="overflow-x-auto rounded-lg border border-outline-variant/25">
                          <table className="w-full text-left text-xs font-body border-collapse">
                            <tbody>
                              {q.tableData.map((row, rIdx) => (
                                <tr
                                  key={rIdx}
                                  className={
                                    rIdx === 0
                                      ? 'bg-surface-container-high/60 font-semibold'
                                      : 'border-t border-outline-variant/15'
                                  }
                                >
                                  {row.map((cell, cIdx) => (
                                    <td key={cIdx} className="px-2.5 py-1.5">
                                      {renderScriptedText(cell)}
                                    </td>
                                  ))}
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      )}

                    {/* Answer Area: Numerical Answer Input OR Adaptive Options Grid */}
                    {qType === 'numerical' ? (
                      <div
                        onClick={(e) => e.stopPropagation()}
                        className="rounded-lg bg-surface-container-low px-3 py-2.5 flex items-center gap-2.5 border border-outline-variant/15"
                      >
                        <span className="font-label text-xs font-bold text-primary shrink-0">
                          Numerical Value:
                        </span>
                        <input
                          type="text"
                          value={q.numericalAnswer ?? ''}
                          onChange={(e) =>
                            updateQuestionField(q.id, {
                              numericalAnswer: e.target.value,
                            })
                          }
                          placeholder="Enter integer or decimal value (optional)..."
                          className="w-full bg-transparent border-0 p-0 text-sm font-mono text-on-surface focus:ring-0 focus:outline-none"
                        />
                      </div>
                    ) : (
                      <div
                        onClick={(e) => e.stopPropagation()}
                        className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 pt-1"
                      >
                        {letters.map((letter, idx) => {
                          const isMissingSlot =
                            q.missingOptionIndex === idx &&
                            !q.options[idx]?.trim();
                          return (
                            <div
                              key={letter}
                              className={`rounded-lg px-3 py-2 flex items-center gap-2 ${
                                isMissingSlot
                                  ? 'bg-error-container/50 ring-1 ring-error/40'
                                  : 'bg-surface-container-low'
                              }`}
                            >
                              <span
                                className={`font-label text-xs font-bold shrink-0 ${
                                  isMissingSlot
                                    ? 'text-on-error-container'
                                    : 'text-on-surface-variant'
                                }`}
                              >
                                ({letter})
                              </span>
                              <input
                                type="text"
                                value={q.options[idx]}
                                onChange={(e) =>
                                  updateOption(q.id, idx, e.target.value)
                                }
                                placeholder={
                                  qType === 'true-false'
                                    ? idx === 0
                                      ? 'True'
                                      : 'False'
                                    : isMissingSlot
                                      ? `Enter missing Option (${letter})...`
                                      : `Option ${letter}`
                                }
                                className={`w-full bg-transparent border-0 p-0 text-sm font-body focus:ring-0 focus:outline-none ${
                                  isMissingSlot
                                    ? 'text-on-surface placeholder:text-on-error-container/70'
                                    : 'text-on-surface'
                                }`}
                              />
                            </div>
                          );
                        })}

                        {q.optionE !== undefined && (
                          <div className="sm:col-span-2 rounded-lg px-3 py-2 flex items-center gap-2 bg-surface-container-low">
                            <span className="font-label text-xs font-bold text-on-surface-variant shrink-0">
                              (E)
                            </span>
                            <input
                              type="text"
                              value={q.optionE}
                              onChange={(e) =>
                                updateQuestionField(q.id, {
                                  optionE: e.target.value,
                                })
                              }
                              placeholder="Option E"
                              className="w-full bg-transparent border-0 p-0 text-sm font-body text-on-surface focus:ring-0 focus:outline-none"
                            />
                          </div>
                        )}
                      </div>
                    )}
                  </article>
                );
              })}
            </div>
          )}
        </div>
      </section>

      {/* Fixed Bottom Action Bar */}
      <div className="fixed bottom-0 inset-x-0 z-30 bg-surface-container-lowest/95 backdrop-blur-xl border-t border-outline-variant/20 no-print">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 md:px-8 py-2.5 pb-safe sm:py-0 sm:h-16 flex items-center justify-between gap-3 sm:gap-4">
          <p className="font-label text-xs text-on-surface-variant hidden md:block tabular-nums truncate">
            Page {clampedPage} of {totalPages} · {analyzedQuestions.length}{' '}
            question{analyzedQuestions.length === 1 ? '' : 's'} (
            {qcStats.cleanCount} clean
            {qcStats.verified > 0 ? `, ${qcStats.verified} verified` : ''}
            {qcStats.missing + qcStats.unreadable > 0
              ? `, ${qcStats.missing + qcStats.unreadable} QC alerts`
              : ''}
            )
          </p>
          <div className="grid grid-cols-2 sm:flex items-center gap-2.5 sm:gap-3 w-full sm:w-auto sm:ml-auto">
            <button
              type="button"
              disabled={analyzedQuestions.length === 0 || isExtracting}
              onClick={() => {
                if (analyzedQuestions.length === 0) {
                  onToast(
                    'No extracted questions to save yet. Upload a PDF/DOCX or paste text first.',
                  );
                  return;
                }
                const baseName = activeDoc?.name ?? 'Extracted_Set.pdf';
                onSaveSet(
                  `${baseName.replace(/\.[^.]+$/, '')} (${analyzedQuestions.length} Qs)`,
                  baseName,
                  analyzedQuestions,
                );
              }}
              className="bg-surface-container-high text-primary font-label text-xs sm:text-sm font-semibold px-3 sm:px-5 min-h-[44px] rounded-lg hover:bg-primary-fixed/60 transition-colors active:scale-[0.98] cursor-pointer whitespace-nowrap truncate disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <span className="sm:hidden">Save Set</span>
              <span className="hidden sm:inline">Save Extracted Set</span>
            </button>
            <button
              type="button"
              disabled={analyzedQuestions.length === 0 || isExtracting}
              onClick={() => {
                if (analyzedQuestions.length === 0) {
                  onToast(
                    'No extracted questions to send yet. Upload a PDF/DOCX or paste text first.',
                  );
                  return;
                }
                onSendToInserter(analyzedQuestions);
              }}
              className="bg-gradient-to-r from-primary to-primary-container text-on-primary font-label text-xs sm:text-sm font-semibold px-3 sm:px-5 min-h-[44px] rounded-lg flex items-center justify-center gap-1.5 sm:gap-2 hover:opacity-95 transition-opacity active:scale-[0.98] cursor-pointer whitespace-nowrap truncate disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <span className="sm:hidden">To Inserter</span>
              <span className="hidden sm:inline">Send to PPT Inserter</span>
              <span className="material-symbols-outlined text-base sm:text-lg shrink-0">
                arrow_forward
              </span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

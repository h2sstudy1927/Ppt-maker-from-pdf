import { useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import type {
  ExtractedQuestion,
  ExtractionOptions,
  QueuedDocument,
} from '../types';
import { parseUploadedQuestionFile } from '../utils/documentEngine';
import { GoogleSignInButton } from './GoogleSignInButton';

interface QuestionExtractorViewProps {
  queuedDocs: QueuedDocument[];
  onAddQueuedDoc: (doc: QueuedDocument) => void;
  onUpdateQueuedDoc: (id: string, patch: Partial<QueuedDocument>) => void;
  activeDocId: string;
  onSelectActiveDoc: (id: string) => void;
  questions: ExtractedQuestion[];
  onUpdateQuestions: (questions: ExtractedQuestion[]) => void;
  onSaveSet: (setName: string, docName: string, questions: ExtractedQuestion[]) => void;
  onSendToInserter: (questions: ExtractedQuestion[]) => void;
  onOpenDriveImport: () => void;
  driveUser: User | null;
  hasDriveToken: boolean;
  isSigningIn: boolean;
  onDriveSignIn: () => void;
  onDriveLogout: () => void;
  onToast: (message: string) => void;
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
  const [extractProgress, setExtractProgress] = useState(100);
  const [currentPage, setCurrentPage] = useState(14);
  const [options, setOptions] = useState<ExtractionOptions>({
    excludeHindi: true,
    ignoreHandwritten: true,
    preserveMath: true,
    detectPassages: true,
  });

  const activeDoc =
    queuedDocs.find((d) => d.id === activeDocId) ?? queuedDocs[0];
  const totalPages = activeDoc?.pageCount ?? 42;

  const missingQuestion = questions.find(
    (q) => q.missingOptionIndex !== undefined && !q.options[q.missingOptionIndex],
  );

  const handleFiles = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    const fileList = Array.from(files);
    setIsExtracting(true);
    setExtractProgress(18);

    let lastDocId = activeDocId;
    let lastExtracted: ExtractedQuestion[] = [];

    for (const file of fileList) {
      const ext = file.name.split('.').pop()?.toUpperCase();
      const fileType: 'PDF' | 'DOCX' | 'TXT' =
        ext === 'DOCX' ? 'DOCX' : ext === 'TXT' ? 'TXT' : 'PDF';
      const newId = `doc-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      const sizeMB = (file.size / (1024 * 1024)).toFixed(1);

      const newDoc: QueuedDocument = {
        id: newId,
        name: file.name,
        fileType,
        pageCount: 1,
        sizeLabel: `Parsing · ${fileType} · ${sizeMB} MB`,
        status: 'Processing',
        progress: 35,
      };
      onAddQueuedDoc(newDoc);
      lastDocId = newId;

      setExtractProgress(55);
      const parsed = await parseUploadedQuestionFile(file, options);
      lastExtracted = parsed.questions;

      onUpdateQueuedDoc(newId, {
        pageCount: parsed.pageCount,
        sizeLabel: `${parsed.pageCount} pages · ${parsed.fileType} · ${sizeMB} MB`,
        status: 'Completed',
        progress: 100,
        rawTextPreview: parsed.rawTextPreview,
      });
    }

    setExtractProgress(100);
    setIsExtracting(false);
    onSelectActiveDoc(lastDocId);
    setCurrentPage(1);
    if (lastExtracted.length > 0) {
      onUpdateQuestions(lastExtracted);
      onToast(
        `Extracted ${lastExtracted.length} question${lastExtracted.length === 1 ? '' : 's'} from ${fileList[fileList.length - 1].name}`,
      );
    }
  };

  const handleRunExtraction = () => {
    setIsExtracting(true);
    setExtractProgress(33);
    if (activeDoc) {
      onUpdateQueuedDoc(activeDoc.id, { status: 'Processing', progress: 33 });
    }
    setTimeout(() => {
      setExtractProgress(76);
      if (activeDoc) {
        onUpdateQueuedDoc(activeDoc.id, { progress: 76 });
      }
    }, 320);
    setTimeout(() => {
      setExtractProgress(100);
      setIsExtracting(false);
      if (activeDoc) {
        onUpdateQueuedDoc(activeDoc.id, { status: 'Completed', progress: 100 });
      }
      onToast(
        `Extraction complete for ${activeDoc?.name ?? 'document'} (${questions.length} questions verified)`,
      );
    }, 700);
  };

  const updateQuestionField = (
    id: string,
    patch: Partial<ExtractedQuestion>,
  ) => {
    onUpdateQuestions(
      questions.map((q) => (q.id === id ? { ...q, ...patch } : q)),
    );
  };

  const updateOption = (qId: string, optIdx: number, val: string) => {
    onUpdateQuestions(
      questions.map((q) => {
        if (q.id !== qId) return q;
        const nextOpts = [...q.options] as [string, string, string, string];
        nextOpts[optIdx] = val;
        const stillMissing =
          q.missingOptionIndex !== undefined &&
          !nextOpts[q.missingOptionIndex]?.trim();
        return {
          ...q,
          options: nextOpts,
          missingOptionIndex: stillMissing ? q.missingOptionIndex : undefined,
        };
      }),
    );
  };

  const isDefaultJeePaper =
    !activeDoc?.rawTextPreview &&
    (activeDoc?.name === 'JEE_Physics_Paper_2024.pdf' || !activeDoc);

  return (
    <div className="flex-1 w-full max-w-7xl mx-auto px-6 md:px-8 py-8 flex flex-col gap-6 pb-28">
      {/* Page Header */}
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
        <div>
          <p className="font-label text-xs text-tertiary font-semibold tracking-wide mb-1">
            Source Ingestion &amp; OCR Verification
          </p>
          <h1 className="font-headline text-3xl font-bold text-on-surface tracking-tight">
            Question Extractor
          </h1>
        </div>
        <div className="flex flex-wrap items-center gap-3">
          {hasDriveToken && driveUser ? (
            <div className="flex items-center gap-2.5 font-label text-xs text-on-surface-variant">
              <span className="material-symbols-outlined text-base text-secondary">
                add_to_drive
              </span>
              <span className="truncate max-w-[180px]">{driveUser.email}</span>
              <span aria-hidden="true">·</span>
              <button
                type="button"
                onClick={onDriveLogout}
                className="text-primary hover:underline font-semibold cursor-pointer whitespace-nowrap"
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

      {/* Top Section: Multi-File Upload Dropzone + File Queue & Progress */}
      <section className="grid grid-cols-1 lg:grid-cols-12 gap-5">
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
          className={`lg:col-span-5 rounded-xl p-6 flex flex-col items-center justify-center text-center cursor-pointer transition-colors duration-200 border border-dashed ${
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
          <div className="flex flex-wrap items-center justify-center gap-2.5">
            <span className="font-label text-xs font-semibold text-primary bg-surface-container-high hover:bg-primary-fixed/70 px-4 py-2 rounded-lg transition-colors whitespace-nowrap">
              Browse Files
            </span>
            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                onOpenDriveImport();
              }}
              className="inline-flex items-center gap-1.5 font-label text-xs font-semibold text-on-primary bg-primary hover:opacity-95 px-4 py-2 rounded-lg transition-opacity cursor-pointer whitespace-nowrap"
            >
              <span className="material-symbols-outlined text-base">
                add_to_drive
              </span>
              <span>Import from Drive</span>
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

        {/* Uploaded Files & Progress */}
        <div className="lg:col-span-7 bg-surface-container-low rounded-xl p-6 flex flex-col justify-between gap-4 border border-outline-variant/15">
          <div className="flex items-center justify-between">
            <h2 className="font-label text-xs font-semibold text-on-surface-variant uppercase tracking-wider tabular-nums">
              Queued Documents ({queuedDocs.length})
            </h2>
            <span className="font-label text-xs text-primary font-medium">
              Structural OCR Parser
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
                        doc.fileType === 'PDF' ? 'text-primary' : 'text-secondary'
                      }`}
                    >
                      {doc.fileType === 'PDF' ? 'picture_as_pdf' : 'description'}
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
                        : doc.status === 'Completed'
                          ? 'text-on-secondary-fixed bg-secondary-container'
                          : 'text-on-secondary-container bg-surface-container-high'
                    }`}
                  >
                    {doc.status}
                  </span>
                </button>
              );
            })}
          </div>

          {/* Progress Bar */}
          <div className="pt-1">
            <div className="flex items-center justify-between mb-1.5 tabular-nums">
              <span className="font-label text-xs font-medium text-on-surface">
                {isExtracting
                  ? `Extracting ${activeDoc?.name ?? 'document'} — ${extractProgress}%`
                  : `Extracted ${Math.min(currentPage, totalPages)} of ${totalPages} pages — ${extractProgress}%`}
              </span>
              <span className="font-label text-xs text-on-surface-variant">
                {isExtracting ? 'Parsing equations & options...' : 'Ready for review'}
              </span>
            </div>
            <div className="w-full h-2 bg-surface-container-highest rounded-full overflow-hidden">
              <div
                className="h-full bg-gradient-to-r from-primary to-primary-container rounded-full transition-all duration-300"
                style={{ width: `${extractProgress}%` }}
              />
            </div>
          </div>
        </div>
      </section>

      {/* Extraction Options Bar */}
      <section className="bg-surface-container-low rounded-xl px-6 py-4 flex flex-wrap items-center justify-between gap-4 border border-outline-variant/15">
        <div className="flex flex-wrap items-center gap-5">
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
              className="flex items-center gap-2.5 cursor-pointer select-none"
            >
              <input
                checked={options[key]}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, [key]: e.target.checked }))
                }
                className="rounded text-primary focus:ring-primary/30 border-outline-variant bg-surface-container-lowest"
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
          className="bg-gradient-to-r from-primary to-primary-container text-on-primary font-label text-sm font-semibold px-5 py-2.5 rounded-lg flex items-center gap-2 hover:opacity-95 transition-opacity active:scale-[0.98] cursor-pointer disabled:opacity-60 whitespace-nowrap shrink-0"
        >
          <span className="material-symbols-outlined text-lg">auto_fix_high</span>
          <span>{isExtracting ? 'Extracting...' : 'Extract Questions'}</span>
        </button>
      </section>

      {/* Split-Pane Quality Control Workspace */}
      <section className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
        {/* Left Pane: Original Source Preview */}
        <div className="lg:col-span-5 bg-surface-container-low rounded-xl p-5 flex flex-col gap-4 border border-outline-variant/15">
          <div className="flex items-center justify-between gap-2">
            <div className="flex items-center gap-2 min-w-0">
              <span className="material-symbols-outlined text-on-surface-variant text-lg">
                document_scanner
              </span>
              <h2 className="font-headline text-base font-bold text-on-surface truncate">
                Original Source Preview
              </h2>
            </div>

            <div className="flex items-center gap-1.5 font-label text-xs text-on-surface-variant bg-surface-container-lowest px-2.5 py-1 rounded-lg tabular-nums shrink-0">
              <button
                type="button"
                onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                disabled={currentPage <= 1}
                className="hover:text-primary disabled:opacity-40 cursor-pointer"
                aria-label="Previous page"
              >
                <span className="material-symbols-outlined text-base">
                  chevron_left
                </span>
              </button>
              <span>
                Page {Math.min(currentPage, totalPages)} / {totalPages}
              </span>
              <button
                type="button"
                onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                disabled={currentPage >= totalPages}
                className="hover:text-primary disabled:opacity-40 cursor-pointer"
                aria-label="Next page"
              >
                <span className="material-symbols-outlined text-base">
                  chevron_right
                </span>
              </button>
            </div>
          </div>

          {/* Scanned Question Paper Simulation or Uploaded Document Raw Text */}
          <div className="bg-surface-container-lowest rounded-lg p-6 shadow-sm relative overflow-hidden font-headline text-on-surface/90 text-sm leading-relaxed border border-outline-variant/15">
            {isDefaultJeePaper ? (
              <>
                <div className="flex justify-between items-center text-[11px] font-label text-on-surface-variant pb-3 mb-4 border-b border-outline-variant/20">
                  <span>JEE (MAIN) — PHYSICS PAPER</span>
                  <span>SECTION A · SET B</span>
                </div>

                {options.detectPassages && (
                  <div className="mb-4 p-3 bg-surface-container-low/70 rounded">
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

                <div className="mb-5 relative">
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

                <div className="mb-5">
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

                <div className="opacity-90">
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
            ) : (
              <div className="space-y-3">
                <div className="flex justify-between items-center text-[11px] font-label text-on-surface-variant pb-2 border-b border-outline-variant/20">
                  <span className="truncate">{activeDoc?.name}</span>
                  <span>{activeDoc?.fileType} SOURCE</span>
                </div>
                <pre className="whitespace-pre-wrap font-body text-xs text-on-surface-variant leading-relaxed max-h-96 overflow-y-auto">
                  {activeDoc?.rawTextPreview ||
                    questions
                      .map(
                        (q) =>
                          `${q.number}. ${q.stem}\n(A) ${q.options[0]}  (B) ${q.options[1]}\n(C) ${q.options[2]}  (D) ${q.options[3] || '[missing]'}`,
                      )
                      .join('\n\n')}
                </pre>
              </div>
            )}
          </div>
        </div>

        {/* Right Pane: Extracted Questions & Quality Control */}
        <div className="lg:col-span-7 bg-surface-container-low rounded-xl p-5 flex flex-col gap-4 border border-outline-variant/15">
          <div className="flex items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <span className="material-symbols-outlined text-primary text-lg">
                fact_check
              </span>
              <h2 className="font-headline text-base font-bold text-on-surface">
                Extracted Questions &amp; Quality Control
              </h2>
            </div>
            <span className="font-label text-xs text-on-surface-variant">
              Click any text to edit inline
            </span>
          </div>

          {/* Missing Option Warning Banner */}
          {missingQuestion && (
            <div className="bg-error-container text-on-error-container rounded-lg px-4 py-3 flex items-center justify-between gap-3">
              <div className="flex items-center gap-2.5">
                <span className="material-symbols-outlined text-xl shrink-0">
                  warning
                </span>
                <div>
                  <p className="font-label text-sm font-semibold">
                    Question {missingQuestion.number}: Missing Option (
                    {['A', 'B', 'C', 'D'][missingQuestion.missingOptionIndex ?? 3]}
                    )
                  </p>
                  <p className="font-body text-xs opacity-90">
                    OCR could not detect Option (
                    {['A', 'B', 'C', 'D'][missingQuestion.missingOptionIndex ?? 3]}
                    ) due to page margin cutoff. Please enter manually.
                  </p>
                </div>
              </div>
              <a
                href={`#q-${missingQuestion.id}`}
                className="font-label text-xs font-semibold underline whitespace-nowrap shrink-0"
              >
                Jump to Q{missingQuestion.number}
              </a>
            </div>
          )}

          {/* Question Cards */}
          <div className="flex flex-col gap-4">
            {questions.map((q) => {
              const hasMissing =
                q.missingOptionIndex !== undefined &&
                !q.options[q.missingOptionIndex]?.trim();
              const letters = ['A', 'B', 'C', 'D'] as const;

              return (
                <article
                  key={q.id}
                  id={`q-${q.id}`}
                  className="bg-surface-container-lowest rounded-xl p-5 flex flex-col gap-3 border border-outline-variant/15"
                >
                  <div className="flex items-center justify-between gap-2 flex-wrap">
                    <div className="flex items-center gap-2 flex-wrap">
                      <span className="font-label text-xs font-bold text-primary bg-primary-fixed/60 px-2.5 py-0.5 rounded-md tabular-nums">
                        Question {q.number}
                      </span>

                      {options.detectPassages && q.passageTitle && (
                        <span className="font-label text-xs font-medium text-on-tertiary-fixed bg-tertiary-fixed px-2.5 py-0.5 rounded-md flex items-center gap-1">
                          <span className="material-symbols-outlined text-sm">
                            link
                          </span>
                          Shared Passage #1
                        </span>
                      )}

                      {hasMissing && (
                        <span className="font-label text-xs font-medium text-on-error-container bg-error-container px-2.5 py-0.5 rounded-md">
                          Action Required
                        </span>
                      )}
                    </div>

                    <span className="font-label text-xs text-on-surface-variant tabular-nums">
                      Confidence: {q.confidence}%
                    </span>
                  </div>

                  {/* Amber OCR Highlight */}
                  {q.ocrCheckNote && !q.ocrVerified && (
                    <div className="bg-tertiary-fixed/40 text-on-tertiary-fixed rounded-lg px-3 py-2 flex items-center justify-between gap-2 text-xs font-label">
                      <span>{q.ocrCheckNote}</span>
                      <button
                        type="button"
                        onClick={() => {
                          updateQuestionField(q.id, {
                            ocrVerified: true,
                            confidence: 99,
                          });
                          onToast(`Verified OCR formula for Question ${q.number}`);
                        }}
                        className="text-on-tertiary-fixed-variant underline font-semibold ml-2 cursor-pointer shrink-0"
                      >
                        Confirm
                      </button>
                    </div>
                  )}

                  {/* Inline Editable Stem */}
                  <textarea
                    value={q.stem}
                    rows={2}
                    onChange={(e) =>
                      updateQuestionField(q.id, { stem: e.target.value })
                    }
                    className="editable-field w-full bg-transparent border-0 font-headline text-base text-on-surface leading-relaxed p-1.5 -m-1.5 resize-none focus:ring-0"
                    aria-label={`Question ${q.number} stem`}
                  />

                  {/* Options Grid */}
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 pt-1">
                    {letters.map((letter, idx) => {
                      const isMissingSlot =
                        q.missingOptionIndex === idx && !q.options[idx]?.trim();
                      return (
                        <div
                          key={letter}
                          className={`rounded-lg px-3 py-2 flex items-center gap-2 ${
                            isMissingSlot
                              ? 'bg-error-container/50'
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
                              isMissingSlot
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
                  </div>
                </article>
              );
            })}
          </div>
        </div>
      </section>

      {/* Fixed Bottom Action Bar */}
      <div className="fixed bottom-0 inset-x-0 z-30 bg-surface-container-lowest/90 backdrop-blur-xl border-t border-outline-variant/20 no-print">
        <div className="max-w-7xl mx-auto px-6 md:px-8 h-16 flex items-center justify-between gap-4">
          <p className="font-label text-xs text-on-surface-variant hidden sm:block tabular-nums">
            {Math.min(currentPage, totalPages)} of {totalPages} pages processed ·{' '}
            {questions.length} question{questions.length === 1 ? '' : 's'} shown
            in current viewport
          </p>
          <div className="flex items-center gap-3 ml-auto">
            <button
              type="button"
              onClick={() => {
                const baseName = activeDoc?.name ?? 'Extracted_Set.pdf';
                onSaveSet(
                  `${baseName.replace(/\.[^.]+$/, '')} (${questions.length} Qs)`,
                  baseName,
                  questions,
                );
              }}
              className="bg-surface-container-high text-primary font-label text-sm font-semibold px-4 sm:px-5 py-2.5 rounded-lg hover:bg-primary-fixed/60 transition-colors active:scale-[0.98] cursor-pointer whitespace-nowrap shrink-0"
            >
              Save Extracted Set
            </button>
            <button
              type="button"
              onClick={() => onSendToInserter(questions)}
              className="bg-gradient-to-r from-primary to-primary-container text-on-primary font-label text-sm font-semibold px-4 sm:px-5 py-2.5 rounded-lg flex items-center gap-2 hover:opacity-95 transition-opacity active:scale-[0.98] cursor-pointer whitespace-nowrap shrink-0"
            >
              <span>Send to PPT Inserter</span>
              <span className="material-symbols-outlined text-lg">
                arrow_forward
              </span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

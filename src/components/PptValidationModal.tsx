import type { PptValidationReport } from '../types';

interface PptValidationModalProps {
  open: boolean;
  actionMode: 'download' | 'generate' | 'drive';
  deckFileName: string;
  templateFileName: string;
  isUploadedMaster: boolean;
  report: PptValidationReport;
  isGenerating: boolean;
  onClose: () => void;
  onJumpToSlide: (slideIndex: number) => void;
  onFixContrastToWhite: () => void;
  onConfirmExport: () => void;
}

export function PptValidationModal({
  open,
  actionMode,
  deckFileName,
  templateFileName,
  isUploadedMaster,
  report,
  isGenerating,
  onClose,
  onJumpToSlide,
  onFixContrastToWhite,
  onConfirmExport,
}: PptValidationModalProps) {
  if (!open) return null;

  const hasErrors =
    report.missingOptionsCount > 0 ||
    report.contrastIssuesCount > 0 ||
    report.flaggedItems.some((f) => f.severity === 'error');
  const hasAnyReview = report.reviewRequiredCount > 0 || report.contrastIssuesCount > 0;

  const confirmLabel =
    actionMode === 'drive'
      ? hasAnyReview
        ? 'Proceed & Save to Drive'
        : 'Confirm & Save to Drive'
      : actionMode === 'generate'
        ? hasAnyReview
          ? 'Proceed & Generate PPTX'
          : 'Confirm & Generate PPTX'
        : hasAnyReview
          ? 'Export & Download PPTX'
          : 'Confirm & Download PPTX';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 backdrop-blur-sm p-3 sm:p-5"
      role="dialog"
      aria-modal="true"
      aria-labelledby="ppt-validation-modal-title"
    >
      <div className="w-full max-w-2xl max-h-[90vh] flex flex-col rounded-2xl bg-surface-container-lowest border border-outline-variant/25 shadow-2xl overflow-hidden">
        {/* Header */}
        <div className="px-5 py-4 border-b border-outline-variant/15 flex items-start justify-between gap-3">
          <div className="min-w-0">
            <div className="flex items-center gap-2 flex-wrap">
              <span
                className={`material-symbols-outlined text-[20px] shrink-0 ${
                  !hasAnyReview
                    ? 'text-emerald-400'
                    : hasErrors
                      ? 'text-error'
                      : 'text-amber-400'
                }`}
              >
                {!hasAnyReview ? 'verified' : hasErrors ? 'error' : 'rule'}
              </span>
              <h2
                id="ppt-validation-modal-title"
                className="font-headline text-lg sm:text-xl font-semibold text-on-surface"
              >
                Pre-Generation Validation Report
              </h2>
              <span
                className={`px-2 py-0.5 rounded text-[11px] font-label font-semibold ${
                  !hasAnyReview
                    ? 'bg-emerald-500/15 text-emerald-400'
                    : hasErrors
                      ? 'bg-error-container/80 text-on-error-container'
                      : 'bg-amber-500/15 text-amber-400'
                }`}
              >
                {!hasAnyReview
                  ? 'All Checks Passed'
                  : `${report.reviewRequiredCount + report.contrastIssuesCount} Item${report.reviewRequiredCount + report.contrastIssuesCount === 1 ? '' : 's'} to Review`}
              </span>
            </div>
            <p className="mt-1 text-xs font-label text-on-surface-variant truncate">
              {deckFileName} ·{' '}
              {isUploadedMaster
                ? `Master Template: ${templateFileName}`
                : `Built-in Layout: ${templateFileName}`}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close validation report"
            className="w-8 h-8 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-low hover:text-on-surface cursor-pointer shrink-0"
          >
            <span className="material-symbols-outlined text-[20px]">close</span>
          </button>
        </div>

        {/* Body */}
        <div className="p-5 overflow-y-auto space-y-4">
          {/* 5 Core Validation Metrics */}
          <div className="grid grid-cols-2 sm:grid-cols-5 gap-2.5">
            <div className="rounded-xl bg-surface-container-low p-3 border border-outline-variant/10">
              <span className="block text-[11px] font-label text-on-surface-variant">
                Total Questions
              </span>
              <span className="mt-0.5 block font-headline text-xl font-bold text-on-surface tabular-nums">
                {report.totalQuestions}
              </span>
            </div>
            <div className="rounded-xl bg-surface-container-low p-3 border border-outline-variant/10">
              <span className="block text-[11px] font-label text-on-surface-variant">
                Complete
              </span>
              <span className="mt-0.5 block font-headline text-xl font-bold text-emerald-400 tabular-nums">
                {report.completeQuestions}
              </span>
            </div>
            <div className="rounded-xl bg-surface-container-low p-3 border border-outline-variant/10">
              <span className="block text-[11px] font-label text-on-surface-variant">
                Needs Review
              </span>
              <span
                className={`mt-0.5 block font-headline text-xl font-bold tabular-nums ${
                  report.reviewRequiredCount > 0
                    ? 'text-amber-400'
                    : 'text-on-surface'
                }`}
              >
                {report.reviewRequiredCount}
              </span>
            </div>
            <div className="rounded-xl bg-surface-container-low p-3 border border-outline-variant/10">
              <span className="block text-[11px] font-label text-on-surface-variant">
                Duplicates
              </span>
              <span
                className={`mt-0.5 block font-headline text-xl font-bold tabular-nums ${
                  report.duplicateQuestions > 0
                    ? 'text-amber-400'
                    : 'text-on-surface'
                }`}
              >
                {report.duplicateQuestions}
              </span>
            </div>
            <div className="col-span-2 sm:col-span-1 rounded-xl bg-surface-container-low p-3 border border-primary/25">
              <span className="block text-[11px] font-label text-on-surface-variant">
                Question Slides
              </span>
              <span className="mt-0.5 block font-headline text-xl font-bold text-primary tabular-nums">
                {report.expectedQuestionSlides}
              </span>
              {report.auxiliarySlides > 0 && (
                <span className="block text-[10px] font-label text-on-surface-variant">
                  +{report.auxiliarySlides} extra ({report.totalExpectedSlides}{' '}
                  total)
                </span>
              )}
            </div>
          </div>

          {/* Contrast & Structural Integrity Strip */}
          <div className="rounded-xl bg-surface-container-low p-3.5 border border-outline-variant/15 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 text-xs font-label text-on-surface">
                <span
                  className="inline-flex items-center justify-center w-6 h-6 rounded border border-outline-variant/30 text-[11px] font-bold"
                  style={{
                    backgroundColor: report.effectiveBgHex,
                    color: report.effectiveTextHex,
                  }}
                >
                  Aa
                </span>
                <span>
                  Text Contrast:{' '}
                  <strong className="tabular-nums">
                    {report.contrastRatio}:1
                  </strong>{' '}
                  ({report.effectiveTextHex} on {report.effectiveBgHex})
                </span>
              </div>
              {report.contrastIssuesCount > 0 ? (
                <button
                  type="button"
                  onClick={onFixContrastToWhite}
                  className="px-2.5 py-1 rounded-lg bg-primary text-on-primary text-[11px] font-label font-semibold hover:opacity-90 cursor-pointer"
                >
                  Set White Text (#FFFFFF)
                </button>
              ) : (
                <span className="text-[11px] font-label font-semibold text-emerald-400">
                  Readable Contrast Verified
                </span>
              )}
            </div>

            <div className="flex flex-wrap gap-3 text-[11px] font-label text-on-surface-variant pt-1 border-t border-outline-variant/10">
              <span>
                Missing options:{' '}
                <strong
                  className={
                    report.missingOptionsCount > 0
                      ? 'text-error'
                      : 'text-on-surface'
                  }
                >
                  {report.missingOptionsCount}
                </strong>
              </span>
              <span>
                Overflow warnings:{' '}
                <strong
                  className={
                    report.overflowCount > 0
                      ? 'text-amber-400'
                      : 'text-on-surface'
                  }
                >
                  {report.overflowCount}
                </strong>
              </span>
              <span>
                Sequence checks:{' '}
                <strong
                  className={
                    report.sequenceIssuesCount > 0
                      ? 'text-amber-400'
                      : 'text-on-surface'
                  }
                >
                  {report.sequenceIssuesCount === 0
                    ? 'In order'
                    : `${report.sequenceIssuesCount} alert${report.sequenceIssuesCount === 1 ? '' : 's'}`}
                </strong>
              </span>
            </div>
          </div>

          {/* Flagged Questions Review List */}
          {report.flaggedItems.length > 0 ? (
            <div className="space-y-2">
              <h3 className="text-xs font-label uppercase tracking-wider font-semibold text-on-surface-variant">
                Flagged Questions Requiring Review ({report.flaggedItems.length})
              </h3>
              <div className="space-y-2 max-h-56 overflow-y-auto pr-1">
                {report.flaggedItems.map((item) => (
                  <div
                    key={item.id}
                    className="rounded-xl bg-surface-container-low p-3 border border-outline-variant/15 flex items-start justify-between gap-3"
                  >
                    <div className="min-w-0 space-y-1">
                      <div className="flex items-center gap-2 flex-wrap">
                        <span
                          className={`material-symbols-outlined text-[15px] shrink-0 ${
                            item.severity === 'error'
                              ? 'text-error'
                              : 'text-amber-400'
                          }`}
                        >
                          {item.severity === 'error' ? 'error' : 'warning'}
                        </span>
                        <span className="text-xs font-label font-semibold text-on-surface">
                          Q.{item.questionNumber} · {item.slideLabel}
                        </span>
                      </div>
                      <p className="text-xs text-on-surface-variant line-clamp-2 break-words">
                        {item.stemPreview}
                      </p>
                      <div className="flex flex-wrap gap-1.5 pt-0.5">
                        {item.reasons.map((reason) => (
                          <span
                            key={reason}
                            className={`px-2 py-0.5 rounded text-[10px] font-label font-medium ${
                              item.severity === 'error'
                                ? 'bg-error-container/70 text-on-error-container'
                                : 'bg-surface-container-high text-on-surface-variant'
                            }`}
                          >
                            {reason}
                          </span>
                        ))}
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => onJumpToSlide(item.slideIndex)}
                      className="px-2.5 py-1.5 rounded-lg bg-surface-container-high hover:bg-surface-variant text-primary text-[11px] font-label font-semibold shrink-0 cursor-pointer"
                    >
                      Inspect Slide {item.slideIndex}
                    </button>
                  </div>
                ))}
              </div>
            </div>
          ) : (
            <div className="rounded-xl bg-emerald-500/10 border border-emerald-500/20 px-4 py-3 text-xs font-label text-emerald-300 flex items-center gap-2">
              <span className="material-symbols-outlined text-[18px] shrink-0">
                check_circle
              </span>
              <span>
                Every question is complete with attached options, verified
                numbering sequence, readable text colour contrast, and zero
                overflow. Ready for clean 1-question-per-slide export.
              </span>
            </div>
          )}
        </div>

        {/* Footer Actions */}
        <div className="px-5 py-3.5 border-t border-outline-variant/15 flex flex-wrap items-center justify-end gap-2.5 bg-surface-container-low/50">
          <button
            type="button"
            onClick={onClose}
            disabled={isGenerating}
            className="min-h-[40px] px-4 py-2 rounded-xl bg-surface-container-high hover:bg-surface-variant text-on-surface font-label font-semibold text-xs sm:text-sm cursor-pointer disabled:opacity-50"
          >
            Review &amp; Edit First
          </button>
          <button
            type="button"
            onClick={onConfirmExport}
            disabled={isGenerating}
            className="min-h-[40px] px-5 py-2 rounded-xl bg-gradient-to-r from-primary to-primary-container text-on-primary font-label font-semibold text-xs sm:text-sm flex items-center gap-2 shadow-sm hover:opacity-95 cursor-pointer disabled:opacity-50"
          >
            <span className="material-symbols-outlined text-[18px]">
              {actionMode === 'drive' ? 'add_to_drive' : 'download'}
            </span>
            <span>{confirmLabel}</span>
          </button>
        </div>
      </div>
    </div>
  );
}

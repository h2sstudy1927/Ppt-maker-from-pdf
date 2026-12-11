import { useEffect, useState } from 'react';
import type {
  ExtractedQuestion,
  WorkspaceOutputArtifact,
  WorkspaceUploadedFile,
} from '../types';
import { renderScriptedText } from '../utils/mathText';
import {
  buildQuestionSlideLines,
  getPresetPlacementBox,
  resolveSafeTextColorHex,
} from '../utils/slideDeckEngine';
import { formatExactBytes } from '../utils/storageEngine';

interface WorkspacePreviewModalProps {
  uploadedFile: WorkspaceUploadedFile | null;
  outputArtifact: WorkspaceOutputArtifact | null;
  onClose: () => void;
  onDownloadOutput?: (artifact: WorkspaceOutputArtifact) => void;
  onRegenerateOutput?: (
    artifact: WorkspaceOutputArtifact,
    updatedQuestions: ExtractedQuestion[],
  ) => Promise<void>;
}

export function WorkspacePreviewModal({
  uploadedFile,
  outputArtifact,
  onClose,
  onDownloadOutput,
  onRegenerateOutput,
}: WorkspacePreviewModalProps) {
  const [slideIdx, setSlideIdx] = useState(0);
  const [pageIdx, setPageIdx] = useState(0);
  const [tab, setTab] = useState<'rendered' | 'questions' | 'raw'>('rendered');
  const [outputTab, setOutputTab] = useState<'preview' | 'edit'>('preview');
  const [draftQuestions, setDraftQuestions] = useState<ExtractedQuestion[]>([]);
  const [hasEdits, setHasEdits] = useState(false);
  const [isRegenerating, setIsRegenerating] = useState(false);

  useEffect(() => {
    setSlideIdx(0);
    setPageIdx(0);
    setTab('rendered');
    setOutputTab('preview');
    setDraftQuestions(
      outputArtifact?.questions.map((q) => ({
        ...q,
        options: [...q.options] as [string, string, string, string],
      })) ?? [],
    );
    setHasEdits(false);
  }, [uploadedFile?.id, outputArtifact?.id, outputArtifact?.createdAt]);

  useEffect(() => {
    if (!uploadedFile && !outputArtifact) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [uploadedFile, outputArtifact, onClose]);

  if (!uploadedFile && !outputArtifact) return null;

  const isOutputPptx = outputArtifact?.format === 'PPTX';
  const slidePlan = outputArtifact?.slidePlan ?? [];
  const activeSlidePlan = slidePlan[slideIdx];

  const renderPptxSlideCanvas = () => {
    if (!outputArtifact || !activeSlidePlan) return null;
    const tpl = outputArtifact.template;
    const cfg = outputArtifact.pptxConfig;
    const tplSlideIdx = cfg?.selectedSlideIdx ?? 1;
    const tplSlide =
      tpl?.slides.find((s) => s.index === tplSlideIdx) ?? tpl?.slides[0];
    const hasFullBleedImg = Boolean(
      tplSlide?.images?.some(
        (img) => img.isBackground || (img.wPct >= 90 && img.hPct >= 90),
      ),
    );
    const bgHex =
      tplSlide?.bgColorHex ??
      (cfg?.placementMode === 'right-half' || cfg?.placementMode === 'left-half'
        ? '#000000'
        : '#10131F');
    const textHex = resolveSafeTextColorHex({
      bgHex,
      explicitUserHex: cfg?.textColorHex,
      hasFullBleedImageBg: hasFullBleedImg,
    });
    const optHex = resolveSafeTextColorHex({
      bgHex,
      explicitUserHex: cfg?.optionColorHex ?? cfg?.textColorHex,
      hasFullBleedImageBg: hasFullBleedImg,
    });
    const qBoxIdx = tplSlide?.suggestedMapping?.questionBoxIndex;
    const detectedQuestionBox =
      cfg?.placementMode === 'template' &&
      typeof qBoxIdx === 'number' &&
      qBoxIdx >= 0
        ? tplSlide?.textBoxes?.[qBoxIdx]
        : undefined;
    const box = detectedQuestionBox
      ? {
          xPct: detectedQuestionBox.xPct,
          yPct: detectedQuestionBox.yPct,
          wPct: detectedQuestionBox.wPct,
          hPct: detectedQuestionBox.hPct,
        }
      : getPresetPlacementBox(cfg?.placementMode ?? 'right-half');
    const { combined } =
      activeSlidePlan.kind === 'question'
        ? buildQuestionSlideLines({
            questions: activeSlidePlan.questions,
            optionLayout: cfg?.optionLayout ?? 'stacked',
            includePassages: true,
            customStyle: {
              fontFamily: cfg?.fontFamily,
              questionFontSizePt: cfg?.questionFontSizePt,
              optionFontSizePt: cfg?.optionFontSizePt,
              textColorHex: textHex,
              optionColorHex: optHex,
              boldStem: cfg?.boldStem,
              boldOptions: cfg?.boldOptions,
              italicStem: cfg?.italicStem,
              align: cfg?.align,
              questionHeading: cfg?.questionHeading,
            },
          })
        : {
            combined: [
              { text: activeSlidePlan.title, kind: 'title' as const },
              ...(activeSlidePlan.lines ?? []).map((l) => ({
                text: l,
                kind: 'body' as const,
              })),
            ],
          };

    return (
      <div className="space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-2 text-xs font-label text-on-surface-variant">
          <span className="tabular-nums">
            Slide {slideIdx + 1} of {slidePlan.length} · {activeSlidePlan.title}
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={slideIdx <= 0}
              onClick={() => setSlideIdx((i) => Math.max(0, i - 1))}
              className="px-3 py-1.5 min-h-[36px] rounded-lg bg-surface-container-high hover:bg-surface-variant disabled:opacity-40 text-on-surface font-medium cursor-pointer whitespace-nowrap"
            >
              Previous
            </button>
            <button
              type="button"
              disabled={slideIdx >= slidePlan.length - 1}
              onClick={() =>
                setSlideIdx((i) => Math.min(slidePlan.length - 1, i + 1))
              }
              className="px-3 py-1.5 min-h-[36px] rounded-lg bg-surface-container-high hover:bg-surface-variant disabled:opacity-40 text-on-surface font-medium cursor-pointer whitespace-nowrap"
            >
              Next
            </button>
          </div>
        </div>

        <div
          className="relative w-full aspect-video rounded-xl overflow-hidden border border-outline-variant/30 shadow-2xl"
          style={{ backgroundColor: bgHex }}
        >
          {/* Preserved Master Template Images / Logos / Backgrounds */}
          {tplSlide?.images?.map((img, idx) => (
            <img
              key={`${img.name ?? 'img'}-${idx}`}
              src={img.src}
              alt={img.name ?? 'Template graphic'}
              referrerPolicy="no-referrer"
              className="absolute pointer-events-none select-none object-contain"
              style={{
                left: `${img.xPct}%`,
                top: `${img.yPct}%`,
                width: `${img.wPct}%`,
                height: `${img.hPct}%`,
                objectFit: img.isBackground ? 'cover' : 'contain',
              }}
            />
          ))}

          {/* Placed Question & Options Box */}
          <div
            className="absolute overflow-y-auto p-3 sm:p-4"
            style={{
              left: `${box.xPct}%`,
              top: `${box.yPct}%`,
              width: `${box.wPct}%`,
              height: `${box.hPct}%`,
              fontFamily: cfg?.fontFamily || 'Arial, sans-serif',
              textAlign: cfg?.align || 'left',
            }}
          >
            <div className="space-y-1.5">
              {combined.map((line, lIdx) => {
                const isOpt = line.kind === 'option';
                const isHeading = line.kind === 'heading' || line.kind === 'title';
                const pt = isOpt
                  ? cfg?.optionFontSizePt ?? 22
                  : cfg?.questionFontSizePt ?? 24;
                const scaledPx = Math.max(10, Math.min(22, Math.round(pt * 0.62)));
                return (
                  <p
                    key={lIdx}
                    className="leading-snug break-words"
                    style={{
                      color: isOpt ? optHex : textHex,
                      fontSize: `${scaledPx}px`,
                      fontWeight:
                        isHeading || (line.kind === 'stem' && cfg?.boldStem) || (isOpt && cfg?.boldOptions)
                          ? 700
                          : 400,
                      fontStyle:
                        line.kind === 'stem' && cfg?.italicStem ? 'italic' : 'normal',
                    }}
                  >
                    {renderScriptedText(line.text)}
                  </p>
                );
              })}
            </div>
          </div>
        </div>
      </div>
    );
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-3 sm:p-6 bg-black/70 backdrop-blur-sm"
      role="dialog"
      aria-modal="true"
      aria-label="Document Preview"
      onClick={onClose}
    >
      <div
        className="w-full max-w-4xl max-h-[90dvh] flex flex-col rounded-2xl bg-surface-container-low border border-outline-variant/30 shadow-2xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-4 px-5 py-4 border-b border-outline-variant/20 bg-surface-container">
          <div className="min-w-0">
            <h3 className="font-headline text-base sm:text-lg font-semibold text-on-surface truncate">
              {outputArtifact ? outputArtifact.fileName : uploadedFile?.name}
            </h3>
            <p className="font-label text-xs text-on-surface-variant tabular-nums">
              {outputArtifact ? (
                <>
                  {outputArtifact.format} · {formatExactBytes(outputArtifact.sizeBytes)} ·{' '}
                  {outputArtifact.slideCount
                    ? `${outputArtifact.slideCount} slides`
                    : `${outputArtifact.questionCount} questions`}
                </>
              ) : (
                uploadedFile && (
                  <>
                    {uploadedFile.format} · {formatExactBytes(uploadedFile.sizeBytes)}
                    {uploadedFile.parsedQuestions.length > 0 &&
                      ` · ${uploadedFile.parsedQuestions.length} parsed questions`}
                    {uploadedFile.slideCount && ` · ${uploadedFile.slideCount} template slides`}
                  </>
                )
              )}
            </p>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {outputArtifact && onDownloadOutput && (
              <button
                type="button"
                onClick={() => onDownloadOutput(outputArtifact)}
                className="inline-flex items-center gap-1.5 px-3.5 min-h-[38px] rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white font-label text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap"
              >
                <span className="material-symbols-outlined text-[16px]">download</span>
                <span>Download</span>
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              aria-label="Close preview"
              className="inline-flex items-center justify-center w-9 h-9 rounded-lg text-on-surface-variant hover:text-on-surface hover:bg-surface-container-high cursor-pointer"
            >
              <span className="material-symbols-outlined text-[20px]">close</span>
            </button>
          </div>
        </div>

        {/* Sub-navigation for uploaded files */}
        {uploadedFile && (
          <div className="flex items-center gap-2 px-5 py-2.5 border-b border-outline-variant/15 bg-surface-container-lowest">
            <button
              type="button"
              onClick={() => setTab('rendered')}
              className={`px-3 py-1.5 rounded-md font-label text-xs font-medium cursor-pointer transition-colors ${
                tab === 'rendered'
                  ? 'bg-surface-container-high text-on-surface'
                  : 'text-on-surface-variant hover:text-on-surface'
              }`}
            >
              {uploadedFile.pptxTemplate
                ? 'Template Slides'
                : uploadedFile.imageDataUrl
                  ? 'Image'
                  : uploadedFile.pageImages?.length
                    ? 'Source Pages'
                    : 'Document Summary'}
            </button>
            {uploadedFile.parsedQuestions.length > 0 && (
              <button
                type="button"
                onClick={() => setTab('questions')}
                className={`px-3 py-1.5 rounded-md font-label text-xs font-medium cursor-pointer transition-colors tabular-nums ${
                  tab === 'questions'
                    ? 'bg-surface-container-high text-on-surface'
                    : 'text-on-surface-variant hover:text-on-surface'
                }`}
              >
                Extracted Questions ({uploadedFile.parsedQuestions.length})
              </button>
            )}
            {uploadedFile.rawText && (
              <button
                type="button"
                onClick={() => setTab('raw')}
                className={`px-3 py-1.5 rounded-md font-label text-xs font-medium cursor-pointer transition-colors ${
                  tab === 'raw'
                    ? 'bg-surface-container-high text-on-surface'
                    : 'text-on-surface-variant hover:text-on-surface'
                }`}
              >
                Raw Text
              </button>
            )}
          </div>
        )}

        {/* Sub-navigation for generated outputs (Preview + Inline QC Editor) */}
        {outputArtifact && outputArtifact.questions.length > 0 && (
          <div className="flex flex-wrap items-center justify-between gap-2 px-5 py-2.5 border-b border-outline-variant/15 bg-surface-container-lowest">
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setOutputTab('preview')}
                className={`px-3 py-1.5 rounded-md font-label text-xs font-medium cursor-pointer transition-colors ${
                  outputTab === 'preview'
                    ? 'bg-surface-container-high text-on-surface'
                    : 'text-on-surface-variant hover:text-on-surface'
                }`}
              >
                {isOutputPptx ? 'Slide Preview' : 'Document Preview'}
              </button>
              <button
                type="button"
                onClick={() => setOutputTab('edit')}
                className={`px-3 py-1.5 rounded-md font-label text-xs font-medium cursor-pointer transition-colors tabular-nums ${
                  outputTab === 'edit'
                    ? 'bg-surface-container-high text-on-surface'
                    : 'text-on-surface-variant hover:text-on-surface'
                }`}
              >
                Review &amp; Edit Questions ({draftQuestions.length})
              </button>
            </div>

            {outputTab === 'edit' && onRegenerateOutput && hasEdits && (
              <button
                type="button"
                disabled={isRegenerating}
                onClick={async () => {
                  setIsRegenerating(true);
                  try {
                    await onRegenerateOutput(outputArtifact, draftQuestions);
                    setHasEdits(false);
                    setOutputTab('preview');
                  } finally {
                    setIsRegenerating(false);
                  }
                }}
                className="inline-flex items-center gap-1.5 px-3.5 min-h-[34px] rounded-lg bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white font-label text-xs font-semibold cursor-pointer whitespace-nowrap"
              >
                <span className="material-symbols-outlined text-[15px]">
                  autorenew
                </span>
                <span>
                  {isRegenerating ? 'Rebuilding...' : 'Save & Regenerate File'}
                </span>
              </button>
            )}
          </div>
        )}

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-5 space-y-5">
          {/* Output Artifact Inline QC Question Editor */}
          {outputArtifact && outputTab === 'edit' && (
            <div className="space-y-4">
              {outputArtifact.qcWarnings.length > 0 && (
                <div className="rounded-lg bg-surface-container border border-amber-500/35 p-3.5 space-y-1.5">
                  <p className="font-label text-xs font-semibold text-amber-400">
                    Quality Control Notes ({outputArtifact.qcWarnings.length})
                  </p>
                  <ul className="list-disc pl-4 text-xs text-on-surface-variant space-y-1">
                    {outputArtifact.qcWarnings.slice(0, 12).map((w) => (
                      <li key={w.id}>{w.message}</li>
                    ))}
                  </ul>
                </div>
              )}

              {draftQuestions.slice(0, 60).map((q, qIdx) => (
                <div
                  key={q.id || qIdx}
                  className="p-4 rounded-xl bg-surface-container-lowest border border-outline-variant/25 space-y-2.5"
                >
                  <div className="flex items-center justify-between gap-2 text-xs font-label text-on-surface-variant">
                    <span className="font-semibold text-indigo-400 tabular-nums">
                      Question {q.number}
                    </span>
                    {q.sourceFileName && (
                      <span className="truncate">{q.sourceFileName}</span>
                    )}
                  </div>
                  <textarea
                    rows={2}
                    value={q.stem}
                    onChange={(e) => {
                      const val = e.target.value;
                      setHasEdits(true);
                      setDraftQuestions((prev) =>
                        prev.map((item, i) =>
                          i === qIdx ? { ...item, stem: val } : item,
                        ),
                      );
                    }}
                    className="w-full rounded-lg bg-surface-container border border-outline-variant/30 px-3 py-2 text-xs sm:text-sm text-on-surface focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  />
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                    {(['A', 'B', 'C', 'D'] as const).map((letter, optIdx) => (
                      <div key={letter} className="flex items-center gap-2">
                        <span className="font-label text-xs font-semibold text-on-surface-variant w-6 shrink-0">
                          ({letter})
                        </span>
                        <input
                          type="text"
                          value={q.options[optIdx] ?? ''}
                          placeholder={`Option ${letter}`}
                          onChange={(e) => {
                            const val = e.target.value;
                            setHasEdits(true);
                            setDraftQuestions((prev) =>
                              prev.map((item, i) => {
                                if (i !== qIdx) return item;
                                const nextOpts = [...item.options] as [
                                  string,
                                  string,
                                  string,
                                  string,
                                ];
                                nextOpts[optIdx] = val;
                                return { ...item, options: nextOpts };
                              }),
                            );
                          }}
                          className="flex-1 min-w-0 h-9 px-2.5 rounded-md bg-surface-container border border-outline-variant/30 text-xs text-on-surface focus:outline-none focus:ring-2 focus:ring-indigo-500"
                        />
                      </div>
                    ))}
                  </div>
                </div>
              ))}
            </div>
          )}

          {/* Output Artifact Preview */}
          {outputArtifact && outputTab === 'preview' && isOutputPptx && renderPptxSlideCanvas()}

          {outputArtifact && outputTab === 'preview' && !isOutputPptx && (
            <div className="space-y-4">
              {outputArtifact.questions.slice(0, 60).map((q, idx) => (
                <div
                  key={q.id || idx}
                  className="pb-4 border-b border-outline-variant/15 last:border-b-0 space-y-2"
                >
                  <p className="font-body text-sm text-on-surface leading-relaxed">
                    <span className="font-semibold text-indigo-400 mr-2 tabular-nums">
                      {q.number}.
                    </span>
                    {renderScriptedText(q.stem)}
                  </p>
                  {q.options.some((o) => Boolean(o?.trim())) && (
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5 pl-5 text-xs text-on-surface-variant">
                      {q.options.map((opt, oIdx) =>
                        opt?.trim() ? (
                          <p key={oIdx}>
                            <span className="font-semibold text-on-surface mr-1">
                              ({['A', 'B', 'C', 'D'][oIdx]})
                            </span>
                            {renderScriptedText(opt)}
                          </p>
                        ) : null,
                      )}
                    </div>
                  )}
                  {q.explanation && (
                    <p className="pl-5 text-xs text-emerald-400">
                      Explanation: {q.explanation}
                    </p>
                  )}
                </div>
              ))}
              {outputArtifact.questions.length > 60 && (
                <p className="text-xs text-on-surface-variant">
                  Showing first 60 of {outputArtifact.questions.length} questions. Download the file to view the complete document.
                </p>
              )}
            </div>
          )}

          {/* Uploaded File Preview */}
          {uploadedFile && tab === 'rendered' && (
            <div className="space-y-4">
              {uploadedFile.aiSummary && (
                <p className="text-sm text-on-surface-variant leading-relaxed">
                  {uploadedFile.aiSummary}
                </p>
              )}

              {uploadedFile.imageDataUrl && (
                <img
                  src={uploadedFile.imageDataUrl}
                  alt={uploadedFile.name}
                  referrerPolicy="no-referrer"
                  className="max-h-[60vh] mx-auto rounded-lg border border-outline-variant/25 object-contain"
                />
              )}

              {uploadedFile.pageImages && uploadedFile.pageImages.length > 0 && (
                <div className="space-y-3">
                  <div className="flex items-center justify-between text-xs font-label text-on-surface-variant">
                    <span className="tabular-nums">
                      Page {pageIdx + 1} of {uploadedFile.pageImages.length}
                    </span>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        disabled={pageIdx <= 0}
                        onClick={() => setPageIdx((p) => Math.max(0, p - 1))}
                        className="px-3 py-1 rounded bg-surface-container-high disabled:opacity-40 text-on-surface cursor-pointer"
                      >
                        Prev
                      </button>
                      <button
                        type="button"
                        disabled={pageIdx >= uploadedFile.pageImages.length - 1}
                        onClick={() =>
                          setPageIdx((p) =>
                            Math.min(uploadedFile.pageImages!.length - 1, p + 1),
                          )
                        }
                        className="px-3 py-1 rounded bg-surface-container-high disabled:opacity-40 text-on-surface cursor-pointer"
                      >
                        Next
                      </button>
                    </div>
                  </div>
                  <img
                    src={uploadedFile.pageImages[pageIdx]}
                    alt={`${uploadedFile.name} page ${pageIdx + 1}`}
                    referrerPolicy="no-referrer"
                    className="max-h-[58vh] mx-auto rounded-lg border border-outline-variant/25 bg-white object-contain"
                  />
                </div>
              )}

              {uploadedFile.pptxTemplate && (
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  {uploadedFile.pptxTemplate.slides.map((s) => (
                    <div
                      key={s.index}
                      className="rounded-xl border border-outline-variant/25 overflow-hidden bg-surface-container-lowest"
                    >
                      <div
                        className="relative aspect-video w-full overflow-hidden"
                        style={{ backgroundColor: s.bgColorHex || '#111827' }}
                      >
                        {s.images?.map((img, i) => (
                          <img
                            key={i}
                            src={img.src}
                            alt={img.name ?? 'Slide layer'}
                            referrerPolicy="no-referrer"
                            className="absolute pointer-events-none"
                            style={{
                              left: `${img.xPct}%`,
                              top: `${img.yPct}%`,
                              width: `${img.wPct}%`,
                              height: `${img.hPct}%`,
                              objectFit: img.isBackground ? 'cover' : 'contain',
                            }}
                          />
                        ))}
                        {s.textBoxes?.map((tb, i) => (
                          <div
                            key={i}
                            className="absolute border border-dashed border-indigo-400/50 px-1 py-0.5 text-[9px] text-white/80 overflow-hidden"
                            style={{
                              left: `${tb.xPct}%`,
                              top: `${tb.yPct}%`,
                              width: `${tb.wPct}%`,
                              height: `${tb.hPct}%`,
                            }}
                          >
                            {tb.sampleText || tb.name}
                          </div>
                        ))}
                      </div>
                      <div className="px-3 py-2 text-xs font-label text-on-surface-variant flex items-center justify-between">
                        <span>
                          Slide {s.index} · {s.label}
                        </span>
                        <span className="tabular-nums">
                          {s.textBoxes?.length ?? 0} text boxes
                        </span>
                      </div>
                    </div>
                  ))}
                </div>
              )}

              {!uploadedFile.imageDataUrl &&
                !uploadedFile.pageImages?.length &&
                !uploadedFile.pptxTemplate && (
                  <pre className="whitespace-pre-wrap font-body text-xs text-on-surface-variant bg-surface-container-lowest p-4 rounded-xl border border-outline-variant/20 max-h-[55vh] overflow-y-auto">
                    {uploadedFile.rawText.slice(0, 12000) ||
                      'No plain text preview extracted for this file.'}
                  </pre>
                )}
            </div>
          )}

          {uploadedFile && tab === 'questions' && (
            <div className="space-y-4">
              {uploadedFile.parsedQuestions.slice(0, 60).map((q, idx) => (
                <div
                  key={q.id || idx}
                  className="pb-4 border-b border-outline-variant/15 last:border-b-0 space-y-1.5"
                >
                  <p className="text-sm text-on-surface leading-relaxed">
                    <span className="font-semibold text-indigo-400 mr-2 tabular-nums">
                      {q.number}.
                    </span>
                    {renderScriptedText(q.stem)}
                  </p>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-1 pl-5 text-xs text-on-surface-variant">
                    {q.options.map((opt, oIdx) =>
                      opt?.trim() ? (
                        <p key={oIdx}>
                          <span className="font-semibold text-on-surface mr-1">
                            ({['A', 'B', 'C', 'D'][oIdx]})
                          </span>
                          {renderScriptedText(opt)}
                        </p>
                      ) : null,
                    )}
                  </div>
                </div>
              ))}
            </div>
          )}

          {uploadedFile && tab === 'raw' && (
            <pre className="whitespace-pre-wrap font-mono text-xs text-on-surface-variant bg-surface-container-lowest p-4 rounded-xl border border-outline-variant/20 max-h-[60vh] overflow-y-auto">
              {uploadedFile.rawText.slice(0, 25000)}
            </pre>
          )}
        </div>
      </div>
    </div>
  );
}

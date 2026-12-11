import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type DragEvent,
  type KeyboardEvent,
} from 'react';
import type {
  AiWorkspaceTaskPlan,
  ExtractedQuestion,
  PptxTemplate,
  QuestionSet,
  ThemeMode,
  WorkspaceConversationMessage,
  WorkspaceFileRole,
  WorkspaceOutputArtifact,
  WorkspacePptxConfig,
  WorkspaceTaskStep,
  WorkspaceUploadedFile,
} from '../types';
import {
  ALL_WORKSPACE_ROLES,
  analyzeWorkspaceFilesWithGemini,
  DEFAULT_WORKSPACE_PPTX_CONFIG,
  detectWorkspaceFileFormat,
  executeWorkspaceTaskPlan,
  parseWorkspaceFile,
  planWorkspaceTaskWithGemini,
  regenerateWorkspaceOutputArtifact,
  WORKSPACE_ROLE_LABELS,
} from '../utils/aiWorkspaceEngine';
import { triggerBlobDownload } from '../utils/compilationEngine';
import { renderScriptedText } from '../utils/mathText';
import { formatExactBytes } from '../utils/storageEngine';
import { WorkspacePreviewModal } from './WorkspacePreviewModal';

interface AiWorkspaceViewProps {
  questionSets: QuestionSet[];
  fallbackTemplate: PptxTemplate;
  theme: ThemeMode;
  onOpenDriveImport: () => void;
  incomingDriveFile: File | null;
  onConsumeIncomingDriveFile: () => void;
  onOutputGenerated: (artifact: WorkspaceOutputArtifact) => void;
  onOpenOutputInInserter: (artifact: WorkspaceOutputArtifact) => void;
  onOpenQuestionsInExtractor: (
    title: string,
    questions: ExtractedQuestion[],
  ) => void;
  onSaveOutputToDrive: (artifact: WorkspaceOutputArtifact) => void;
  onToast: (msg: string) => void;
}

const ACCEPTED_EXTENSIONS =
  '.pdf,.doc,.docx,.ppt,.pptx,.txt,.png,.jpg,.jpeg';

const EXAMPLE_COMMANDS = [
  'Extract all Economics questions from the Word file, preserve original numbering and options, and create a separate Word document.',
  'Insert all questions from the uploaded DOCX into my uploaded PowerPoint template. Place questions on the right half, use Arial 24pt, make question text white and options yellow. Preserve the original slide design.',
  'Extract Geography and Environment questions from both PDFs, merge them into one Word file and arrange them sequentially.',
  'Compare these two Word files and identify duplicate questions.',
  'Extract all questions from the PDF, remove Hindi content, retain English questions and options, and export both a DOCX and a PowerPoint.',
];

function nowTimeLabel(): string {
  return new Date().toLocaleTimeString('en-US', {
    hour: 'numeric',
    minute: '2-digit',
  });
}

export function AiWorkspaceView({
  questionSets,
  fallbackTemplate,
  theme,
  onOpenDriveImport,
  incomingDriveFile,
  onConsumeIncomingDriveFile,
  onOutputGenerated,
  onOpenOutputInInserter,
  onOpenQuestionsInExtractor,
  onSaveOutputToDrive,
  onToast,
}: AiWorkspaceViewProps) {
  const [files, setFiles] = useState<WorkspaceUploadedFile[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [isAnalyzingFiles, setIsAnalyzingFiles] = useState(false);

  // Conversational session state
  const [instruction, setInstruction] = useState('');
  const [messages, setMessages] = useState<WorkspaceConversationMessage[]>([]);
  const [activeQuestions, setActiveQuestions] = useState<ExtractedQuestion[]>([]);
  const [activePptxConfig, setActivePptxConfig] = useState<WorkspacePptxConfig>(
    DEFAULT_WORKSPACE_PPTX_CONFIG,
  );
  const [activeTemplateFileId, setActiveTemplateFileId] = useState<string | null>(
    null,
  );
  const [outputs, setOutputs] = useState<WorkspaceOutputArtifact[]>([]);

  // Live task execution state
  const [isPlanning, setIsPlanning] = useState(false);
  const [isExecuting, setIsExecuting] = useState(false);
  const [liveSteps, setLiveSteps] = useState<WorkspaceTaskStep[]>([]);
  const [liveStageLabel, setLiveStageLabel] = useState('');
  const abortRef = useRef<AbortController | null>(null);

  // Modals & UI helpers
  const [previewUploadedFile, setPreviewUploadedFile] =
    useState<WorkspaceUploadedFile | null>(null);
  const [previewOutput, setPreviewOutput] =
    useState<WorkspaceOutputArtifact | null>(null);
  const [mobilePanel, setMobilePanel] = useState<'chat' | 'files'>('chat');
  const [showStudioSetPicker, setShowStudioSetPicker] = useState(false);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const replaceInputRef = useRef<HTMLInputElement | null>(null);
  const replaceTargetIdRef = useRef<string | null>(null);
  const instructionBoxRef = useRef<HTMLTextAreaElement | null>(null);
  const chatEndRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    chatEndRef.current?.scrollIntoView({ behavior: 'smooth', block: 'end' });
  }, [messages.length, isExecuting, isPlanning]);

  const runGeminiFileAnalysis = useCallback(
    async (targetFiles: WorkspaceUploadedFile[]) => {
      if (targetFiles.length === 0) return;
      setIsAnalyzingFiles(true);
      setFiles((prev) =>
        prev.map((f) =>
          targetFiles.some((tf) => tf.id === f.id) && f.status === 'ready'
            ? { ...f, status: 'analyzing' }
            : f,
        ),
      );
      try {
        const analyses = await analyzeWorkspaceFilesWithGemini(targetFiles);
        const byId = new Map(analyses.map((a) => [a.fileId, a]));
        setFiles((prev) =>
          prev.map((f) => {
            const info = byId.get(f.id);
            if (!info) {
              return f.status === 'analyzing' ? { ...f, status: 'ready' } : f;
            }
            return {
              ...f,
              status: 'ready',
              detectedRole: info.detectedRole,
              role: f.roleLockedByUser ? f.role : info.detectedRole,
              aiSummary: info.summary,
              detectedSubjects: info.detectedSubjects ?? [],
              hasHindiContent: info.hasHindiContent,
              hasMathNotation: info.hasMathNotation,
              isAnswerKey: info.isAnswerKey,
            };
          }),
        );
      } catch (err) {
        setFiles((prev) =>
          prev.map((f) =>
            f.status === 'analyzing' ? { ...f, status: 'ready' } : f,
          ),
        );
        onToast(
          err instanceof Error
            ? err.message
            : 'Could not run Gemini file understanding.',
        );
      } finally {
        setIsAnalyzingFiles(false);
      }
    },
    [onToast],
  );

  const handleAddFiles = useCallback(
    async (fileList: FileList | File[], replaceId?: string) => {
      const incoming = Array.from(fileList);
      if (incoming.length === 0) return;

      // Immediately insert live "Parsing" rows so users see genuine upload/parse progress
      const placeholders: Array<{ file: File; id: string; isReplace: boolean }> =
        incoming.map((file, idx) => ({
          file,
          id:
            replaceId && idx === 0
              ? replaceId
              : `ws-file-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
          isReplace: Boolean(replaceId && idx === 0),
        }));

      setFiles((prev) => {
        const next = [...prev];
        for (const item of placeholders) {
          const fmt = detectWorkspaceFileFormat(item.file.name) ?? 'TXT';
          const pendingRow: WorkspaceUploadedFile = {
            id: item.id,
            name: item.file.name,
            format: fmt,
            mimeType: item.file.type || 'application/octet-stream',
            sizeBytes: item.file.size,
            uploadedAt: nowTimeLabel(),
            status: 'parsing',
            role: fmt === 'PPTX' || fmt === 'PPT' ? 'master-pptx' : 'question-paper',
            roleLockedByUser: false,
            detectedSubjects: [],
            rawText: '',
            textExcerpt: '',
            parsedQuestions: [],
          };
          if (item.isReplace) {
            const idx = next.findIndex((f) => f.id === item.id);
            if (idx >= 0) next[idx] = pendingRow;
            else next.push(pendingRow);
          } else {
            next.push(pendingRow);
          }
        }
        return next;
      });

      const parsedBatch: WorkspaceUploadedFile[] = [];
      for (const item of placeholders) {
        try {
          const parsed = await parseWorkspaceFile(item.file, item.id);
          parsedBatch.push(parsed);
          setFiles((prev) =>
            prev.map((f) => (f.id === item.id ? parsed : f)),
          );
        } catch (err) {
          const errMsg =
            err instanceof Error
              ? err.message
              : `Could not read ${item.file.name}.`;
          setFiles((prev) =>
            prev.map((f) =>
              f.id === item.id
                ? { ...f, status: 'error', errorMessage: errMsg }
                : f,
            ),
          );
          onToast(errMsg);
        }
      }

      if (parsedBatch.length === 0) return;

      const masterPpt = parsedBatch.find((f) => f.pptxTemplate);
      if (masterPpt) {
        setActiveTemplateFileId(masterPpt.id);
      }

      onToast(
        replaceId
          ? `Replaced file with "${parsedBatch[0].name}"`
          : `Added ${parsedBatch.length} file${parsedBatch.length === 1 ? '' : 's'} to AI Workspace`,
      );

      void runGeminiFileAnalysis(parsedBatch);
    },
    [onToast, runGeminiFileAnalysis],
  );

  // Consume Google Drive file imported from App modal
  useEffect(() => {
    if (!incomingDriveFile) return;
    const f = incomingDriveFile;
    onConsumeIncomingDriveFile();
    void handleAddFiles([f]);
  }, [incomingDriveFile, onConsumeIncomingDriveFile, handleAddFiles]);

  const handleLoadExistingSetIntoWorkspace = (set: QuestionSet) => {
    const syntheticId = `ws-studio-${set.id}-${Date.now()}`;
    const rawPreview = set.questions
      .slice(0, 12)
      .map(
        (q) =>
          `${q.number}. ${q.stem}\n(A) ${q.options[0]} (B) ${q.options[1]} (C) ${q.options[2]} (D) ${q.options[3]}`,
      )
      .join('\n\n');
    const wsFile: WorkspaceUploadedFile = {
      id: syntheticId,
      name: set.sourceFileName || `${set.name}.docx`,
      format: set.fileType,
      mimeType: 'application/octet-stream',
      sizeBytes: new TextEncoder().encode(JSON.stringify(set.questions)).length,
      uploadedAt: nowTimeLabel(),
      status: 'ready',
      role: 'question-paper',
      detectedRole: 'question-paper',
      roleLockedByUser: false,
      aiSummary: `${set.subject} question bank with ${set.questions.length} structured questions.`,
      detectedSubjects: [set.subject].filter(Boolean),
      pageCount: set.pageCount,
      rawText: rawPreview,
      textExcerpt: rawPreview.slice(0, 2600),
      parsedQuestions: set.questions.map((q) => ({
        ...q,
        sourceFileName: set.sourceFileName || set.name,
      })),
    };
    setFiles((prev) => [...prev, wsFile]);
    setShowStudioSetPicker(false);
    onToast(`Added "${set.name}" (${set.questions.length} questions) to AI Workspace`);
  };

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files?.length) {
      void handleAddFiles(e.dataTransfer.files);
    }
  };

  const handleMoveFile = (index: number, delta: -1 | 1) => {
    setFiles((prev) => {
      const nextIdx = index + delta;
      if (nextIdx < 0 || nextIdx >= prev.length) return prev;
      const copy = [...prev];
      const [item] = copy.splice(index, 1);
      copy.splice(nextIdx, 0, item);
      return copy;
    });
  };

  const handleChangeRole = (fileId: string, role: WorkspaceFileRole) => {
    setFiles((prev) =>
      prev.map((f) =>
        f.id === fileId ? { ...f, role, roleLockedByUser: true } : f,
      ),
    );
    if (role === 'master-pptx') {
      setActiveTemplateFileId(fileId);
    }
  };

  const handleRemoveFile = (fileId: string) => {
    setFiles((prev) => prev.filter((f) => f.id !== fileId));
    if (activeTemplateFileId === fileId) {
      setActiveTemplateFileId(null);
    }
  };

  const handleCancelRunningTask = () => {
    if (abortRef.current) {
      abortRef.current.abort();
      abortRef.current = null;
    }
  };

  const executePlanForMessage = useCallback(
    async (
      messageId: string,
      plan: AiWorkspaceTaskPlan,
      userInstructionText: string,
    ) => {
      const controller = new AbortController();
      abortRef.current = controller;
      setIsExecuting(true);
      setLiveSteps(plan.steps.map((s) => ({ ...s, status: 'pending' })));
      setLiveStageLabel('Starting task execution...');

      setMessages((prev) =>
        prev.map((m) =>
          m.id === messageId ? { ...m, planStatus: 'running' } : m,
        ),
      );

      try {
        const result = await executeWorkspaceTaskPlan({
          plan,
          instruction: userInstructionText,
          files,
          activeQuestions,
          activePptxConfig,
          activeTemplateFileId,
          fallbackTemplate,
          darkTheme: theme === 'dark',
          signal: controller.signal,
          onStepUpdate: (steps, stageLabel) => {
            setLiveSteps(steps);
            setLiveStageLabel(stageLabel);
          },
        });

        setActiveQuestions(result.workingQuestions);
        setActivePptxConfig(result.activePptxConfig);
        setActiveTemplateFileId(result.activeTemplateFileId);

        if (result.outputs.length > 0) {
          setOutputs((prev) => [...result.outputs, ...prev]);
          result.outputs.forEach((artifact) => onOutputGenerated(artifact));
        }

        setMessages((prev) =>
          prev.map((m) =>
            m.id === messageId
              ? {
                  ...m,
                  text: result.summaryText,
                  planStatus: 'completed',
                  outputs: result.outputs,
                  duplicateReport: result.duplicateReport,
                  qcWarnings: result.qcWarnings,
                  qcSummary: result.qcSummary,
                  extractedQuestions: result.workingQuestions,
                }
              : m,
          ),
        );
      } catch (err) {
        const isAbort =
          err instanceof DOMException && err.name === 'AbortError';
        const errorMsg = isAbort
          ? 'Task cancelled safely before export.'
          : err instanceof Error
            ? err.message
            : 'Task execution failed.';

        setMessages((prev) =>
          prev.map((m) =>
            m.id === messageId
              ? {
                  ...m,
                  planStatus: isAbort ? 'cancelled' : 'failed',
                  error: isAbort ? undefined : errorMsg,
                  text: isAbort ? errorMsg : m.text,
                }
              : m,
          ),
        );
        onToast(errorMsg);
      } finally {
        abortRef.current = null;
        setIsExecuting(false);
        setLiveStageLabel('');
      }
    },
    [
      files,
      activeQuestions,
      activePptxConfig,
      activeTemplateFileId,
      fallbackTemplate,
      theme,
      onOutputGenerated,
      onToast,
    ],
  );

  const handleSubmitInstruction = async (overrideText?: string) => {
    const text = (overrideText ?? instruction).trim();
    if (!text || isPlanning || isExecuting) return;

    const userMsg: WorkspaceConversationMessage = {
      id: `msg-u-${Date.now()}`,
      role: 'user',
      text,
      timestamp: nowTimeLabel(),
    };
    setMessages((prev) => [...prev, userMsg]);
    if (!overrideText) setInstruction('');
    setMobilePanel('chat');

    const controller = new AbortController();
    abortRef.current = controller;
    setIsPlanning(true);
    setLiveStageLabel('Analyzing instruction and planning operations with Gemini...');

    try {
      const recentTurns = messages.slice(-8).map((m) => ({
        role: m.role,
        text: m.text,
      }));
      const plan = await planWorkspaceTaskWithGemini({
        instruction: text,
        files,
        activeQuestionsCount: activeQuestions.length,
        activeTemplateFileId,
        activePptxConfig,
        recentTurns,
        existingOutputs: outputs.slice(0, 6).map((o) => ({
          fileName: o.fileName,
          format: o.format,
          questionCount: o.questionCount,
          slideCount: o.slideCount,
        })),
        signal: controller.signal,
      });

      const assistantMsgId = `msg-a-${Date.now()}`;

      if (plan.needsClarification && plan.clarificationQuestion) {
        setMessages((prev) => [
          ...prev,
          {
            id: assistantMsgId,
            role: 'assistant',
            text: plan.summary || 'Before I proceed, please clarify one detail:',
            clarificationQuestion: plan.clarificationQuestion,
            timestamp: nowTimeLabel(),
          },
        ]);
        return;
      }

      const assistantMsg: WorkspaceConversationMessage = {
        id: assistantMsgId,
        role: 'assistant',
        text: plan.summary,
        timestamp: nowTimeLabel(),
        plan,
        planStatus: plan.isSimpleDirectExecution
          ? 'running'
          : 'awaiting-confirmation',
      };
      setMessages((prev) => [...prev, assistantMsg]);

      // Simple, unambiguous tasks and conversational follow-ups execute immediately
      if (plan.isSimpleDirectExecution) {
        setIsPlanning(false);
        await executePlanForMessage(assistantMsgId, plan, text);
      }
    } catch (err) {
      const isAbort = err instanceof DOMException && err.name === 'AbortError';
      const msg = isAbort
        ? 'Planning cancelled.'
        : err instanceof Error
          ? err.message
          : 'Could not plan this instruction.';
      setMessages((prev) => [
        ...prev,
        {
          id: `msg-err-${Date.now()}`,
          role: 'assistant',
          text: isAbort ? msg : 'Unable to plan task.',
          error: isAbort ? undefined : msg,
          timestamp: nowTimeLabel(),
        },
      ]);
      onToast(msg);
    } finally {
      setIsPlanning(false);
      if (!isExecuting) {
        abortRef.current = null;
        setLiveStageLabel('');
      }
    }
  };

  const handleTextareaKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      void handleSubmitInstruction();
    }
  };

  const handleDownloadArtifact = (artifact: WorkspaceOutputArtifact) => {
    triggerBlobDownload(artifact.blob, artifact.fileName);
    onToast(
      `Downloaded ${artifact.fileName} (${formatExactBytes(artifact.sizeBytes)})`,
    );
  };

  const handleResetSession = () => {
    if (isExecuting || isPlanning) handleCancelRunningTask();
    setMessages([]);
    setActiveQuestions([]);
    setActivePptxConfig(DEFAULT_WORKSPACE_PPTX_CONFIG);
    setOutputs([]);
    setLiveSteps([]);
    setLiveStageLabel('');
    onToast('Started a fresh AI Workspace conversation (uploaded files kept)');
  };

  const totalParsedQuestions = files.reduce(
    (acc, f) => acc + f.parsedQuestions.length,
    0,
  );

  return (
    <main className="flex-1 w-full max-w-[1440px] mx-auto px-4 sm:px-6 lg:px-8 py-5 sm:py-6 space-y-5">
      {/* Compact Workspace Header */}
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3 pb-4 border-b border-outline-variant/20">
        <div className="space-y-1 min-w-0">
          <h1 className="font-headline text-2xl sm:text-3xl font-semibold text-on-surface tracking-tight">
            Alexandria AI Workspace
          </h1>
          <p className="font-body text-sm text-on-surface-variant">
            Upload question papers, master PowerPoint templates, and reference documents together—then instruct Alexandria in plain English.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() => setShowStudioSetPicker((v) => !v)}
            className="inline-flex items-center gap-1.5 px-3.5 min-h-[40px] rounded-lg bg-surface-container-high hover:bg-surface-variant text-on-surface font-label text-xs font-medium transition-colors cursor-pointer whitespace-nowrap"
          >
            <span className="material-symbols-outlined text-[16px]">
              library_add
            </span>
            <span>Add Saved Set</span>
          </button>
          <button
            type="button"
            onClick={onOpenDriveImport}
            className="inline-flex items-center gap-1.5 px-3.5 min-h-[40px] rounded-lg bg-surface-container-high hover:bg-surface-variant text-on-surface font-label text-xs font-medium transition-colors cursor-pointer whitespace-nowrap"
          >
            <span className="material-symbols-outlined text-[16px]">
              add_to_drive
            </span>
            <span>Google Drive</span>
          </button>
          {messages.length > 0 && (
            <button
              type="button"
              onClick={handleResetSession}
              className="inline-flex items-center gap-1.5 px-3.5 min-h-[40px] rounded-lg border border-outline-variant/30 hover:bg-surface-container-high text-on-surface-variant hover:text-on-surface font-label text-xs font-medium transition-colors cursor-pointer whitespace-nowrap"
            >
              <span className="material-symbols-outlined text-[16px]">
                refresh
              </span>
              <span>New Thread</span>
            </button>
          )}
        </div>
      </div>

      {/* Optional Saved Studio Question Set Picker */}
      {showStudioSetPicker && (
        <div className="rounded-xl bg-surface-container-low border border-outline-variant/25 p-4 space-y-3">
          <div className="flex items-center justify-between gap-2">
            <h2 className="font-headline text-sm font-semibold text-on-surface">
              Add an existing Alexandria Question Set
            </h2>
            <button
              type="button"
              onClick={() => setShowStudioSetPicker(false)}
              className="text-xs font-label text-on-surface-variant hover:text-on-surface cursor-pointer"
            >
              Close
            </button>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5">
            {questionSets.map((set) => (
              <button
                key={set.id}
                type="button"
                onClick={() => handleLoadExistingSetIntoWorkspace(set)}
                className="text-left p-3 rounded-lg bg-surface-container hover:bg-surface-container-high border border-outline-variant/20 transition-colors cursor-pointer space-y-1"
              >
                <p className="font-body text-xs font-semibold text-on-surface truncate">
                  {set.name}
                </p>
                <p className="font-label text-[11px] text-on-surface-variant tabular-nums">
                  {set.subject} · {set.questions.length} questions · {set.fileType}
                </p>
              </button>
            ))}
          </div>
        </div>
      )}

      {/* Mobile Tab Switcher */}
      <div className="lg:hidden flex items-center gap-1 p-1 rounded-xl bg-surface-container-low border border-outline-variant/20">
        <button
          type="button"
          onClick={() => setMobilePanel('chat')}
          className={`flex-1 min-h-[42px] rounded-lg font-label text-xs font-semibold transition-colors cursor-pointer ${
            mobilePanel === 'chat'
              ? 'bg-indigo-600 text-white'
              : 'text-on-surface-variant hover:text-on-surface'
          }`}
        >
          AI Workspace &amp; Execution
        </button>
        <button
          type="button"
          onClick={() => setMobilePanel('files')}
          className={`flex-1 min-h-[42px] rounded-lg font-label text-xs font-semibold transition-colors cursor-pointer tabular-nums ${
            mobilePanel === 'files'
              ? 'bg-indigo-600 text-white'
              : 'text-on-surface-variant hover:text-on-surface'
          }`}
        >
          Files ({files.length}) &amp; Outputs ({outputs.length})
        </button>
      </div>

      {/* Main 12-Column Responsive Workspace Grid */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
        {/* LEFT COLUMN (Areas A, B + Output Panel): 5 cols on desktop */}
        <div
          className={`lg:col-span-5 space-y-6 min-w-0 ${
            mobilePanel === 'files' ? 'block' : 'hidden lg:block'
          }`}
        >
          {/* AREA A: Multi-File Upload Area */}
          <section className="rounded-xl bg-surface-container-low border border-outline-variant/25 p-4 sm:p-5 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <h2 className="font-headline text-base font-semibold text-on-surface">
                Upload Documents
              </h2>
              <span className="font-label text-xs text-on-surface-variant tabular-nums">
                {files.length} file{files.length === 1 ? '' : 's'}
                {totalParsedQuestions > 0 ? ` · ${totalParsedQuestions} Qs` : ''}
              </span>
            </div>

            <div
              onDragOver={(e) => {
                e.preventDefault();
                setIsDragging(true);
              }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
              role="button"
              tabIndex={0}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === ' ') {
                  fileInputRef.current?.click();
                }
              }}
              className={`rounded-xl border border-dashed p-5 text-center transition-colors cursor-pointer space-y-2.5 ${
                isDragging
                  ? 'border-indigo-400 bg-indigo-500/10'
                  : 'border-outline-variant/45 bg-surface-container-lowest/70 hover:border-indigo-400/70 hover:bg-surface-container/60'
              }`}
            >
              <span className="material-symbols-outlined text-3xl text-indigo-400 block">
                upload_file
              </span>
              <div className="space-y-1">
                <p className="font-body text-sm font-medium text-on-surface">
                  Drop multiple files here or click to browse
                </p>
                <p className="font-label text-xs text-on-surface-variant">
                  PDF · DOC · DOCX · PPT · PPTX · TXT · PNG · JPG · JPEG
                </p>
              </div>
              <div className="pt-1">
                <span className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white font-label text-xs font-semibold">
                  <span className="material-symbols-outlined text-[16px]">
                    add
                  </span>
                  <span>
                    {files.length > 0 ? 'Add More Files' : 'Select Files'}
                  </span>
                </span>
              </div>
            </div>

            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept={ACCEPTED_EXTENSIONS}
              className="hidden"
              onChange={(e) => {
                if (e.target.files?.length) {
                  void handleAddFiles(e.target.files);
                }
                e.target.value = '';
              }}
            />
            <input
              ref={replaceInputRef}
              type="file"
              accept={ACCEPTED_EXTENSIONS}
              className="hidden"
              onChange={(e) => {
                const targetId = replaceTargetIdRef.current;
                if (e.target.files?.[0] && targetId) {
                  void handleAddFiles([e.target.files[0]], targetId);
                }
                replaceTargetIdRef.current = null;
                e.target.value = '';
              }}
            />
          </section>

          {/* AREA B: Uploaded File Manager */}
          <section className="rounded-xl bg-surface-container-low border border-outline-variant/25 p-4 sm:p-5 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <h2 className="font-headline text-base font-semibold text-on-surface">
                Uploaded File Manager
              </h2>
              {files.length > 0 && (
                <button
                  type="button"
                  disabled={isAnalyzingFiles}
                  onClick={() => void runGeminiFileAnalysis(files)}
                  className="inline-flex items-center gap-1 text-xs font-label font-medium text-indigo-400 hover:text-indigo-300 disabled:opacity-50 cursor-pointer whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[15px]">
                    auto_awesome
                  </span>
                  <span>
                    {isAnalyzingFiles ? 'Analyzing...' : 'Re-analyze'}
                  </span>
                </button>
              )}
            </div>

            {files.length === 0 ? (
              <p className="font-body text-xs text-on-surface-variant leading-relaxed py-2">
                No files uploaded yet. Upload a question paper alongside a master PowerPoint template—or several PDFs and Word documents—to begin.
              </p>
            ) : (
              <div className="divide-y divide-outline-variant/20">
                {files.map((file, idx) => (
                  <div key={file.id} className="py-3.5 first:pt-0 last:pb-0 space-y-2.5">
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0 space-y-0.5">
                        <div className="flex items-center gap-2 min-w-0">
                          <span className="font-mono text-[11px] text-on-surface-variant tabular-nums shrink-0">
                            {String(idx + 1).padStart(2, '0')}
                          </span>
                          <p
                            className="font-body text-sm font-medium text-on-surface truncate"
                            title={file.name}
                          >
                            {file.name}
                          </p>
                        </div>
                        <p className="font-label text-xs text-on-surface-variant tabular-nums">
                          {file.format} · {formatExactBytes(file.sizeBytes)}
                          {file.parsedQuestions.length > 0 &&
                            ` · ${file.parsedQuestions.length} Qs`}
                          {file.slideCount ? ` · ${file.slideCount} slides` : ''}
                          {' · '}
                          <span
                            className={
                              file.status === 'ready'
                                ? 'text-emerald-400 font-medium'
                                : file.status === 'error'
                                  ? 'text-error font-medium'
                                  : 'text-indigo-400 font-medium'
                            }
                          >
                            {file.status === 'analyzing'
                              ? 'Analyzing with Gemini'
                              : file.status === 'parsing'
                                ? 'Parsing'
                                : file.status === 'error'
                                  ? 'Error'
                                  : 'Ready'}
                          </span>
                        </p>
                      </div>

                      {/* File Actions */}
                      <div className="flex items-center gap-0.5 shrink-0">
                        <button
                          type="button"
                          title="Preview document"
                          onClick={() => setPreviewUploadedFile(file)}
                          className="w-8 h-8 inline-flex items-center justify-center rounded-md text-on-surface-variant hover:text-on-surface hover:bg-surface-container-high cursor-pointer"
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            visibility
                          </span>
                        </button>
                        <button
                          type="button"
                          title="Move up"
                          disabled={idx === 0}
                          onClick={() => handleMoveFile(idx, -1)}
                          className="w-8 h-8 inline-flex items-center justify-center rounded-md text-on-surface-variant hover:text-on-surface hover:bg-surface-container-high disabled:opacity-30 cursor-pointer"
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            arrow_upward
                          </span>
                        </button>
                        <button
                          type="button"
                          title="Move down"
                          disabled={idx === files.length - 1}
                          onClick={() => handleMoveFile(idx, 1)}
                          className="w-8 h-8 inline-flex items-center justify-center rounded-md text-on-surface-variant hover:text-on-surface hover:bg-surface-container-high disabled:opacity-30 cursor-pointer"
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            arrow_downward
                          </span>
                        </button>
                        <button
                          type="button"
                          title="Replace file"
                          onClick={() => {
                            replaceTargetIdRef.current = file.id;
                            replaceInputRef.current?.click();
                          }}
                          className="w-8 h-8 inline-flex items-center justify-center rounded-md text-on-surface-variant hover:text-on-surface hover:bg-surface-container-high cursor-pointer"
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            swap_horiz
                          </span>
                        </button>
                        <button
                          type="button"
                          title="Remove file"
                          onClick={() => handleRemoveFile(file.id)}
                          className="w-8 h-8 inline-flex items-center justify-center rounded-md text-on-surface-variant hover:text-error hover:bg-surface-container-high cursor-pointer"
                        >
                          <span className="material-symbols-outlined text-[17px]">
                            close
                          </span>
                        </button>
                      </div>
                    </div>

                    {/* Role Assignment & AI Summary */}
                    <div className="flex flex-wrap items-center gap-2">
                      <label className="sr-only" htmlFor={`role-${file.id}`}>
                        Document role for {file.name}
                      </label>
                      <select
                        id={`role-${file.id}`}
                        value={file.role}
                        onChange={(e) =>
                          handleChangeRole(
                            file.id,
                            e.target.value as WorkspaceFileRole,
                          )
                        }
                        className="h-8 px-2.5 rounded-md bg-surface-container-lowest border border-outline-variant/30 text-on-surface font-label text-xs focus:outline-none focus:ring-2 focus:ring-indigo-500 cursor-pointer"
                      >
                        {ALL_WORKSPACE_ROLES.map((r) => (
                          <option key={r} value={r}>
                            {WORKSPACE_ROLE_LABELS[r]}
                          </option>
                        ))}
                      </select>

                      {file.detectedSubjects.length > 0 && (
                        <span className="font-label text-[11px] text-on-surface-variant truncate">
                          {file.detectedSubjects.slice(0, 3).join(' · ')}
                        </span>
                      )}
                    </div>

                    {file.aiSummary && (
                      <p className="font-body text-xs text-on-surface-variant leading-relaxed">
                        {file.aiSummary}
                      </p>
                    )}
                  </div>
                ))}
              </div>
            )}
          </section>

          {/* GENERATED OUTPUTS MANAGEMENT PANEL */}
          <section className="rounded-xl bg-surface-container-low border border-outline-variant/25 p-4 sm:p-5 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <h2 className="font-headline text-base font-semibold text-on-surface">
                Generated Outputs
              </h2>
              <span className="font-label text-xs text-on-surface-variant tabular-nums">
                {outputs.length} file{outputs.length === 1 ? '' : 's'}
              </span>
            </div>

            {outputs.length === 0 ? (
              <p className="font-body text-xs text-on-surface-variant leading-relaxed py-1">
                Finished Word, PowerPoint, PDF, TXT, and Excel outputs created by your instructions will appear here ready for preview, download, or editing.
              </p>
            ) : (
              <div className="divide-y divide-outline-variant/20">
                {outputs.map((art) => (
                  <div key={art.id} className="py-3.5 first:pt-0 last:pb-0 space-y-2.5">
                    <div className="space-y-0.5 min-w-0">
                      <p
                        className="font-body text-sm font-semibold text-on-surface truncate"
                        title={art.fileName}
                      >
                        {art.fileName}
                      </p>
                      <p className="font-label text-xs text-on-surface-variant tabular-nums">
                        {art.format} · {formatExactBytes(art.sizeBytes)} ·{' '}
                        {art.slideCount
                          ? `${art.slideCount} slides`
                          : `${art.questionCount} questions`}{' '}
                        ·{' '}
                        <span
                          className={
                            art.status === 'ready'
                              ? 'text-emerald-400 font-medium'
                              : 'text-amber-400 font-medium'
                          }
                        >
                          {art.status === 'ready'
                            ? 'QC Passed'
                            : `${art.qcWarnings.length} QC warning${art.qcWarnings.length === 1 ? '' : 's'}`}
                        </span>
                      </p>
                    </div>

                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={() => handleDownloadArtifact(art)}
                        className="inline-flex items-center gap-1.5 px-3 min-h-[36px] rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white font-label text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap"
                      >
                        <span className="material-symbols-outlined text-[15px]">
                          download
                        </span>
                        <span>Download</span>
                      </button>

                      <button
                        type="button"
                        onClick={() => setPreviewOutput(art)}
                        className="inline-flex items-center gap-1 px-3 min-h-[36px] rounded-lg bg-surface-container-high hover:bg-surface-variant text-on-surface font-label text-xs font-medium transition-colors cursor-pointer whitespace-nowrap"
                      >
                        <span className="material-symbols-outlined text-[15px]">
                          visibility
                        </span>
                        <span>Preview</span>
                      </button>

                      <button
                        type="button"
                        onClick={() => {
                          if (art.format === 'PPTX') {
                            onOpenOutputInInserter(art);
                          } else {
                            onOpenQuestionsInExtractor(
                              art.fileName.replace(/\.[^.]+$/, ''),
                              art.questions,
                            );
                          }
                        }}
                        className="inline-flex items-center gap-1 px-3 min-h-[36px] rounded-lg bg-surface-container-high hover:bg-surface-variant text-on-surface font-label text-xs font-medium transition-colors cursor-pointer whitespace-nowrap"
                      >
                        <span className="material-symbols-outlined text-[15px]">
                          edit_note
                        </span>
                        <span>Re-edit</span>
                      </button>

                      <button
                        type="button"
                        title="Save to Google Drive"
                        onClick={() => onSaveOutputToDrive(art)}
                        className="inline-flex items-center gap-1 px-2.5 min-h-[36px] rounded-lg border border-outline-variant/30 hover:bg-surface-container-high text-on-surface-variant hover:text-on-surface font-label text-xs font-medium transition-colors cursor-pointer whitespace-nowrap"
                      >
                        <span className="material-symbols-outlined text-[15px]">
                          add_to_drive
                        </span>
                        <span>Drive</span>
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </section>
        </div>

        {/* RIGHT COLUMN (Areas C & D: Execution Stream + Instruction Composer): 7 cols */}
        <div
          className={`lg:col-span-7 flex flex-col rounded-xl bg-surface-container-low border border-outline-variant/25 overflow-hidden min-w-0 lg:min-h-[680px] ${
            mobilePanel === 'chat' ? 'flex' : 'hidden lg:flex'
          }`}
        >
          {/* Active Session Context Bar */}
          <div className="flex flex-wrap items-center justify-between gap-2 px-5 py-3 border-b border-outline-variant/20 bg-surface-container text-xs font-label text-on-surface-variant">
            <span className="tabular-nums">
              {activeQuestions.length > 0
                ? `Active session: ${activeQuestions.length} working questions · ${activePptxConfig.fontFamily} ${activePptxConfig.questionFontSizePt}pt · ${activePptxConfig.optionLayout === 'grid' ? 'Two-column options' : 'Stacked options'} · ${activePptxConfig.questionsPerSlide} Q/slide`
                : 'Ready for multi-file instructions · 1 complete question per slide enforced by default'}
            </span>
            {(isPlanning || isExecuting) && (
              <button
                type="button"
                onClick={handleCancelRunningTask}
                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-error-container text-on-error-container font-semibold cursor-pointer whitespace-nowrap"
              >
                <span className="material-symbols-outlined text-[14px]">
                  stop_circle
                </span>
                <span>Cancel Task</span>
              </button>
            )}
          </div>

          {/* AREA D: Conversational AI Execution & Output Stream */}
          <div className="flex-1 overflow-y-auto p-5 space-y-6 max-h-[62vh] lg:max-h-[540px]">
            {messages.length === 0 ? (
              <div className="py-4 space-y-6">
                <div className="space-y-2 max-w-xl">
                  <h2 className="font-headline text-xl font-semibold text-on-surface">
                    Direct your academic documents in plain language
                  </h2>
                  <p className="font-body text-sm text-on-surface-variant leading-relaxed">
                    Upload one or more PDFs, Word documents, exam images, or a master PowerPoint template on the left. Alexandria will analyze each file, plan the steps, run quality checks, and build real downloadable DOCX, PPTX, PDF, or Excel files.
                  </p>
                </div>

                <div className="space-y-2.5">
                  <p className="font-label text-xs font-semibold text-on-surface-variant">
                    Example instructions
                  </p>
                  <div className="space-y-2">
                    {EXAMPLE_COMMANDS.map((cmd, idx) => (
                      <button
                        key={idx}
                        type="button"
                        onClick={() => {
                          setInstruction(cmd);
                          instructionBoxRef.current?.focus();
                        }}
                        className="w-full text-left px-4 py-3 rounded-lg bg-surface-container-lowest hover:bg-surface-container border border-outline-variant/20 hover:border-indigo-400/50 font-body text-xs sm:text-sm text-on-surface-variant hover:text-on-surface transition-colors cursor-pointer leading-relaxed"
                      >
                        “{cmd}”
                      </button>
                    ))}
                  </div>
                </div>
              </div>
            ) : (
              messages.map((msg) => (
                <div
                  key={msg.id}
                  className={`space-y-3 ${
                    msg.role === 'user'
                      ? 'pl-6 sm:pl-12'
                      : 'pr-0 sm:pr-4'
                  }`}
                >
                  {/* Message Meta & Text */}
                  <div
                    className={`rounded-xl px-4 py-3.5 space-y-2 ${
                      msg.role === 'user'
                        ? 'bg-indigo-600/20 border border-indigo-500/35 text-on-surface'
                        : 'bg-surface-container-lowest border border-outline-variant/20 text-on-surface'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2 text-[11px] font-label text-on-surface-variant">
                      <span className="font-semibold text-on-surface">
                        {msg.role === 'user' ? 'You' : 'Alexandria'}
                      </span>
                      <span className="tabular-nums">{msg.timestamp}</span>
                    </div>

                    <p className="font-body text-sm leading-relaxed whitespace-pre-wrap">
                      {msg.text}
                    </p>

                    {msg.clarificationQuestion && (
                      <div className="pt-2 border-t border-outline-variant/20 text-sm text-indigo-300 font-medium">
                        {msg.clarificationQuestion}
                      </div>
                    )}

                    {msg.error && (
                      <p className="text-xs font-label text-error pt-1">
                        {msg.error}
                      </p>
                    )}

                    {/* Compact TASK PLAN Card */}
                    {msg.plan && msg.plan.steps.length > 0 && (
                      <div className="pt-3 mt-2 border-t border-outline-variant/20 space-y-3">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <span className="font-label text-xs font-semibold text-on-surface">
                            Task Plan
                          </span>
                          <span className="font-label text-[11px] text-on-surface-variant">
                            {msg.planStatus === 'completed'
                              ? 'Completed'
                              : msg.planStatus === 'running'
                                ? 'Running'
                                : msg.planStatus === 'cancelled'
                                  ? 'Cancelled'
                                  : msg.planStatus === 'failed'
                                    ? 'Failed'
                                    : 'Ready to execute'}
                          </span>
                        </div>

                        {/* Plan File Scope & Output Summary */}
                        <div className="text-[11px] font-label text-on-surface-variant space-y-0.5">
                          {msg.plan.relevantFileIds.length > 0 && (
                            <p className="truncate">
                              Sources:{' '}
                              {msg.plan.relevantFileIds
                                .map((fid) => files.find((f) => f.id === fid)?.name)
                                .filter(Boolean)
                                .join(', ') || 'Active session questions'}
                              {' · Original files remain unchanged'}
                            </p>
                          )}
                          {msg.plan.templateFileId && (
                            <p className="truncate">
                              Template:{' '}
                              {files.find((f) => f.id === msg.plan?.templateFileId)
                                ?.name ?? 'Uploaded master PPTX'}
                            </p>
                          )}
                          {msg.plan.operations.outputs.length > 0 && (
                            <p className="truncate">
                              Planned outputs:{' '}
                              {msg.plan.operations.outputs
                                .map((o) => `${o.fileName} (${o.format})`)
                                .join(', ')}
                            </p>
                          )}
                        </div>

                        <ol className="space-y-1.5 text-xs font-body text-on-surface-variant">
                          {(msg.planStatus === 'running' && liveSteps.length > 0
                            ? liveSteps
                            : msg.plan.steps
                          ).map((step, sIdx) => (
                            <li
                              key={step.id || sIdx}
                              className="flex items-start gap-2.5"
                            >
                              <span className="font-mono text-[11px] tabular-nums text-on-surface-variant shrink-0 mt-0.5">
                                {msg.planStatus === 'completed' ||
                                step.status === 'completed'
                                  ? '✓'
                                  : step.status === 'running'
                                    ? '→'
                                    : `${sIdx + 1}.`}
                              </span>
                              <span
                                className={
                                  step.status === 'running'
                                    ? 'text-indigo-300 font-medium'
                                    : msg.planStatus === 'completed' ||
                                        step.status === 'completed'
                                      ? 'text-on-surface'
                                      : 'text-on-surface-variant'
                                }
                              >
                                {step.label}
                              </span>
                            </li>
                          ))}
                        </ol>

                        {msg.planStatus === 'awaiting-confirmation' && (
                          <div className="flex flex-wrap items-center gap-2 pt-1">
                            <button
                              type="button"
                              disabled={isExecuting}
                              onClick={() => {
                                const priorUserMsg = messages
                                  .slice(0, messages.indexOf(msg))
                                  .reverse()
                                  .find((m) => m.role === 'user');
                                void executePlanForMessage(
                                  msg.id,
                                  msg.plan!,
                                  priorUserMsg?.text ?? msg.text,
                                );
                              }}
                              className="inline-flex items-center gap-1.5 px-4 min-h-[40px] rounded-lg bg-indigo-600 hover:bg-indigo-500 disabled:opacity-50 text-white font-label text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap"
                            >
                              <span className="material-symbols-outlined text-[16px]">
                                play_arrow
                              </span>
                              <span>Start Task</span>
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                setMessages((prev) =>
                                  prev.map((m) =>
                                    m.id === msg.id
                                      ? { ...m, planStatus: 'cancelled' }
                                      : m,
                                  ),
                                )
                              }
                              className="inline-flex items-center px-3.5 min-h-[40px] rounded-lg bg-surface-container-high hover:bg-surface-variant text-on-surface-variant hover:text-on-surface font-label text-xs font-medium transition-colors cursor-pointer"
                            >
                              Dismiss
                            </button>
                          </div>
                        )}
                      </div>
                    )}

                    {/* Duplicate Comparison Table (when comparing files) */}
                    {msg.duplicateReport && (
                      <div className="pt-3 mt-2 border-t border-outline-variant/20 space-y-2.5">
                        <p className="font-label text-xs font-semibold text-on-surface tabular-nums">
                          Duplicate Comparison · {msg.duplicateReport.exactCount} exact ·{' '}
                          {msg.duplicateReport.similarCount} similar
                        </p>
                        {msg.duplicateReport.pairs.length === 0 ? (
                          <p className="text-xs text-emerald-400">
                            No duplicate or overlapping questions detected across the compared documents.
                          </p>
                        ) : (
                          <div className="space-y-2 max-h-56 overflow-y-auto pr-1">
                            {msg.duplicateReport.pairs.slice(0, 12).map((pair) => (
                              <div
                                key={pair.id}
                                className="p-2.5 rounded-lg bg-surface-container text-xs space-y-1 border border-outline-variant/20"
                              >
                                <div className="flex items-center justify-between gap-2 font-label text-[11px]">
                                  <span
                                    className={
                                      pair.kind === 'exact'
                                        ? 'text-error font-semibold'
                                        : 'text-amber-400 font-semibold'
                                    }
                                  >
                                    {pair.kind === 'exact'
                                      ? 'Exact Duplicate'
                                      : 'Similar Question'}
                                  </span>
                                  <span className="tabular-nums text-on-surface-variant">
                                    {pair.similarityPct}% match
                                  </span>
                                </div>
                                <p className="text-on-surface line-clamp-2">
                                  <span className="font-semibold">
                                    {pair.leftFile} (Q.{pair.leftNumber}):
                                  </span>{' '}
                                  {pair.leftStem}
                                </p>
                                <p className="text-on-surface-variant line-clamp-2">
                                  <span className="font-semibold text-on-surface">
                                    {pair.rightFile} (Q.{pair.rightNumber}):
                                  </span>{' '}
                                  {pair.rightStem}
                                </p>
                              </div>
                            ))}
                          </div>
                        )}
                      </div>
                    )}

                    {/* Quality Control Summary & Warnings */}
                    {msg.qcSummary && (
                      <div className="pt-3 mt-2 border-t border-outline-variant/20 space-y-2">
                        <p className="font-label text-xs text-emerald-400 font-medium">
                          Quality Control: {msg.qcSummary}
                        </p>
                        {msg.qcWarnings && msg.qcWarnings.length > 0 && (
                          <details className="text-xs text-on-surface-variant">
                            <summary className="cursor-pointer font-label text-amber-400 hover:underline">
                              Review {msg.qcWarnings.length} quality warning
                              {msg.qcWarnings.length === 1 ? '' : 's'}
                            </summary>
                            <ul className="mt-2 space-y-1 pl-4 list-disc max-h-40 overflow-y-auto">
                              {msg.qcWarnings.slice(0, 20).map((w) => (
                                <li key={w.id}>{w.message}</li>
                              ))}
                            </ul>
                          </details>
                        )}
                      </div>
                    )}

                    {/* Expandable Inline Extracted Questions Viewer */}
                    {msg.extractedQuestions && msg.extractedQuestions.length > 0 && (
                      <details className="pt-2 border-t border-outline-variant/20 text-xs text-on-surface-variant">
                        <summary className="cursor-pointer font-label text-indigo-300 hover:underline tabular-nums">
                          Inspect extracted questions ({msg.extractedQuestions.length})
                        </summary>
                        <div className="mt-2.5 space-y-2.5 max-h-60 overflow-y-auto pr-1">
                          {msg.extractedQuestions.slice(0, 20).map((q, qIdx) => (
                            <div
                              key={q.id || qIdx}
                              className="p-2.5 rounded-lg bg-surface-container border border-outline-variant/20 space-y-1"
                            >
                              <p className="text-on-surface leading-snug">
                                <span className="font-semibold text-indigo-400 mr-1.5 tabular-nums">
                                  {q.number}.
                                </span>
                                {renderScriptedText(q.stem)}
                              </p>
                              {q.options.some((o) => Boolean(o?.trim())) && (
                                <div className="grid grid-cols-1 sm:grid-cols-2 gap-1 pl-4 text-[11px] text-on-surface-variant">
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
                            </div>
                          ))}
                          {msg.extractedQuestions.length > 20 && (
                            <p className="text-[11px] text-on-surface-variant">
                              Showing first 20 of {msg.extractedQuestions.length} questions — click Preview on any generated file to view or edit all questions.
                            </p>
                          )}
                        </div>
                      </details>
                    )}

                    {/* Inline Downloadable Outputs for this Turn */}
                    {msg.outputs && msg.outputs.length > 0 && (
                      <div className="pt-3 mt-2 border-t border-outline-variant/20 space-y-2">
                        {msg.outputs.map((art) => (
                          <div
                            key={art.id}
                            className="flex flex-wrap items-center justify-between gap-2 p-3 rounded-lg bg-surface-container border border-outline-variant/20"
                          >
                            <div className="min-w-0">
                              <p className="font-body text-xs sm:text-sm font-semibold text-on-surface truncate">
                                {art.fileName}
                              </p>
                              <p className="font-label text-[11px] text-on-surface-variant tabular-nums">
                                {art.format} · {formatExactBytes(art.sizeBytes)} ·{' '}
                                {art.slideCount
                                  ? `${art.slideCount} slides`
                                  : `${art.questionCount} questions`}
                              </p>
                            </div>
                            <div className="flex items-center gap-1.5 shrink-0">
                              <button
                                type="button"
                                onClick={() => handleDownloadArtifact(art)}
                                className="inline-flex items-center gap-1 px-3 min-h-[34px] rounded-md bg-emerald-600 hover:bg-emerald-500 text-white font-label text-xs font-semibold cursor-pointer whitespace-nowrap"
                              >
                                <span className="material-symbols-outlined text-[15px]">
                                  download
                                </span>
                                <span>Download</span>
                              </button>
                              <button
                                type="button"
                                onClick={() => setPreviewOutput(art)}
                                className="inline-flex items-center gap-1 px-2.5 min-h-[34px] rounded-md bg-surface-container-high hover:bg-surface-variant text-on-surface font-label text-xs font-medium cursor-pointer whitespace-nowrap"
                              >
                                Preview
                              </button>
                            </div>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              ))
            )}

            {/* Genuine Live Processing Status Indicator */}
            {(isPlanning || isExecuting) && (
              <div className="rounded-xl bg-surface-container-lowest border border-indigo-500/35 px-4 py-3.5 space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-2 text-xs font-label font-semibold text-indigo-300">
                    <span className="material-symbols-outlined text-[18px] animate-spin">
                      progress_activity
                    </span>
                    <span>{liveStageLabel || 'Processing...'}</span>
                  </div>
                  <button
                    type="button"
                    onClick={handleCancelRunningTask}
                    className="text-xs font-label text-error hover:underline cursor-pointer"
                  >
                    Cancel
                  </button>
                </div>
              </div>
            )}

            <div ref={chatEndRef} />
          </div>

          {/* AREA C: Natural Language Instruction Box */}
          <div className="p-4 border-t border-outline-variant/20 bg-surface-container">
            <div className="space-y-2.5">
              <label htmlFor="ai-workspace-instruction" className="sr-only">
                Natural language instruction
              </label>
              <textarea
                ref={instructionBoxRef}
                id="ai-workspace-instruction"
                rows={3}
                value={instruction}
                onChange={(e) => setInstruction(e.target.value)}
                onKeyDown={handleTextareaKeyDown}
                placeholder="Upload your files and tell Alexandria what you want to do..."
                className="w-full resize-none rounded-xl bg-surface-container-lowest border border-outline-variant/35 px-4 py-3 font-body text-sm text-on-surface placeholder:text-on-surface-variant/75 focus:outline-none focus:ring-2 focus:ring-indigo-500"
              />
              <div className="flex flex-wrap items-center justify-between gap-2">
                <p className="font-label text-[11px] text-on-surface-variant">
                  Press Enter to run · Shift+Enter for new line · Follow-up instructions edit the active session
                </p>
                <button
                  type="button"
                  disabled={!instruction.trim() || isPlanning || isExecuting}
                  onClick={() => void handleSubmitInstruction()}
                  className="inline-flex items-center gap-2 px-5 min-h-[42px] rounded-lg bg-indigo-600 hover:bg-indigo-500 disabled:opacity-45 text-white font-label text-xs sm:text-sm font-semibold transition-colors cursor-pointer whitespace-nowrap"
                >
                  <span className="material-symbols-outlined text-[18px]">
                    send
                  </span>
                  <span>
                    {isPlanning
                      ? 'Planning...'
                      : isExecuting
                        ? 'Executing...'
                        : 'Execute Instruction'}
                  </span>
                </button>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Document / Slide Preview Modal with Inline QC Editor */}
      <WorkspacePreviewModal
        uploadedFile={previewUploadedFile}
        outputArtifact={previewOutput}
        onClose={() => {
          setPreviewUploadedFile(null);
          setPreviewOutput(null);
        }}
        onDownloadOutput={handleDownloadArtifact}
        onRegenerateOutput={async (artifact, updatedQuestions) => {
          const rebuilt = await regenerateWorkspaceOutputArtifact({
            artifact,
            updatedQuestions,
            darkTheme: theme === 'dark',
          });
          setActiveQuestions(rebuilt.questions);
          setOutputs((prev) =>
            prev.map((o) => (o.id === rebuilt.id ? rebuilt : o)),
          );
          setMessages((prev) =>
            prev.map((m) =>
              m.outputs?.some((o) => o.id === rebuilt.id)
                ? {
                    ...m,
                    outputs: m.outputs.map((o) =>
                      o.id === rebuilt.id ? rebuilt : o,
                    ),
                    extractedQuestions: rebuilt.questions,
                  }
                : m,
            ),
          );
          setPreviewOutput(rebuilt);
          onOutputGenerated(rebuilt);
          onToast(`Regenerated "${rebuilt.fileName}" with your edits`);
        }}
      />
    </main>
  );
}

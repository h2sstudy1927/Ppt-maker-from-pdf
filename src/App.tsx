import { useCallback, useEffect, useState } from 'react';
import type { User } from 'firebase/auth';
import { CompilationView } from './components/CompilationView';
import { ConfirmModal } from './components/ConfirmModal';
import { DriveBrowserModal } from './components/DriveBrowserModal';
import { HistoryView } from './components/HistoryView';
import { LandingPage } from './components/LandingPage';
import { PptInserterView } from './components/PptInserterView';
import { QuestionExtractorView } from './components/QuestionExtractorView';
import { TopNavBar } from './components/TopNavBar';
import {
  INITIAL_HISTORY,
  INITIAL_PPTX_TEMPLATE,
  INITIAL_QUESTION_SETS,
  INITIAL_QUEUED_DOCS,
} from './data/seedData';
import {
  clearAccessToken,
  googleSignIn,
  initAuth,
  logout,
} from './services/googleAuth';
import {
  deleteDriveFile,
  downloadDriveFileAsFile,
  DriveAuthError,
  type DriveFileFilter,
  type DriveFileItem,
  findDriveFileByName,
  formatDriveMimeLabel,
  uploadBlobToDrive,
} from './services/googleDrive';
import type {
  ExtractedQuestion,
  HistoryEntry,
  PptxTemplate,
  QuestionSet,
  QueuedDocument,
  StudioView,
  ThemeMode,
} from './types';
import {
  analyzeQuestionQuality,
  exportToDocx,
  exportToPptx,
  exportToTxt,
  parseUploadedPptxTemplate,
  parseUploadedQuestionFile,
} from './utils/documentEngine';

const STORAGE_KEYS = {
  sets: 'alexandria_question_sets_v1',
  history: 'alexandria_history_v1',
  theme: 'alexandria_theme_v1',
};

function loadStored<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

function formatNowTimestamp(): string {
  const now = new Date();
  const dateStr = now.toLocaleDateString('en-US', {
    month: 'short',
    day: 'numeric',
    year: 'numeric',
  });
  const timeStr = now.toLocaleTimeString('en-US', {
    hour: 'numeric',
    minute: '2-digit',
  });
  return `${dateStr} · ${timeStr}`;
}

interface PendingConfirmState {
  title: string;
  description: string;
  confirmLabel: string;
  destructive?: boolean;
  onConfirm: () => Promise<void>;
}

export default function App() {
  const [activeView, setActiveView] = useState<StudioView>('landing');
  const [theme, setTheme] = useState<ThemeMode>(() =>
    loadStored<ThemeMode>(STORAGE_KEYS.theme, 'dark'),
  );
  const [queuedDocs, setQueuedDocs] = useState<QueuedDocument[]>(
    INITIAL_QUEUED_DOCS,
  );
  const [activeDocId, setActiveDocId] = useState<string>(
    INITIAL_QUEUED_DOCS[0].id,
  );
  const [questionSets, setQuestionSets] = useState<QuestionSet[]>(() => {
    const stored = loadStored<QuestionSet[]>(
      STORAGE_KEYS.sets,
      INITIAL_QUESTION_SETS,
    );
    const existingIds = new Set(stored.map((s) => s.id));
    const missingSeeds = INITIAL_QUESTION_SETS.filter(
      (s) => !existingIds.has(s.id),
    );
    return missingSeeds.length > 0 ? [...missingSeeds, ...stored] : stored;
  });
  const [extractorQuestions, setExtractorQuestions] = useState<
    ExtractedQuestion[]
  >(() => analyzeQuestionQuality(INITIAL_QUESTION_SETS[0].questions));
  const [inserterSetId, setInserterSetId] = useState<string>(
    INITIAL_QUESTION_SETS[1].id,
  );
  const [template, setTemplate] = useState<PptxTemplate>(INITIAL_PPTX_TEMPLATE);
  const [historyEntries, setHistoryEntries] = useState<HistoryEntry[]>(() =>
    loadStored<HistoryEntry[]>(STORAGE_KEYS.history, INITIAL_HISTORY),
  );
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  // Google Drive Auth state (access token is kept strictly in-memory)
  const [driveUser, setDriveUser] = useState<User | null>(null);
  const [accessToken, setAccessToken] = useState<string | null>(null);
  const [isSigningIn, setIsSigningIn] = useState(false);
  const [driveRefreshTick, setDriveRefreshTick] = useState(0);

  // Google Drive Browser Modal state
  const [driveModal, setDriveModal] = useState<{
    open: boolean;
    mode: 'extractor' | 'template';
  }>({ open: false, mode: 'extractor' });

  // Mandatory confirmation dialog for Drive mutations / deletions
  const [pendingConfirm, setPendingConfirm] =
    useState<PendingConfirmState | null>(null);
  const [confirmBusy, setConfirmBusy] = useState(false);

  // Initialize Firebase Auth listener
  useEffect(() => {
    const unsubscribe = initAuth(
      (user, token) => {
        setDriveUser(user);
        setAccessToken(token);
      },
      () => {
        setAccessToken(null);
      },
    );
    return unsubscribe;
  }, []);

  // Sync Tailwind dark class on <html>
  useEffect(() => {
    const root = document.documentElement;
    const effectiveTheme = activeView === 'landing' ? 'dark' : theme;
    if (effectiveTheme === 'dark') {
      root.classList.add('dark');
    } else {
      root.classList.remove('dark');
    }
  }, [activeView, theme]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.sets, JSON.stringify(questionSets));
    } catch {
      // Ignore storage quota warnings
    }
  }, [questionSets]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.history, JSON.stringify(historyEntries));
    } catch {
      // Ignore storage quota warnings
    }
  }, [historyEntries]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.theme, JSON.stringify(theme));
    } catch {
      // Ignore storage quota warnings
    }
  }, [theme]);

  const showToast = useCallback((msg: string) => {
    setToastMessage(msg);
  }, []);

  useEffect(() => {
    if (!toastMessage) return;
    const t = setTimeout(() => setToastMessage(null), 3200);
    return () => clearTimeout(t);
  }, [toastMessage]);

  const handleDriveAuthExpired = useCallback(() => {
    clearAccessToken();
    setAccessToken(null);
    showToast('Google Drive session expired. Please sign in again.');
  }, [showToast]);

  const handleDriveSignIn = useCallback(async (): Promise<string | null> => {
    setIsSigningIn(true);
    try {
      const result = await googleSignIn();
      if (result) {
        setDriveUser(result.user);
        setAccessToken(result.accessToken);
        showToast(`Connected Google Drive as ${result.user.email ?? 'user'}`);
        return result.accessToken;
      }
      return null;
    } catch (err) {
      const msg =
        err instanceof Error ? err.message : 'Google sign-in was cancelled.';
      showToast(msg);
      return null;
    } finally {
      setIsSigningIn(false);
    }
  }, [showToast]);

  const handleDriveLogout = useCallback(async () => {
    await logout();
    setDriveUser(null);
    setAccessToken(null);
    showToast('Disconnected from Google Drive');
  }, [showToast]);

  const handleNavigate = (view: StudioView) => {
    if (view !== 'landing' && activeView === 'landing') {
      setTheme((prev) => loadStored<ThemeMode>(STORAGE_KEYS.theme, prev));
    }
    setActiveView(view);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleToggleTheme = () => {
    setTheme((t) => (t === 'dark' ? 'light' : 'dark'));
  };

  const handleSaveExtractedSet = (
    setName: string,
    docName: string,
    questions: ExtractedQuestion[],
  ) => {
    const newSetId = `set-${Date.now()}`;
    const newSet: QuestionSet = {
      id: newSetId,
      name: setName,
      subject: `${docName.replace(/\.[^.]+$/, '')} · Extracted Set`,
      sourceFileName: docName,
      fileType: docName.toLowerCase().endsWith('.docx') ? 'DOCX' : 'PDF',
      pageCount: queuedDocs.find((d) => d.id === activeDocId)?.pageCount ?? 1,
      totalCount: questions.length,
      questions,
      createdAt: formatNowTimestamp(),
    };
    setQuestionSets((prev) => [newSet, ...prev]);

    const missingCount = questions.filter(
      (q) =>
        q.missingOptionIndex !== undefined &&
        !q.options[q.missingOptionIndex],
    ).length;

    const estimatedBytes = new Blob([JSON.stringify(questions)]).size;
    const newHistory: HistoryEntry = {
      id: `hist-${Date.now()}`,
      name: docName,
      type: 'Extraction',
      countLabel: `${questions.length} Qs`,
      subMeta: missingCount > 0 ? `${missingCount} OCR warning` : 'Clean OCR',
      hasWarning: missingCount > 0,
      timestamp: formatNowTimestamp(),
      status: missingCount > 0 ? 'Needs Review' : 'Completed',
      sizeMB: Number((estimatedBytes / (1024 * 1024)).toFixed(3)),
      sizeBytes: estimatedBytes,
      linkedSetId: newSetId,
    };
    setHistoryEntries((prev) => [newHistory, ...prev]);
    showToast(`Saved "${setName}" to Archive & Question Sets`);
    return newSetId;
  };

  const handleSendToInserter = (questions: ExtractedQuestion[]) => {
    const doc = queuedDocs.find((d) => d.id === activeDocId) ?? queuedDocs[0];
    const docName = doc?.name ?? 'Extracted_Set.pdf';
    const newId = handleSaveExtractedSet(
      `${docName.replace(/\.[^.]+$/, '')} (${questions.length} Qs)`,
      docName,
      questions,
    );
    setInserterSetId(newId);
    setActiveView('inserter');
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleSendCompiledToInserter = (
    title: string,
    questions: ExtractedQuestion[],
  ) => {
    const cleanFileName = `${title.replace(/[^a-zA-Z0-9_\- ]+/g, '').trim().replace(/\s+/g, '_') || 'Compiled_Bank'}.docx`;
    const newSetId = `set-comp-${Date.now()}`;
    const newSet: QuestionSet = {
      id: newSetId,
      name: `${title} (${questions.length} Qs)`,
      subject: title,
      sourceFileName: cleanFileName,
      fileType: 'DOCX',
      pageCount: Math.max(1, Math.ceil(questions.length / 5)),
      totalCount: questions.length,
      questions,
      createdAt: formatNowTimestamp(),
    };
    setQuestionSets((prev) => [newSet, ...prev]);
    setInserterSetId(newSetId);
    setActiveView('inserter');
    window.scrollTo({ top: 0, behavior: 'smooth' });
    showToast(
      `Loaded compiled bank "${title}" (${questions.length} Qs) into PPT Inserter`,
    );
  };

  const handleUploadQuestionFileForInserter = async (file: File) => {
    try {
      const parsed = await parseUploadedQuestionFile(file, {
        excludeHindi: true,
        ignoreHandwritten: true,
        preserveMath: true,
        detectPassages: true,
      });
      const sizeMB = Math.max(0.1, file.size / (1024 * 1024)).toFixed(1);
      const newDocId = `doc-ins-${Date.now()}`;
      const newDoc: QueuedDocument = {
        id: newDocId,
        name: file.name,
        fileType: parsed.fileType,
        pageCount: parsed.pageCount,
        sizeLabel: `${parsed.pageCount} page${parsed.pageCount === 1 ? '' : 's'} · ${parsed.fileType} · ${sizeMB} MB`,
        status: 'Completed',
        progress: 100,
        rawTextPreview: parsed.rawTextPreview,
        rawFullText: parsed.rawFullText,
        pageTexts: parsed.pageTexts,
        pageImages: parsed.pageImages,
        failedPages: parsed.failedPages,
        questionsDetected: parsed.questions.length,
        extractionStats: parsed.extractionStats,
      };
      setQueuedDocs((prev) => [newDoc, ...prev]);
      setActiveDocId(newDocId);
      setExtractorQuestions(parsed.questions);

      const cleanBase = file.name.replace(/\.[^.]+$/, '');
      const newSetId = `set-${Date.now()}`;
      const newSet: QuestionSet = {
        id: newSetId,
        name: `${cleanBase} (${parsed.questions.length} Qs)`,
        subject: cleanBase,
        sourceFileName: file.name,
        fileType: parsed.fileType,
        pageCount: parsed.pageCount,
        totalCount: parsed.questions.length,
        questions: parsed.questions,
        createdAt: formatNowTimestamp(),
      };
      setQuestionSets((prev) => [newSet, ...prev]);
      setInserterSetId(newSetId);
      showToast(
        `Loaded ${parsed.questions.length} question${parsed.questions.length === 1 ? '' : 's'} from ${file.name}`,
      );
    } catch {
      showToast('Could not parse uploaded question file. Please check the format.');
    }
  };

  // Import a Drive file into Question Extractor or PPT Inserter
  const importDriveFileIntoStudio = async (
    file: DriveFileItem,
    token: string,
    targetMode: 'extractor' | 'template',
  ) => {
    const downloadedFile = await downloadDriveFileAsFile({ token, file });

    if (targetMode === 'template') {
      const parsedTpl = await parseUploadedPptxTemplate(downloadedFile);
      setTemplate(parsedTpl);
      setActiveView('inserter');
      showToast(
        `Loaded template "${parsedTpl.fileName}" from Google Drive (${parsedTpl.slideCount} slides)`,
      );
      return;
    }

    const parsed = await parseUploadedQuestionFile(downloadedFile, {
      excludeHindi: true,
      ignoreHandwritten: true,
      preserveMath: true,
      detectPassages: true,
    });

    const sizeMB = (downloadedFile.size / (1024 * 1024)).toFixed(1);
    const newDocId = `doc-drive-${Date.now()}`;
    const newDoc: QueuedDocument = {
      id: newDocId,
      name: downloadedFile.name,
      fileType: parsed.fileType,
      pageCount: parsed.pageCount,
      sizeLabel: `${parsed.pageCount} page${parsed.pageCount === 1 ? '' : 's'} · Google Drive · ${sizeMB} MB`,
      status: 'Completed',
      progress: 100,
      rawTextPreview: parsed.rawTextPreview,
      rawFullText: parsed.rawFullText,
      pageTexts: parsed.pageTexts,
      pageImages: parsed.pageImages,
      failedPages: parsed.failedPages,
      questionsDetected: parsed.questions.length,
      extractionStats: parsed.extractionStats,
    };
    setQueuedDocs((prev) => [newDoc, ...prev]);
    setActiveDocId(newDocId);
    setExtractorQuestions(parsed.questions);
    setActiveView('extractor');
    showToast(
      `Imported "${downloadedFile.name}" from Google Drive (${parsed.questions.length} questions)`,
    );
  };

  // Save generated PPTX or DOCX to Google Drive with explicit user confirmation
  const requestSaveBlobToDrive = async (params: {
    blob: Blob;
    fileName: string;
    mimeType: string;
    onSuccess: () => void;
  }) => {
    let token = accessToken;
    if (!token) {
      token = await handleDriveSignIn();
      if (!token) return;
    }

    let existingFile: DriveFileItem | null = null;
    try {
      existingFile = await findDriveFileByName({
        token,
        name: params.fileName,
      });
    } catch (err) {
      if (err instanceof DriveAuthError) {
        handleDriveAuthExpired();
        return;
      }
    }

    const isOverwrite = Boolean(existingFile);
    const activeToken = token;

    setPendingConfirm({
      title: isOverwrite
        ? `Overwrite "${params.fileName}" in Google Drive?`
        : `Save "${params.fileName}" to Google Drive?`,
      description: isOverwrite
        ? `A file named "${params.fileName}" already exists in your Google Drive. Confirming will replace its existing content.`
        : `This will upload "${params.fileName}" directly to your Google Drive account.`,
      confirmLabel: isOverwrite ? 'Overwrite in Drive' : 'Upload to Drive',
      destructive: isOverwrite,
      onConfirm: async () => {
        try {
          await uploadBlobToDrive({
            token: activeToken,
            blob: params.blob,
            fileName: params.fileName,
            mimeType: params.mimeType,
            existingFileId: existingFile?.id,
          });
          setDriveRefreshTick((n) => n + 1);
          params.onSuccess();
          showToast(
            isOverwrite
              ? `Updated "${params.fileName}" in Google Drive`
              : `Saved "${params.fileName}" to Google Drive`,
          );
        } catch (err) {
          if (err instanceof DriveAuthError) {
            handleDriveAuthExpired();
          } else {
            showToast(
              err instanceof Error
                ? err.message
                : 'Failed to save file to Google Drive.',
            );
          }
        }
      },
    });
  };

  const handleRequestDeleteDriveFile = (file: DriveFileItem) => {
    if (!accessToken) {
      showToast('Please sign in to Google Drive first.');
      return;
    }
    const token = accessToken;
    setPendingConfirm({
      title: `Delete "${file.name}" from Google Drive?`,
      description: `This will permanently delete "${file.name}" from your Google Drive. This action cannot be undone.`,
      confirmLabel: 'Delete Permanently',
      destructive: true,
      onConfirm: async () => {
        try {
          await deleteDriveFile({ token, fileId: file.id });
          setDriveRefreshTick((n) => n + 1);
          showToast(`Deleted "${file.name}" from Google Drive`);
        } catch (err) {
          if (err instanceof DriveAuthError) {
            handleDriveAuthExpired();
          } else {
            showToast(
              err instanceof Error
                ? err.message
                : 'Could not delete file from Google Drive.',
            );
          }
        }
      },
    });
  };

  const handleDownloadDriveFile = async (file: DriveFileItem) => {
    if (!accessToken) {
      showToast('Please sign in to Google Drive first.');
      return;
    }
    try {
      const downloaded = await downloadDriveFileAsFile({
        token: accessToken,
        file,
      });
      const url = URL.createObjectURL(downloaded);
      const a = document.createElement('a');
      a.href = url;
      a.download = downloaded.name;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      showToast(`Downloaded ${downloaded.name} from Google Drive`);
    } catch (err) {
      if (err instanceof DriveAuthError) {
        handleDriveAuthExpired();
      } else {
        showToast(
          err instanceof Error
            ? err.message
            : 'Could not download file from Google Drive.',
        );
      }
    }
  };

  const handleReopenHistoryEntry = (entry: HistoryEntry) => {
    if (entry.type === 'Extraction') {
      const linked = questionSets.find((s) => s.id === entry.linkedSetId);
      if (linked) {
        setExtractorQuestions(linked.questions);
      }
      setActiveView('extractor');
      showToast(`Re-opened ${entry.name} in Question Extractor`);
    } else if (entry.type === 'PPTX') {
      if (entry.linkedSetId) {
        setInserterSetId(entry.linkedSetId);
      }
      setActiveView('inserter');
      showToast(`Re-opened ${entry.name} in PPT Inserter`);
    } else {
      setActiveView('compilation');
      showToast(`Re-opened ${entry.name} in Compilation`);
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleDownloadHistoryEntry = async (entry: HistoryEntry) => {
    const linked =
      questionSets.find((s) => s.id === entry.linkedSetId) ?? questionSets[0];

    if (entry.type === 'PPTX') {
      await exportToPptx({
        deckName: entry.name,
        templateName: template.fileName,
        template,
        slideLayoutIndex: template.isUploadedMaster ? 1 : 3,
        placementMode: template.isUploadedMaster ? 'template' : 'right-half',
        optionLayout: 'stacked',
        subjectLabel: linked.subject,
        questions: linked.questions,
        fontSizePt: 18,
        autoFit: true,
        includePassages: false,
        darkTheme: theme === 'dark',
      });
      showToast(`Downloaded ${entry.name}`);
    } else if (entry.type === 'Compilation') {
      await exportToDocx({
        title: entry.name.replace(/\.[^.]+$/, ''),
        questions: linked.questions,
        includeOptionE: false,
        includeExplanations: true,
        maintainOriginalNumbering: true,
        removeHindi: true,
      });
      showToast(`Downloaded ${entry.name}`);
    } else {
      exportToTxt({
        title: entry.name,
        questions: linked.questions,
        includeOptionE: false,
        includeExplanations: true,
        maintainOriginalNumbering: true,
        removeHindi: true,
        filename: `${entry.name.replace(/\.[^.]+$/, '')}_extracted.txt`,
      });
      showToast(`Downloaded extracted questions for ${entry.name}`);
    }
  };

  const driveBrowserFilter: DriveFileFilter =
    driveModal.mode === 'template' ? 'presentations' : 'documents';

  return (
    <div className="min-h-screen flex flex-col bg-surface text-on-surface overflow-x-clip">
      <TopNavBar
        activeView={activeView}
        onNavigate={handleNavigate}
        theme={theme}
        onToggleTheme={handleToggleTheme}
      />

      {activeView === 'landing' && <LandingPage onNavigate={handleNavigate} />}

      {activeView === 'extractor' && (
        <QuestionExtractorView
          queuedDocs={queuedDocs}
          onAddQueuedDoc={(doc) => setQueuedDocs((prev) => [doc, ...prev])}
          onUpdateQueuedDoc={(id, patch) =>
            setQueuedDocs((prev) =>
              prev.map((d) => (d.id === id ? { ...d, ...patch } : d)),
            )
          }
          activeDocId={activeDocId}
          onSelectActiveDoc={(id) => {
            setActiveDocId(id);
            const matchingSet = questionSets.find(
              (s) => queuedDocs.find((d) => d.id === id)?.name === s.sourceFileName,
            );
            if (matchingSet) {
              setExtractorQuestions(matchingSet.questions);
            }
          }}
          questions={extractorQuestions}
          onUpdateQuestions={setExtractorQuestions}
          onSaveSet={handleSaveExtractedSet}
          onSendToInserter={handleSendToInserter}
          onOpenDriveImport={() =>
            setDriveModal({ open: true, mode: 'extractor' })
          }
          driveUser={driveUser}
          hasDriveToken={Boolean(accessToken)}
          isSigningIn={isSigningIn}
          onDriveSignIn={() => void handleDriveSignIn()}
          onDriveLogout={() => void handleDriveLogout()}
          onToast={showToast}
        />
      )}

      {activeView === 'inserter' && (
        <PptInserterView
          template={template}
          onUpdateTemplate={setTemplate}
          questionSets={questionSets}
          selectedSetId={inserterSetId}
          onSelectSetId={setInserterSetId}
          onUploadQuestionFile={handleUploadQuestionFileForInserter}
          onUpdateSetQuestions={(setId, updatedQuestions) => {
            setQuestionSets((prev) =>
              prev.map((s) =>
                s.id === setId
                  ? {
                      ...s,
                      questions: updatedQuestions,
                      totalCount: updatedQuestions.length,
                    }
                  : s,
              ),
            );
          }}
          theme={theme}
          onOpenDriveTemplate={() =>
            setDriveModal({ open: true, mode: 'template' })
          }
          onSavePptxToDrive={({ blob, fileName, slideCount, setId }) => {
            void requestSaveBlobToDrive({
              blob,
              fileName,
              mimeType:
                'application/vnd.openxmlformats-officedocument.presentationml.presentation',
              onSuccess: () => {
                const newEntry: HistoryEntry = {
                  id: `hist-${Date.now()}`,
                  name: fileName,
                  type: 'PPTX',
                  countLabel: `${slideCount} slides`,
                  subMeta: 'Saved to Google Drive',
                  timestamp: formatNowTimestamp(),
                  status: 'Completed',
                  sizeMB: Number((blob.size / (1024 * 1024)).toFixed(3)),
                  sizeBytes: blob.size,
                  linkedSetId: setId,
                };
                setHistoryEntries((prev) => [newEntry, ...prev]);
              },
            });
          }}
          onRecordHistory={(deckName, slideCount, setId, sizeBytes) => {
            const newEntry: HistoryEntry = {
              id: `hist-${Date.now()}`,
              name: deckName,
              type: 'PPTX',
              countLabel: `${slideCount} slides`,
              subMeta: '16:9 Widescreen',
              timestamp: formatNowTimestamp(),
              status: 'Completed',
              sizeMB: Number(((sizeBytes ?? 0) / (1024 * 1024)).toFixed(3)),
              sizeBytes,
              linkedSetId: setId,
            };
            setHistoryEntries((prev) => [newEntry, ...prev]);
          }}
          onToast={showToast}
        />
      )}

      {activeView === 'compilation' && (
        <CompilationView
          questionSets={questionSets}
          onSendCompiledToInserter={handleSendCompiledToInserter}
          onSaveDocxToDrive={({ blob, fileName, totalQs, sourceCount }) => {
            void requestSaveBlobToDrive({
              blob,
              fileName,
              mimeType:
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
              onSuccess: () => {
                const newEntry: HistoryEntry = {
                  id: `hist-${Date.now()}`,
                  name: fileName,
                  type: 'Compilation',
                  countLabel: `${totalQs} Qs`,
                  subMeta: `${sourceCount} source paper${sourceCount === 1 ? '' : 's'} · Google Drive`,
                  timestamp: formatNowTimestamp(),
                  status: 'Completed',
                  sizeMB: Number((blob.size / (1024 * 1024)).toFixed(3)),
                  sizeBytes: blob.size,
                };
                setHistoryEntries((prev) => [newEntry, ...prev]);
              },
            });
          }}
          onRecordHistory={(name, totalQs, sourceCount, sizeBytes) => {
            const newEntry: HistoryEntry = {
              id: `hist-${Date.now()}`,
              name,
              type: 'Compilation',
              countLabel: `${totalQs} Qs`,
              subMeta: `${sourceCount} source paper${sourceCount === 1 ? '' : 's'}`,
              timestamp: formatNowTimestamp(),
              status: 'Completed',
              sizeMB: Number(((sizeBytes ?? 0) / (1024 * 1024)).toFixed(3)),
              sizeBytes,
            };
            setHistoryEntries((prev) => [newEntry, ...prev]);
          }}
          onToast={showToast}
        />
      )}

      {activeView === 'history' && (
        <HistoryView
          entries={historyEntries}
          questionSetsCount={questionSets.length}
          totalStoredQuestions={questionSets.reduce(
            (sum, s) => sum + s.questions.length,
            0,
          )}
          accessToken={accessToken}
          driveUser={driveUser}
          isSigningIn={isSigningIn}
          driveRefreshTick={driveRefreshTick}
          onDriveSignIn={() => void handleDriveSignIn()}
          onDriveLogout={() => void handleDriveLogout()}
          onDriveAuthExpired={handleDriveAuthExpired}
          onReopenEntry={handleReopenHistoryEntry}
          onDownloadEntry={(entry) => void handleDownloadHistoryEntry(entry)}
          onDeleteEntry={(id, name) => {
            setHistoryEntries((prev) => prev.filter((e) => e.id !== id));
            showToast(`Removed ${name} from history`);
          }}
          onImportDriveFile={(file) => {
            if (!accessToken) {
              showToast('Please sign in to Google Drive first.');
              return;
            }
            const label = formatDriveMimeLabel(file.mimeType);
            const target =
              label === 'PPTX' || label === 'Google Slides'
                ? 'template'
                : 'extractor';
            void importDriveFileIntoStudio(file, accessToken, target).catch(
              (err) => {
                if (err instanceof DriveAuthError) {
                  handleDriveAuthExpired();
                } else {
                  showToast(
                    err instanceof Error
                      ? err.message
                      : 'Failed to import file from Google Drive.',
                  );
                }
              },
            );
          }}
          onDownloadDriveFile={(file) => void handleDownloadDriveFile(file)}
          onRequestDeleteDriveFile={handleRequestDeleteDriveFile}
        />
      )}

      {/* Google Drive File Picker Modal */}
      <DriveBrowserModal
        open={driveModal.open}
        title={
          driveModal.mode === 'template'
            ? 'Load PowerPoint Template from Google Drive'
            : 'Import Exam Paper from Google Drive'
        }
        subtitle={
          driveModal.mode === 'template'
            ? 'Select a .pptx template or Google Slides presentation to load into PPT Inserter.'
            : 'Select a PDF, DOCX, Google Doc, or TXT question paper to extract.'
        }
        filter={driveBrowserFilter}
        accessToken={accessToken}
        user={driveUser}
        isSigningIn={isSigningIn}
        onSignIn={handleDriveSignIn}
        onAuthExpired={handleDriveAuthExpired}
        onSelectFile={async (file, token) => {
          await importDriveFileIntoStudio(file, token, driveModal.mode);
        }}
        onClose={() => setDriveModal((prev) => ({ ...prev, open: false }))}
      />

      {/* Explicit Confirmation Modal for Drive Uploads / Overwrites / Deletes */}
      <ConfirmModal
        open={Boolean(pendingConfirm)}
        title={pendingConfirm?.title ?? ''}
        description={pendingConfirm?.description ?? ''}
        confirmLabel={pendingConfirm?.confirmLabel ?? 'Confirm'}
        destructive={pendingConfirm?.destructive}
        busy={confirmBusy}
        onCancel={() => {
          if (!confirmBusy) setPendingConfirm(null);
        }}
        onConfirm={async () => {
          if (!pendingConfirm) return;
          setConfirmBusy(true);
          try {
            await pendingConfirm.onConfirm();
          } finally {
            setConfirmBusy(false);
            setPendingConfirm(null);
          }
        }}
      />

      {/* Toast Notification */}
      {toastMessage && (
        <div
          role="status"
          className="fixed bottom-24 sm:bottom-6 left-4 right-4 sm:left-auto sm:right-6 sm:max-w-md z-50 flex items-center gap-3 px-4 py-3 rounded-xl bg-inverse-surface text-inverse-on-surface font-label text-xs shadow-lg no-print"
        >
          <span className="material-symbols-outlined text-[18px] text-inverse-primary shrink-0">
            info
          </span>
          <span className="min-w-0 break-words">{toastMessage}</span>
        </div>
      )}
    </div>
  );
}

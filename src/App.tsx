import { useCallback, useEffect, useState } from 'react';
import type { User } from 'firebase/auth';
import { AiWorkspaceView } from './components/AiWorkspaceView';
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
  CompilationExportFormat,
  CompilationSnapshot,
  ExtractedQuestion,
  HistoryEntry,
  HistoryFileType,
  PptxTemplate,
  ProjectVersion,
  QuestionSet,
  QueuedDocument,
  StudioView,
  ThemeMode,
  WorkspaceOutputArtifact,
} from './types';
import {
  buildCompiledDocxBlob,
  buildCompiledPdfBlob,
  buildCompiledSections,
  buildCompiledTxtBlob,
  buildCompiledXlsxBlob,
  inferSetSubject,
  inferSetTopic,
  inferSetYear,
  triggerBlobDownload,
} from './utils/compilationEngine';
import {
  analyzeQuestionQuality,
  exportToDocx,
  exportToPptx,
  exportToTxt,
  parseUploadedPptxTemplate,
  parseUploadedQuestionFile,
} from './utils/documentEngine';
import {
  buildStudioBackupBlob,
  cloneArtifactBlob,
  deleteArtifactBlobs,
  formatExactBytes,
  getArtifactBlob,
  parseStudioBackupFile,
  saveArtifactBlob,
  saveCompilationDraft,
  STUDIO_STORAGE_KEYS,
} from './utils/storageEngine';

const STORAGE_KEYS = STUDIO_STORAGE_KEYS;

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

const VALID_VIEWS: ReadonlySet<StudioView> = new Set([
  'landing',
  'workspace',
  'extractor',
  'inserter',
  'compilation',
  'history',
]);

function readViewFromHash(): StudioView {
  if (typeof window === 'undefined') return 'landing';
  const raw = window.location.hash.replace(/^#\/?/, '').trim() as StudioView;
  return VALID_VIEWS.has(raw) ? raw : 'landing';
}

export default function App() {
  const [activeView, setActiveView] = useState<StudioView>(() =>
    readViewFromHash(),
  );
  const [theme, setTheme] = useState<ThemeMode>(() =>
    loadStored<ThemeMode>(STORAGE_KEYS.theme, 'dark'),
  );
  const [queuedDocs, setQueuedDocs] = useState<QueuedDocument[]>(() => {
    const stored = loadStored<QueuedDocument[]>(STORAGE_KEYS.queuedDocsMeta, []);
    if (!Array.isArray(stored) || stored.length === 0) {
      return INITIAL_QUEUED_DOCS;
    }
    const existingIds = new Set(stored.map((d) => d.id));
    const missingSeeds = INITIAL_QUEUED_DOCS.filter(
      (d) => !existingIds.has(d.id),
    );
    return [...stored, ...missingSeeds];
  });
  const [activeDocId, setActiveDocId] = useState<string>(() => {
    const saved = loadStored<string>(
      STORAGE_KEYS.activeDocId,
      INITIAL_QUEUED_DOCS[0].id,
    );
    return typeof saved === 'string' && saved.trim()
      ? saved
      : INITIAL_QUEUED_DOCS[0].id;
  });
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
  >(() => {
    const savedDraft = loadStored<ExtractedQuestion[] | null>(
      STORAGE_KEYS.extractorDraft,
      null,
    );
    if (Array.isArray(savedDraft) && savedDraft.length > 0) {
      return analyzeQuestionQuality(savedDraft);
    }
    return analyzeQuestionQuality(INITIAL_QUESTION_SETS[0].questions);
  });
  const [inserterSetId, setInserterSetId] = useState<string>(() => {
    const saved = loadStored<string>(
      STORAGE_KEYS.inserterSetId,
      INITIAL_QUESTION_SETS[1].id,
    );
    return typeof saved === 'string' && saved.trim()
      ? saved
      : INITIAL_QUESTION_SETS[1].id;
  });
  const [template, setTemplate] = useState<PptxTemplate>(INITIAL_PPTX_TEMPLATE);
  const [historyEntries, setHistoryEntries] = useState<HistoryEntry[]>(() => {
    const stored = loadStored<HistoryEntry[]>(
      STORAGE_KEYS.history,
      INITIAL_HISTORY,
    );
    // Upgrade legacy entries that lacked real byte counts or version metadata
    return stored.map((entry) => {
      const hasFabricatedLegacySize =
        entry.sizeBytes === undefined && entry.sizeMB >= 50;
      const seedMatch = INITIAL_HISTORY.find((s) => s.id === entry.id);
      if (hasFabricatedLegacySize && seedMatch) {
        return seedMatch;
      }
      const computedBytes =
        entry.sizeBytes !== undefined
          ? entry.sizeBytes
          : new TextEncoder().encode(JSON.stringify(entry)).length;
      const inferredFileType: HistoryFileType =
        entry.fileType ??
        (entry.type === 'PPTX'
          ? 'PPTX'
          : entry.type === 'Compilation'
            ? 'DOCX'
            : entry.name.toLowerCase().endsWith('.docx')
              ? 'DOCX'
              : 'PDF');
      return {
        ...entry,
        fileType: inferredFileType,
        sizeBytes: computedBytes,
        sizeMB: Number((computedBytes / (1024 * 1024)).toFixed(4)),
        sourceFileName: entry.sourceFileName ?? entry.name,
        versions:
          entry.versions && entry.versions.length > 0
            ? entry.versions
            : [
                {
                  id: `${entry.id}-v1`,
                  versionNumber: 1,
                  name: entry.name,
                  timestamp: entry.timestamp,
                  createdAtIso: entry.createdAtIso ?? new Date().toISOString(),
                  note: 'Initial archived version',
                  sizeBytes: computedBytes,
                  questionCount: entry.questionCount,
                  slideCount: entry.slideCount,
                  fileType: inferredFileType,
                  artifactId: entry.artifactId,
                  compilationSnapshot: entry.compilationSnapshot,
                },
              ],
        currentVersion: entry.currentVersion ?? (entry.versions?.length || 1),
      };
    });
  });
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const [storageRefreshTick, setStorageRefreshTick] = useState(0);
  const [reopenedCompilationSnapshot, setReopenedCompilationSnapshot] =
    useState<CompilationSnapshot | null>(null);
  const [reopenedCompilationTick, setReopenedCompilationTick] = useState(0);

  // Google Drive Auth state (access token is kept strictly in-memory)
  const [driveUser, setDriveUser] = useState<User | null>(null);
  const [accessToken, setAccessToken] = useState<string | null>(null);
  const [isSigningIn, setIsSigningIn] = useState(false);
  const [driveRefreshTick, setDriveRefreshTick] = useState(0);

  // Google Drive Browser Modal state
  const [driveModal, setDriveModal] = useState<{
    open: boolean;
    mode: 'extractor' | 'template' | 'workspace';
  }>({ open: false, mode: 'extractor' });
  const [incomingWorkspaceDriveFile, setIncomingWorkspaceDriveFile] =
    useState<File | null>(null);

  // Mandatory confirmation dialog for Drive mutations / permanent deletions / backup restore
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

  // Sync URL hash for GitHub Pages subpath safety & browser back/forward support
  useEffect(() => {
    if (typeof window === 'undefined') return;
    const onHashChange = () => {
      setActiveView(readViewFromHash());
    };
    window.addEventListener('hashchange', onHashChange);
    return () => window.removeEventListener('hashchange', onHashChange);
  }, []);

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const desiredHash = activeView === 'landing' ? '' : `#${activeView}`;
    if (window.location.hash !== desiredHash) {
      if (desiredHash) {
        window.history.replaceState(null, '', desiredHash);
      } else if (window.location.hash) {
        window.history.replaceState(
          null,
          '',
          `${window.location.pathname}${window.location.search}`,
        );
      }
    }
  }, [activeView]);

  // Persist active extractor draft, selected inserter set, and lightweight queued document metadata
  useEffect(() => {
    try {
      localStorage.setItem(
        STORAGE_KEYS.extractorDraft,
        JSON.stringify(extractorQuestions),
      );
    } catch {
      // Ignore storage quota warnings
    }
  }, [extractorQuestions]);

  useEffect(() => {
    try {
      localStorage.setItem(
        STORAGE_KEYS.inserterSetId,
        JSON.stringify(inserterSetId),
      );
    } catch {
      // Ignore storage quota warnings
    }
  }, [inserterSetId]);

  useEffect(() => {
    try {
      localStorage.setItem(
        STORAGE_KEYS.activeDocId,
        JSON.stringify(activeDocId),
      );
    } catch {
      // Ignore storage quota warnings
    }
  }, [activeDocId]);

  useEffect(() => {
    try {
      // Exclude heavy base64 pageImages so localStorage stays compact and fast
      const compactDocs = queuedDocs.slice(0, 20).map((doc) => ({
        ...doc,
        pageImages: undefined,
      }));
      localStorage.setItem(
        STORAGE_KEYS.queuedDocsMeta,
        JSON.stringify(compactDocs),
      );
    } catch {
      // Ignore storage quota warnings
    }
  }, [queuedDocs]);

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
    const nowIso = new Date().toISOString();
    const nowLabel = formatNowTimestamp();
    const newSetId = `set-${Date.now()}`;
    const detectedFileType: 'PDF' | 'DOCX' | 'TXT' = docName
      .toLowerCase()
      .endsWith('.docx')
      ? 'DOCX'
      : docName.toLowerCase().endsWith('.txt')
        ? 'TXT'
        : 'PDF';
    const draftSet: QuestionSet = {
      id: newSetId,
      name: setName,
      subject: `${docName.replace(/\.[^.]+$/, '')} · Extracted Set`,
      sourceFileName: docName,
      fileType: detectedFileType,
      pageCount: queuedDocs.find((d) => d.id === activeDocId)?.pageCount ?? 1,
      totalCount: questions.length,
      questions,
      createdAt: nowLabel,
      createdAtIso: nowIso,
    };
    const newSet: QuestionSet = {
      ...draftSet,
      subject: inferSetSubject(draftSet),
      topic: inferSetTopic(draftSet),
      year: inferSetYear(draftSet),
    };
    setQuestionSets((prev) => [newSet, ...prev]);

    const missingCount = questions.filter(
      (q) =>
        q.missingOptionIndex !== undefined &&
        !q.options[q.missingOptionIndex],
    ).length;

    const exactBytes = new TextEncoder().encode(
      JSON.stringify(questions),
    ).length;
    const histId = `hist-${Date.now()}`;
    const newHistory: HistoryEntry = {
      id: histId,
      name: docName,
      sourceFileName: docName,
      sourceFileNames: [docName],
      type: 'Extraction',
      fileType: detectedFileType,
      countLabel: `${questions.length} Qs`,
      questionCount: questions.length,
      subMeta: missingCount > 0 ? `${missingCount} OCR warning` : 'Clean OCR',
      hasWarning: missingCount > 0,
      timestamp: nowLabel,
      createdAtIso: nowIso,
      updatedAtIso: nowIso,
      status: missingCount > 0 ? 'Needs Review' : 'Completed',
      sizeMB: Number((exactBytes / (1024 * 1024)).toFixed(4)),
      sizeBytes: exactBytes,
      linkedSetId: newSetId,
      currentVersion: 1,
      versions: [
        {
          id: `${histId}-v1`,
          versionNumber: 1,
          name: docName,
          timestamp: nowLabel,
          createdAtIso: nowIso,
          note: `Extracted ${questions.length} question${questions.length === 1 ? '' : 's'} from ${docName}`,
          sizeBytes: exactBytes,
          questionCount: questions.length,
          fileType: detectedFileType,
          questionsSnapshot: questions,
        },
      ],
    };
    setHistoryEntries((prev) => [newHistory, ...prev]);
    setStorageRefreshTick((n) => n + 1);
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

  // Import a Drive file into Question Extractor, PPT Inserter, or AI Workspace
  const importDriveFileIntoStudio = async (
    file: DriveFileItem,
    token: string,
    targetMode: 'extractor' | 'template' | 'workspace',
  ) => {
    const downloadedFile = await downloadDriveFileAsFile({ token, file });

    if (targetMode === 'workspace') {
      setIncomingWorkspaceDriveFile(downloadedFile);
      setActiveView('workspace');
      return;
    }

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

  const handleSaveCompilationProjectSnapshot = (params: {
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
  }): string => {
    const nowIso = new Date().toISOString();
    const nowLabel = formatNowTimestamp();
    const existing = params.projectId
      ? historyEntries.find((e) => e.id === params.projectId)
      : undefined;
    const entryId = existing?.id ?? `hist-comp-${Date.now()}`;
    const nextVersionNum = existing
      ? Math.max(
          existing.currentVersion ?? 1,
          ...(existing.versions ?? []).map((v) => v.versionNumber),
        ) + 1
      : 1;
    const artifactId = params.blob
      ? `art-${entryId}-v${nextVersionNum}-${Date.now()}`
      : undefined;

    if (params.blob && artifactId) {
      void saveArtifactBlob({
        id: artifactId,
        fileName: params.name,
        blob: params.blob,
      }).then(() => setStorageRefreshTick((n) => n + 1));
    }

    const enrichedSnapshot: CompilationSnapshot = {
      ...params.snapshot,
      projectId: entryId,
      savedAtIso: nowIso,
    };

    const newVersion: ProjectVersion = {
      id: `${entryId}-v${nextVersionNum}-${Date.now()}`,
      versionNumber: nextVersionNum,
      name: params.name,
      timestamp: nowLabel,
      createdAtIso: nowIso,
      note: params.note,
      sizeBytes: params.sizeBytes,
      questionCount: params.totalQs,
      fileType: params.fileType,
      artifactId,
      compilationSnapshot: enrichedSnapshot,
    };

    if (existing) {
      setHistoryEntries((prev) =>
        prev.map((e) =>
          e.id === existing.id
            ? {
                ...e,
                name: params.name,
                fileType: params.fileType,
                sourceFileName:
                  params.sourceFileNames[0] ?? e.sourceFileName ?? params.name,
                sourceFileNames: params.sourceFileNames,
                countLabel: `${params.totalQs} Qs`,
                questionCount: params.totalQs,
                subMeta: `${params.sourceCount} source paper${params.sourceCount === 1 ? '' : 's'}`,
                timestamp: nowLabel,
                updatedAtIso: nowIso,
                sizeBytes: params.sizeBytes,
                sizeMB: Number((params.sizeBytes / (1024 * 1024)).toFixed(4)),
                artifactId: artifactId ?? e.artifactId,
                compilationSnapshot: enrichedSnapshot,
                currentVersion: nextVersionNum,
                versions: [...(e.versions ?? []), newVersion],
              }
            : e,
        ),
      );
    } else {
      const newEntry: HistoryEntry = {
        id: entryId,
        name: params.name,
        type: 'Compilation',
        fileType: params.fileType,
        sourceFileName: params.sourceFileNames[0] ?? params.name,
        sourceFileNames: params.sourceFileNames,
        countLabel: `${params.totalQs} Qs`,
        questionCount: params.totalQs,
        subMeta: `${params.sourceCount} source paper${params.sourceCount === 1 ? '' : 's'}`,
        timestamp: nowLabel,
        createdAtIso: nowIso,
        updatedAtIso: nowIso,
        status: 'Completed',
        sizeBytes: params.sizeBytes,
        sizeMB: Number((params.sizeBytes / (1024 * 1024)).toFixed(4)),
        artifactId,
        compilationSnapshot: enrichedSnapshot,
        currentVersion: 1,
        versions: [newVersion],
      };
      setHistoryEntries((prev) => [newEntry, ...prev]);
    }
    setStorageRefreshTick((n) => n + 1);
    return entryId;
  };

  const handleReopenHistoryEntry = (entry: HistoryEntry) => {
    if (entry.type === 'Extraction') {
      const linked = questionSets.find((s) => s.id === entry.linkedSetId);
      const latestSnap = entry.versions
        ?.slice()
        .reverse()
        .find((v) => v.questionsSnapshot)?.questionsSnapshot;
      if (linked) {
        setExtractorQuestions(linked.questions);
      } else if (latestSnap) {
        setExtractorQuestions(latestSnap);
      }
      setActiveView('extractor');
      showToast(`Re-opened "${entry.name}" in Question Extractor`);
    } else if (entry.type === 'PPTX') {
      if (entry.linkedSetId) {
        setInserterSetId(entry.linkedSetId);
      }
      setActiveView('inserter');
      showToast(`Re-opened "${entry.name}" in PPT Inserter`);
    } else {
      if (entry.compilationSnapshot) {
        setReopenedCompilationSnapshot({
          ...entry.compilationSnapshot,
          projectId: entry.id,
        });
        setReopenedCompilationTick((n) => n + 1);
      }
      setActiveView('compilation');
      showToast(`Re-opened "${entry.name}" in Compilation`);
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleDownloadHistoryEntry = async (
    entry: HistoryEntry,
    version?: ProjectVersion,
  ) => {
    const targetName = version?.name ?? entry.name;
    const targetArtifactId = version?.artifactId ?? entry.artifactId;
    if (targetArtifactId) {
      const cached = await getArtifactBlob(targetArtifactId);
      if (cached?.blob) {
        triggerBlobDownload(cached.blob, targetName);
        showToast(
          `Downloaded ${targetName} (${formatExactBytes(cached.blob.size)})`,
        );
        return;
      }
    }

    const linked =
      questionSets.find((s) => s.id === entry.linkedSetId) ?? questionSets[0];

    if (entry.type === 'PPTX') {
      await exportToPptx({
        deckName: targetName,
        templateName: template.fileName,
        template,
        slideLayoutIndex: template.isUploadedMaster ? 1 : 3,
        placementMode: template.isUploadedMaster ? 'template' : 'right-half',
        optionLayout: 'stacked',
        subjectLabel: linked.subject,
        questions: version?.questionsSnapshot ?? linked.questions,
        fontSizePt: 18,
        autoFit: true,
        includePassages: false,
        darkTheme: theme === 'dark',
      });
      showToast(`Downloaded ${targetName}`);
      return;
    }

    if (entry.type === 'Compilation') {
      const snap = version?.compilationSnapshot ?? entry.compilationSnapshot;
      const targetFormat = version?.fileType ?? entry.fileType ?? 'DOCX';
      if (snap) {
        const activeSets = snap.orderedSetIds
          .filter((id) => snap.selectedSetIds.includes(id))
          .map((id) => questionSets.find((s) => s.id === id))
          .filter((s): s is QuestionSet => Boolean(s));
        const { sections } = buildCompiledSections({
          activeSets: activeSets.length > 0 ? activeSets : [linked],
          deselectedKeys: new Set(snap.deselectedQuestionIds ?? []),
          customSectionHeadings: snap.customSectionHeadings ?? {},
          mergedQuestionOverrides: snap.mergedQuestionOverrides ?? {},
          numberingMode: snap.numberingMode ?? 'original',
          customStartNumber: snap.customStartNumber ?? 1,
          customNumberPrefix: snap.customNumberPrefix ?? '',
          removeHindi: snap.removeHindi ?? true,
        });
        const cfg = {
          title: snap.title,
          includeSectionHeadings: snap.includeSectionHeadings,
          pageBreaksBetweenSets: snap.pageBreaksBetweenSets,
          includeSourceReferences: snap.includeSourceReferences,
          numberingMode: snap.numberingMode,
          customStartNumber: snap.customStartNumber,
          customNumberPrefix: snap.customNumberPrefix,
          optionFormat: snap.optionFormat,
          optionLayout: snap.optionLayout,
          paragraphSpacingPt: snap.paragraphSpacingPt,
          removeHindi: snap.removeHindi,
          includeExplanations: snap.includeExplanations,
          includePassages: snap.includePassages,
          titlePage: snap.titlePage,
          headerFooter: snap.headerFooter,
        };
        let blob: Blob;
        if (targetFormat === 'PDF') {
          blob = await buildCompiledPdfBlob(sections, cfg);
        } else if (targetFormat === 'XLSX') {
          blob = await buildCompiledXlsxBlob(sections, cfg);
        } else if (targetFormat === 'TXT') {
          blob = buildCompiledTxtBlob(sections, cfg);
        } else {
          blob = await buildCompiledDocxBlob(sections, cfg);
        }
        triggerBlobDownload(blob, targetName);
        showToast(`Downloaded ${targetName}`);
        return;
      }

      await exportToDocx({
        title: targetName.replace(/\.[^.]+$/, ''),
        questions: linked.questions,
        includeOptionE: false,
        includeExplanations: true,
        maintainOriginalNumbering: true,
        removeHindi: true,
        filename: targetName,
      });
      showToast(`Downloaded ${targetName}`);
      return;
    }

    exportToTxt({
      title: targetName,
      questions: version?.questionsSnapshot ?? linked.questions,
      includeOptionE: false,
      includeExplanations: true,
      maintainOriginalNumbering: true,
      removeHindi: true,
      filename: `${targetName.replace(/\.[^.]+$/, '')}_extracted.txt`,
    });
    showToast(`Downloaded extracted questions for ${targetName}`);
  };

  const handleRenameHistoryEntry = (id: string, newName: string) => {
    const nowIso = new Date().toISOString();
    const nowLabel = formatNowTimestamp();
    setHistoryEntries((prev) =>
      prev.map((entry) => {
        if (entry.id !== id) return entry;
        const nextVer =
          Math.max(
            entry.currentVersion ?? 1,
            ...(entry.versions ?? []).map((v) => v.versionNumber),
          ) + 1;
        const verRecord: ProjectVersion = {
          id: `${entry.id}-v${nextVer}-${Date.now()}`,
          versionNumber: nextVer,
          name: newName,
          timestamp: nowLabel,
          createdAtIso: nowIso,
          note: `Renamed project from "${entry.name}" to "${newName}"`,
          sizeBytes: entry.sizeBytes ?? 0,
          questionCount: entry.questionCount,
          slideCount: entry.slideCount,
          fileType: entry.fileType ?? 'DOCX',
          artifactId: entry.artifactId,
          compilationSnapshot: entry.compilationSnapshot
            ? {
                ...entry.compilationSnapshot,
                title: newName.replace(/\.[^.]+$/, ''),
              }
            : undefined,
        };
        return {
          ...entry,
          name: newName,
          timestamp: nowLabel,
          updatedAtIso: nowIso,
          currentVersion: nextVer,
          compilationSnapshot: verRecord.compilationSnapshot,
          versions: [...(entry.versions ?? []), verRecord],
        };
      }),
    );
    showToast(`Renamed project to "${newName}"`);
  };

  const handleDuplicateHistoryEntry = (entry: HistoryEntry) => {
    const nowIso = new Date().toISOString();
    const nowLabel = formatNowTimestamp();
    const extMatch = entry.name.match(/(\.[^.]+)$/);
    const ext = extMatch ? extMatch[1] : '';
    const base = ext ? entry.name.slice(0, -ext.length) : entry.name;
    const copyName = `${base} (Copy)${ext}`;
    const copyId = `hist-copy-${Date.now()}`;

    let clonedSetId = entry.linkedSetId;
    if (entry.type === 'Extraction' && entry.linkedSetId) {
      const origSet = questionSets.find((s) => s.id === entry.linkedSetId);
      if (origSet) {
        clonedSetId = `set-copy-${Date.now()}`;
        const clonedSet: QuestionSet = {
          ...origSet,
          id: clonedSetId,
          name: `${origSet.name} (Copy)`,
          createdAt: nowLabel,
          createdAtIso: nowIso,
        };
        setQuestionSets((prev) => [clonedSet, ...prev]);
      }
    }

    const newArtifactId = entry.artifactId
      ? `art-${copyId}-v1`
      : undefined;
    if (entry.artifactId && newArtifactId) {
      void cloneArtifactBlob(entry.artifactId, newArtifactId, copyName).then(
        () => setStorageRefreshTick((n) => n + 1),
      );
    }

    const clonedSnapshot = entry.compilationSnapshot
      ? {
          ...entry.compilationSnapshot,
          projectId: copyId,
          title: `${entry.compilationSnapshot.title} (Copy)`,
          savedAtIso: nowIso,
        }
      : undefined;

    const duplicated: HistoryEntry = {
      ...entry,
      id: copyId,
      name: copyName,
      linkedSetId: clonedSetId,
      artifactId: newArtifactId,
      compilationSnapshot: clonedSnapshot,
      timestamp: nowLabel,
      createdAtIso: nowIso,
      updatedAtIso: nowIso,
      currentVersion: 1,
      versions: [
        {
          id: `${copyId}-v1`,
          versionNumber: 1,
          name: copyName,
          timestamp: nowLabel,
          createdAtIso: nowIso,
          note: `Duplicated from "${entry.name}"`,
          sizeBytes: entry.sizeBytes ?? 0,
          questionCount: entry.questionCount,
          slideCount: entry.slideCount,
          fileType: entry.fileType ?? 'DOCX',
          artifactId: newArtifactId,
          compilationSnapshot: clonedSnapshot,
        },
      ],
    };

    setHistoryEntries((prev) => [duplicated, ...prev]);
    setStorageRefreshTick((n) => n + 1);
    showToast(`Duplicated "${entry.name}" as "${copyName}"`);
  };

  const handleRestoreHistoryVersion = (
    entryId: string,
    version: ProjectVersion,
  ) => {
    const nowIso = new Date().toISOString();
    const nowLabel = formatNowTimestamp();

    const targetEntry = historyEntries.find((e) => e.id === entryId);
    if (!targetEntry) return;

    if (version.questionsSnapshot && targetEntry.linkedSetId) {
      setQuestionSets((prev) =>
        prev.map((s) =>
          s.id === targetEntry.linkedSetId
            ? {
                ...s,
                questions: version.questionsSnapshot!,
                totalCount: version.questionsSnapshot!.length,
              }
            : s,
        ),
      );
    }

    const nextVer =
      Math.max(
        targetEntry.currentVersion ?? 1,
        ...(targetEntry.versions ?? []).map((v) => v.versionNumber),
      ) + 1;

    const restoredRecord: ProjectVersion = {
      id: `${entryId}-v${nextVer}-${Date.now()}`,
      versionNumber: nextVer,
      name: version.name,
      timestamp: nowLabel,
      createdAtIso: nowIso,
      note: `Restored from v${version.versionNumber} (${version.timestamp})`,
      sizeBytes: version.sizeBytes,
      questionCount: version.questionCount,
      slideCount: version.slideCount,
      fileType: version.fileType,
      artifactId: version.artifactId,
      questionsSnapshot: version.questionsSnapshot,
      compilationSnapshot: version.compilationSnapshot,
    };

    setHistoryEntries((prev) =>
      prev.map((e) =>
        e.id === entryId
          ? {
              ...e,
              name: version.name,
              fileType: version.fileType,
              sizeBytes: version.sizeBytes,
              sizeMB: Number((version.sizeBytes / (1024 * 1024)).toFixed(4)),
              questionCount: version.questionCount ?? e.questionCount,
              slideCount: version.slideCount ?? e.slideCount,
              countLabel:
                e.type === 'PPTX'
                  ? `${version.slideCount ?? e.slideCount ?? 0} slides`
                  : `${version.questionCount ?? e.questionCount ?? 0} Qs`,
              artifactId: version.artifactId ?? e.artifactId,
              compilationSnapshot:
                version.compilationSnapshot ?? e.compilationSnapshot,
              timestamp: nowLabel,
              updatedAtIso: nowIso,
              currentVersion: nextVer,
              versions: [...(e.versions ?? []), restoredRecord],
            }
          : e,
      ),
    );
    showToast(`Restored "${version.name}" to v${version.versionNumber}`);
  };

  const handleRequestDeleteHistoryEntry = (entry: HistoryEntry) => {
    setPendingConfirm({
      title: `Permanently delete "${entry.name}"?`,
      description: `This will permanently remove "${entry.name}", all ${entry.versions?.length ?? 1} saved version(s), and any cached output files from local browser storage. This action cannot be undone.`,
      confirmLabel: 'Delete Permanently',
      destructive: true,
      onConfirm: async () => {
        const artifactIds = Array.from(
          new Set(
            [
              entry.artifactId,
              ...(entry.versions ?? []).map((v) => v.artifactId),
            ].filter((x): x is string => Boolean(x)),
          ),
        );
        await deleteArtifactBlobs(artifactIds);
        setHistoryEntries((prev) => prev.filter((e) => e.id !== entry.id));
        setStorageRefreshTick((n) => n + 1);
        showToast(`Permanently deleted "${entry.name}"`);
      },
    });
  };

  const handleExportStudioBackup = () => {
    const { blob, fileName } = buildStudioBackupBlob({
      questionSets,
      historyEntries,
    });
    triggerBlobDownload(blob, fileName);
    showToast(
      `Exported recoverable backup ${fileName} (${formatExactBytes(blob.size)})`,
    );
  };

  const handleSaveBackupToDrive = () => {
    const { blob, fileName } = buildStudioBackupBlob({
      questionSets,
      historyEntries,
    });
    void requestSaveBlobToDrive({
      blob,
      fileName,
      mimeType: 'application/json',
      onSuccess: () => {
        showToast(`Saved studio backup "${fileName}" to Google Drive`);
      },
    });
  };

  const handleImportBackupFile = async (file: File) => {
    try {
      const backup = await parseStudioBackupFile(file);
      const dateStr = new Date(backup.exportedAtIso).toLocaleString();
      setPendingConfirm({
        title: `Restore Alexandria Studio Backup?`,
        description: `Backup created ${dateStr} contains ${backup.questionSets.length} question set(s) and ${backup.historyEntries.length} archival project(s). Confirming will merge and restore these records into your studio.`,
        confirmLabel: 'Restore Backup',
        destructive: false,
        onConfirm: async () => {
          setQuestionSets((prev) => {
            const map = new Map<string, QuestionSet>();
            prev.forEach((s) => map.set(s.id, s));
            backup.questionSets.forEach((s) => map.set(s.id, s));
            return Array.from(map.values());
          });
          setHistoryEntries((prev) => {
            const map = new Map<string, HistoryEntry>();
            prev.forEach((e) => map.set(e.id, e));
            backup.historyEntries.forEach((e) => map.set(e.id, e));
            return Array.from(map.values());
          });
          if (backup.compilationDraft) {
            saveCompilationDraft(backup.compilationDraft);
            setReopenedCompilationSnapshot(backup.compilationDraft);
            setReopenedCompilationTick((n) => n + 1);
          }
          if (backup.savedCommands?.length) {
            try {
              localStorage.setItem(
                STORAGE_KEYS.savedCommands,
                JSON.stringify(backup.savedCommands),
              );
            } catch {
              // Ignore
            }
          }
          setStorageRefreshTick((n) => n + 1);
          showToast(
            `Restored ${backup.questionSets.length} set(s) and ${backup.historyEntries.length} history project(s) from backup`,
          );
        },
      });
    } catch (err) {
      showToast(
        err instanceof Error
          ? err.message
          : 'Could not read backup file.',
      );
    }
  };

  const driveBrowserFilter: DriveFileFilter =
    driveModal.mode === 'template'
      ? 'presentations'
      : driveModal.mode === 'workspace'
        ? 'all'
        : 'documents';

  const handleWorkspaceOutputGenerated = useCallback(
    (artifact: WorkspaceOutputArtifact) => {
      const nowIso = new Date().toISOString();
      const nowLabel = formatNowTimestamp();
      const histId = `hist-ws-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`;
      const artifactId = `art-${histId}-v1`;

      void saveArtifactBlob({
        id: artifactId,
        fileName: artifact.fileName,
        blob: artifact.blob,
      }).then(() => setStorageRefreshTick((n) => n + 1));

      const isPptx = artifact.format === 'PPTX';
      const newEntry: HistoryEntry = {
        id: histId,
        name: artifact.fileName,
        sourceFileName: artifact.sourceFileNames[0] ?? artifact.fileName,
        sourceFileNames: artifact.sourceFileNames,
        type: isPptx ? 'PPTX' : 'Compilation',
        fileType: artifact.format,
        countLabel: isPptx
          ? `${artifact.slideCount ?? artifact.questionCount} slides`
          : `${artifact.questionCount} Qs`,
        questionCount: artifact.questionCount,
        slideCount: artifact.slideCount,
        subMeta: 'Generated via AI Workspace',
        hasWarning: artifact.qcWarnings.length > 0,
        timestamp: nowLabel,
        createdAtIso: nowIso,
        updatedAtIso: nowIso,
        status: artifact.status === 'ready' ? 'Completed' : 'Needs Review',
        sizeBytes: artifact.sizeBytes,
        sizeMB: Number((artifact.sizeBytes / (1024 * 1024)).toFixed(4)),
        artifactId,
        currentVersion: 1,
        versions: [
          {
            id: `${histId}-v1`,
            versionNumber: 1,
            name: artifact.fileName,
            timestamp: nowLabel,
            createdAtIso: nowIso,
            note: `Generated ${artifact.format} in AI Workspace (${artifact.questionCount} questions)`,
            sizeBytes: artifact.sizeBytes,
            questionCount: artifact.questionCount,
            slideCount: artifact.slideCount,
            fileType: artifact.format,
            artifactId,
            questionsSnapshot: artifact.questions,
          },
        ],
      };

      setHistoryEntries((prev) => [newEntry, ...prev]);
      setStorageRefreshTick((n) => n + 1);
    },
    [],
  );

  const handleOpenWorkspaceOutputInInserter = useCallback(
    (artifact: WorkspaceOutputArtifact) => {
      if (artifact.template) {
        setTemplate(artifact.template);
      }
      const cleanTitle = artifact.fileName.replace(/\.[^.]+$/, '');
      const newSetId = `set-ws-${Date.now()}`;
      const newSet: QuestionSet = {
        id: newSetId,
        name: `${cleanTitle} (${artifact.questions.length} Qs)`,
        subject: cleanTitle,
        sourceFileName: artifact.sourceFileNames[0] ?? artifact.fileName,
        fileType: 'DOCX',
        pageCount: Math.max(1, Math.ceil(artifact.questions.length / 5)),
        totalCount: artifact.questions.length,
        questions: artifact.questions,
        createdAt: formatNowTimestamp(),
        createdAtIso: new Date().toISOString(),
      };
      setQuestionSets((prev) => [newSet, ...prev]);
      setInserterSetId(newSetId);
      setActiveView('inserter');
      window.scrollTo({ top: 0, behavior: 'smooth' });
      showToast(
        `Opened "${artifact.fileName}" in PPT Inserter for slide-level editing`,
      );
    },
    [showToast],
  );

  const handleOpenWorkspaceQuestionsInExtractor = useCallback(
    (title: string, questions: ExtractedQuestion[]) => {
      setExtractorQuestions(questions);
      setActiveView('extractor');
      window.scrollTo({ top: 0, behavior: 'smooth' });
      showToast(`Loaded "${title}" (${questions.length} Qs) into Question Extractor`);
    },
    [showToast],
  );

  const handleSaveWorkspaceOutputToDrive = useCallback(
    (artifact: WorkspaceOutputArtifact) => {
      void requestSaveBlobToDrive({
        blob: artifact.blob,
        fileName: artifact.fileName,
        mimeType: artifact.mimeType,
        onSuccess: () => {
          showToast(`Saved "${artifact.fileName}" to Google Drive`);
        },
      });
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [accessToken, driveUser, showToast],
  );

  return (
    <div className="min-h-screen flex flex-col bg-surface text-on-surface overflow-x-clip">
      <TopNavBar
        activeView={activeView}
        onNavigate={handleNavigate}
        theme={theme}
        onToggleTheme={handleToggleTheme}
      />

      {activeView === 'landing' && <LandingPage onNavigate={handleNavigate} />}

      {/* Keep AI Workspace mounted when navigating between modules so uploaded files & active chat persist */}
      <div
        className={
          activeView === 'workspace' ? 'flex-1 flex flex-col' : 'hidden'
        }
      >
        <AiWorkspaceView
          questionSets={questionSets}
          fallbackTemplate={template}
          theme={theme}
          onOpenDriveImport={() =>
            setDriveModal({ open: true, mode: 'workspace' })
          }
          incomingDriveFile={incomingWorkspaceDriveFile}
          onConsumeIncomingDriveFile={() => setIncomingWorkspaceDriveFile(null)}
          onOutputGenerated={handleWorkspaceOutputGenerated}
          onOpenOutputInInserter={handleOpenWorkspaceOutputInInserter}
          onOpenQuestionsInExtractor={handleOpenWorkspaceQuestionsInExtractor}
          onSaveOutputToDrive={handleSaveWorkspaceOutputToDrive}
          onToast={showToast}
        />
      </div>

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
                const nowIso = new Date().toISOString();
                const nowLabel = formatNowTimestamp();
                const linkedSet = questionSets.find((s) => s.id === setId);
                const histId = `hist-${Date.now()}`;
                const artifactId = `art-${histId}-v1`;
                void saveArtifactBlob({
                  id: artifactId,
                  fileName,
                  blob,
                }).then(() => setStorageRefreshTick((n) => n + 1));

                const newEntry: HistoryEntry = {
                  id: histId,
                  name: fileName,
                  sourceFileName: linkedSet?.sourceFileName ?? fileName,
                  sourceFileNames: [linkedSet?.sourceFileName ?? fileName],
                  type: 'PPTX',
                  fileType: 'PPTX',
                  countLabel: `${slideCount} slides`,
                  slideCount,
                  questionCount: linkedSet?.questions.length,
                  subMeta: 'Saved to Google Drive',
                  timestamp: nowLabel,
                  createdAtIso: nowIso,
                  updatedAtIso: nowIso,
                  status: 'Completed',
                  sizeMB: Number((blob.size / (1024 * 1024)).toFixed(4)),
                  sizeBytes: blob.size,
                  linkedSetId: setId,
                  artifactId,
                  currentVersion: 1,
                  versions: [
                    {
                      id: `${histId}-v1`,
                      versionNumber: 1,
                      name: fileName,
                      timestamp: nowLabel,
                      createdAtIso: nowIso,
                      note: `Saved ${slideCount}-slide deck to Google Drive`,
                      sizeBytes: blob.size,
                      slideCount,
                      questionCount: linkedSet?.questions.length,
                      fileType: 'PPTX',
                      artifactId,
                    },
                  ],
                };
                setHistoryEntries((prev) => [newEntry, ...prev]);
                setStorageRefreshTick((n) => n + 1);
              },
            });
          }}
          onRecordHistory={(deckName, slideCount, setId, sizeBytes, blob) => {
            const nowIso = new Date().toISOString();
            const nowLabel = formatNowTimestamp();
            const linkedSet = questionSets.find((s) => s.id === setId);
            const histId = `hist-${Date.now()}`;
            const actualBytes = blob?.size ?? sizeBytes ?? 0;
            const artifactId = blob ? `art-${histId}-v1` : undefined;
            if (blob && artifactId) {
              void saveArtifactBlob({
                id: artifactId,
                fileName: deckName,
                blob,
              }).then(() => setStorageRefreshTick((n) => n + 1));
            }
            const newEntry: HistoryEntry = {
              id: histId,
              name: deckName,
              sourceFileName: linkedSet?.sourceFileName ?? deckName,
              sourceFileNames: [linkedSet?.sourceFileName ?? deckName],
              type: 'PPTX',
              fileType: 'PPTX',
              countLabel: `${slideCount} slides`,
              slideCount,
              questionCount: linkedSet?.questions.length,
              subMeta: '16:9 Widescreen',
              timestamp: nowLabel,
              createdAtIso: nowIso,
              updatedAtIso: nowIso,
              status: 'Completed',
              sizeMB: Number((actualBytes / (1024 * 1024)).toFixed(4)),
              sizeBytes: actualBytes,
              linkedSetId: setId,
              artifactId,
              currentVersion: 1,
              versions: [
                {
                  id: `${histId}-v1`,
                  versionNumber: 1,
                  name: deckName,
                  timestamp: nowLabel,
                  createdAtIso: nowIso,
                  note: `Generated ${slideCount}-slide PowerPoint deck`,
                  sizeBytes: actualBytes,
                  slideCount,
                  questionCount: linkedSet?.questions.length,
                  fileType: 'PPTX',
                  artifactId,
                },
              ],
            };
            setHistoryEntries((prev) => [newEntry, ...prev]);
            setStorageRefreshTick((n) => n + 1);
          }}
          onToast={showToast}
        />
      )}

      {activeView === 'compilation' && (
        <CompilationView
          questionSets={questionSets}
          reopenedSnapshot={reopenedCompilationSnapshot}
          reopenedVersionTick={reopenedCompilationTick}
          onSendCompiledToInserter={handleSendCompiledToInserter}
          onSaveDocxToDrive={({
            blob,
            fileName,
            totalQs,
            sourceCount,
            sourceFileNames,
            snapshot,
          }) => {
            void requestSaveBlobToDrive({
              blob,
              fileName,
              mimeType:
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
              onSuccess: () => {
                handleSaveCompilationProjectSnapshot({
                  projectId: snapshot.projectId,
                  name: fileName,
                  fileType: 'DOCX',
                  totalQs,
                  sourceCount,
                  sourceFileNames,
                  sizeBytes: blob.size,
                  blob,
                  snapshot,
                  note: `Uploaded DOCX to Google Drive (${totalQs} Qs)`,
                });
              },
            });
          }}
          onSaveProjectSnapshot={handleSaveCompilationProjectSnapshot}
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
          storageRefreshTick={storageRefreshTick}
          onDriveSignIn={() => void handleDriveSignIn()}
          onDriveLogout={() => void handleDriveLogout()}
          onDriveAuthExpired={handleDriveAuthExpired}
          onReopenEntry={handleReopenHistoryEntry}
          onDownloadEntry={(entry, version) =>
            void handleDownloadHistoryEntry(entry, version)
          }
          onRenameEntry={handleRenameHistoryEntry}
          onDuplicateEntry={handleDuplicateHistoryEntry}
          onRestoreVersion={handleRestoreHistoryVersion}
          onRequestDeleteEntry={handleRequestDeleteHistoryEntry}
          onExportBackup={handleExportStudioBackup}
          onSaveBackupToDrive={handleSaveBackupToDrive}
          onImportBackupFile={(file) => void handleImportBackupFile(file)}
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
            : driveModal.mode === 'workspace'
              ? 'Import File into AI Workspace'
              : 'Import Exam Paper from Google Drive'
        }
        subtitle={
          driveModal.mode === 'template'
            ? 'Select a .pptx template or Google Slides presentation to load into PPT Inserter.'
            : driveModal.mode === 'workspace'
              ? 'Select a PDF, Word document, PowerPoint template, text file, or exam image to add to AI Workspace.'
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

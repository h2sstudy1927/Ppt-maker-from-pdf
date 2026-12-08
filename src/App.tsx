import { useEffect, useState } from 'react';
import { CompilationView } from './components/CompilationView';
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
import type {
  ExtractedQuestion,
  HistoryEntry,
  PptxTemplate,
  QuestionSet,
  QueuedDocument,
  StudioView,
  ThemeMode,
} from './types';
import { exportToDocx, exportToPptx, exportToTxt } from './utils/documentEngine';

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
  const [questionSets, setQuestionSets] = useState<QuestionSet[]>(() =>
    loadStored<QuestionSet[]>(STORAGE_KEYS.sets, INITIAL_QUESTION_SETS),
  );
  const [extractorQuestions, setExtractorQuestions] = useState<
    ExtractedQuestion[]
  >(INITIAL_QUESTION_SETS[0].questions);
  const [inserterSetId, setInserterSetId] = useState<string>(
    INITIAL_QUESTION_SETS[1].id,
  );
  const [template, setTemplate] = useState<PptxTemplate>(INITIAL_PPTX_TEMPLATE);
  const [historyEntries, setHistoryEntries] = useState<HistoryEntry[]>(() =>
    loadStored<HistoryEntry[]>(STORAGE_KEYS.history, INITIAL_HISTORY),
  );
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  // Sync Tailwind dark class on <html>
  useEffect(() => {
    const root = document.documentElement;
    // Landing page showcases the Obsidian Dark design by default; workspace uses chosen theme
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

  const showToast = (msg: string) => {
    setToastMessage(msg);
  };

  useEffect(() => {
    if (!toastMessage) return;
    const t = setTimeout(() => setToastMessage(null), 3000);
    return () => clearTimeout(t);
  }, [toastMessage]);

  const handleNavigate = (view: StudioView) => {
    if (view !== 'landing' && activeView === 'landing') {
      // When entering workspace from landing, default to Editorial Light like _1.html unless user toggled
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
      (q) => q.missingOptionIndex !== undefined && !q.options[q.missingOptionIndex],
    ).length;

    const newHistory: HistoryEntry = {
      id: `hist-${Date.now()}`,
      name: docName,
      type: 'Extraction',
      countLabel: `${questions.length} Qs`,
      subMeta: missingCount > 0 ? `${missingCount} OCR warning` : 'Clean OCR',
      hasWarning: missingCount > 0,
      timestamp: formatNowTimestamp(),
      status: missingCount > 0 ? 'Needs Review' : 'Completed',
      sizeMB: 145,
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
        slideLayoutIndex: 3,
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

  return (
    <div className="min-h-screen flex flex-col bg-surface text-on-surface">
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
            const matchingSet = questionSets.find((s) =>
              queuedDocs.find((d) => d.id === id)?.name === s.sourceFileName,
            );
            if (matchingSet) {
              setExtractorQuestions(matchingSet.questions);
            }
          }}
          questions={extractorQuestions}
          onUpdateQuestions={setExtractorQuestions}
          onSaveSet={handleSaveExtractedSet}
          onSendToInserter={handleSendToInserter}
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
          theme={theme}
          onRecordHistory={(deckName, slideCount, setId) => {
            const newEntry: HistoryEntry = {
              id: `hist-${Date.now()}`,
              name: deckName,
              type: 'PPTX',
              countLabel: `${slideCount} slides`,
              subMeta: '16:9 Widescreen',
              timestamp: formatNowTimestamp(),
              status: 'Completed',
              sizeMB: 185,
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
          onRecordHistory={(name, totalQs, sourceCount) => {
            const newEntry: HistoryEntry = {
              id: `hist-${Date.now()}`,
              name,
              type: 'Compilation',
              countLabel: `${totalQs} Qs`,
              subMeta: `${sourceCount} source paper${sourceCount === 1 ? '' : 's'}`,
              timestamp: formatNowTimestamp(),
              status: 'Completed',
              sizeMB: 160,
            };
            setHistoryEntries((prev) => [newEntry, ...prev]);
          }}
          onToast={showToast}
        />
      )}

      {activeView === 'history' && (
        <HistoryView
          entries={historyEntries}
          onReopenEntry={handleReopenHistoryEntry}
          onDownloadEntry={(entry) => void handleDownloadHistoryEntry(entry)}
          onDeleteEntry={(id, name) => {
            setHistoryEntries((prev) => prev.filter((e) => e.id !== id));
            showToast(`Removed ${name} from history`);
          }}
        />
      )}

      {/* Toast Notification */}
      {toastMessage && (
        <div
          role="status"
          className="fixed bottom-20 sm:bottom-6 right-6 z-50 flex items-center gap-3 px-4 py-3 rounded-xl bg-inverse-surface text-inverse-on-surface font-label text-xs shadow-lg no-print"
        >
          <span className="material-symbols-outlined text-[18px] text-inverse-primary">
            info
          </span>
          <span>{toastMessage}</span>
        </div>
      )}
    </div>
  );
}

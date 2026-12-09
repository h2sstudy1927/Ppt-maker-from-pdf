import type {
  CommandHistoryEntry,
  CompilationSnapshot,
  HistoryEntry,
  QuestionSet,
  SavedCustomCommand,
  StudioBackupPayload,
  StudioStorageMetrics,
} from '../types';

export const STUDIO_STORAGE_KEYS = {
  sets: 'alexandria_question_sets_v1',
  history: 'alexandria_history_v1',
  theme: 'alexandria_theme_v1',
  compilationDraft: 'alexandria_compilation_draft_v1',
  savedCommands: 'alexandria_saved_commands_v1',
  commandHistory: 'alexandria_command_history_v1',
  extractorDraft: 'alexandria_extractor_draft_v1',
  inserterSetId: 'alexandria_inserter_set_v1',
  activeDocId: 'alexandria_active_doc_v1',
  queuedDocsMeta: 'alexandria_queued_docs_meta_v1',
} as const;

const IDB_NAME = 'alexandria_studio_archive_v1';
const IDB_STORE = 'artifacts';
const IDB_VERSION = 1;

export interface StoredArtifactRecord {
  id: string;
  fileName: string;
  mimeType: string;
  sizeBytes: number;
  savedAtIso: string;
  blob: Blob;
}

function openArtifactsDb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === 'undefined') return Promise.resolve(null);
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(IDB_NAME, IDB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(IDB_STORE)) {
          db.createObjectStore(IDB_STORE, { keyPath: 'id' });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function saveArtifactBlob(params: {
  id: string;
  fileName: string;
  blob: Blob;
}): Promise<boolean> {
  const db = await openArtifactsDb();
  if (!db) return false;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      const store = tx.objectStore(IDB_STORE);
      const record: StoredArtifactRecord = {
        id: params.id,
        fileName: params.fileName,
        mimeType: params.blob.type || 'application/octet-stream',
        sizeBytes: params.blob.size,
        savedAtIso: new Date().toISOString(),
        blob: params.blob,
      };
      store.put(record);
      tx.oncomplete = () => {
        db.close();
        resolve(true);
      };
      tx.onerror = () => {
        db.close();
        resolve(false);
      };
    } catch {
      db.close();
      resolve(false);
    }
  });
}

export async function getArtifactBlob(
  id: string,
): Promise<StoredArtifactRecord | null> {
  const db = await openArtifactsDb();
  if (!db) return null;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const store = tx.objectStore(IDB_STORE);
      const req = store.get(id);
      req.onsuccess = () => {
        db.close();
        resolve((req.result as StoredArtifactRecord | undefined) ?? null);
      };
      req.onerror = () => {
        db.close();
        resolve(null);
      };
    } catch {
      db.close();
      resolve(null);
    }
  });
}

export async function cloneArtifactBlob(
  sourceId: string,
  targetId: string,
  newFileName?: string,
): Promise<boolean> {
  const existing = await getArtifactBlob(sourceId);
  if (!existing) return false;
  return saveArtifactBlob({
    id: targetId,
    fileName: newFileName ?? existing.fileName,
    blob: existing.blob,
  });
}

export async function deleteArtifactBlobs(ids: string[]): Promise<void> {
  if (ids.length === 0) return;
  const db = await openArtifactsDb();
  if (!db) return;
  await new Promise<void>((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      const store = tx.objectStore(IDB_STORE);
      for (const id of ids) {
        if (id) store.delete(id);
      }
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        resolve();
      };
    } catch {
      db.close();
      resolve();
    }
  });
}

async function measureIndexedDbArtifacts(): Promise<{
  bytes: number;
  count: number;
}> {
  const db = await openArtifactsDb();
  if (!db) return { bytes: 0, count: 0 };
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const store = tx.objectStore(IDB_STORE);
      const req = store.getAll();
      req.onsuccess = () => {
        db.close();
        const records = (req.result as StoredArtifactRecord[]) ?? [];
        let bytes = 0;
        for (const rec of records) {
          bytes += rec.blob?.size ?? rec.sizeBytes ?? 0;
        }
        resolve({ bytes, count: records.length });
      };
      req.onerror = () => {
        db.close();
        resolve({ bytes: 0, count: 0 });
      };
    } catch {
      db.close();
      resolve({ bytes: 0, count: 0 });
    }
  });
}

export function measureLocalStorageBytes(): number {
  try {
    let total = 0;
    for (let i = 0; i < localStorage.length; i += 1) {
      const key = localStorage.key(i);
      if (!key || !key.startsWith('alexandria_')) continue;
      const val = localStorage.getItem(key);
      if (val !== null) {
        total += new TextEncoder().encode(key).length;
        total += new TextEncoder().encode(val).length;
      }
    }
    return total;
  } catch {
    return 0;
  }
}

export async function measureRealStudioStorage(): Promise<StudioStorageMetrics> {
  const localStorageBytes = measureLocalStorageBytes();
  const idb = await measureIndexedDbArtifacts();
  let browserUsageBytes: number | null = null;
  let browserQuotaBytes: number | null = null;

  try {
    if (
      typeof navigator !== 'undefined' &&
      navigator.storage &&
      typeof navigator.storage.estimate === 'function'
    ) {
      const est = await navigator.storage.estimate();
      if (typeof est.usage === 'number') browserUsageBytes = est.usage;
      if (typeof est.quota === 'number' && est.quota > 0) {
        browserQuotaBytes = est.quota;
      }
    }
  } catch {
    // StorageManager estimate unavailable
  }

  return {
    localStorageBytes,
    indexedDbBytes: idb.bytes,
    indexedDbArtifactCount: idb.count,
    browserUsageBytes,
    browserQuotaBytes,
    measuredAtIso: new Date().toISOString(),
  };
}

export function formatExactBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  if (bytes < 1024) return `${Math.round(bytes)} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) {
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }
  return `${(bytes / 1024 ** 3).toFixed(2)} GB`;
}

export function loadCompilationDraft(): CompilationSnapshot | null {
  try {
    const raw = localStorage.getItem(STUDIO_STORAGE_KEYS.compilationDraft);
    if (!raw) return null;
    return JSON.parse(raw) as CompilationSnapshot;
  } catch {
    return null;
  }
}

export function saveCompilationDraft(snapshot: CompilationSnapshot): boolean {
  try {
    localStorage.setItem(
      STUDIO_STORAGE_KEYS.compilationDraft,
      JSON.stringify({
        ...snapshot,
        savedAtIso: new Date().toISOString(),
      }),
    );
    return true;
  } catch {
    return false;
  }
}

export function buildStudioBackupBlob(params: {
  questionSets: QuestionSet[];
  historyEntries: HistoryEntry[];
}): { blob: Blob; fileName: string; payload: StudioBackupPayload } {
  let compilationDraft: CompilationSnapshot | null = null;
  let savedCommands: SavedCustomCommand[] = [];
  let commandHistory: CommandHistoryEntry[] = [];

  try {
    compilationDraft = loadCompilationDraft();
    const rawCmds = localStorage.getItem(STUDIO_STORAGE_KEYS.savedCommands);
    if (rawCmds) savedCommands = JSON.parse(rawCmds) as SavedCustomCommand[];
    const rawHist = localStorage.getItem(STUDIO_STORAGE_KEYS.commandHistory);
    if (rawHist) commandHistory = JSON.parse(rawHist) as CommandHistoryEntry[];
  } catch {
    // Ignore optional local extras
  }

  const now = new Date();
  const payload: StudioBackupPayload = {
    schemaVersion: 1,
    exportedAtIso: now.toISOString(),
    appName: 'Alexandria Studio',
    questionSets: params.questionSets,
    historyEntries: params.historyEntries,
    compilationDraft,
    savedCommands,
    commandHistory,
  };

  const stamp = now.toISOString().slice(0, 19).replace(/[:T]/g, '-');
  const fileName = `Alexandria_Studio_Backup_${stamp}.json`;
  const blob = new Blob([JSON.stringify(payload, null, 2)], {
    type: 'application/json;charset=utf-8',
  });

  return { blob, fileName, payload };
}

export async function parseStudioBackupFile(
  file: File,
): Promise<StudioBackupPayload> {
  const text = await file.text();
  let parsed: unknown;
  try {
    parsed = JSON.parse(text);
  } catch {
    throw new Error('The selected file is not valid JSON.');
  }

  if (!parsed || typeof parsed !== 'object') {
    throw new Error('Backup file is empty or malformed.');
  }

  const obj = parsed as Partial<StudioBackupPayload>;
  if (
    obj.appName !== 'Alexandria Studio' ||
    !Array.isArray(obj.questionSets) ||
    !Array.isArray(obj.historyEntries)
  ) {
    throw new Error(
      'This file is not a valid Alexandria Studio backup archive.',
    );
  }

  return {
    schemaVersion: 1,
    exportedAtIso: obj.exportedAtIso ?? new Date().toISOString(),
    appName: 'Alexandria Studio',
    questionSets: obj.questionSets,
    historyEntries: obj.historyEntries,
    compilationDraft: obj.compilationDraft ?? null,
    savedCommands: Array.isArray(obj.savedCommands) ? obj.savedCommands : [],
    commandHistory: Array.isArray(obj.commandHistory) ? obj.commandHistory : [],
  };
}

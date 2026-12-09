import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  DriveAuthError,
  type DriveFileItem,
  type DriveStorageQuota,
  formatDriveFileSize,
  formatDriveMimeLabel,
  getDriveStorageQuota,
  listDriveFiles,
} from '../services/googleDrive';
import type {
  HistoryEntry,
  HistoryFileType,
  ProjectVersion,
  StudioStorageMetrics,
} from '../types';
import {
  formatExactBytes,
  measureRealStudioStorage,
} from '../utils/storageEngine';
import { GoogleSignInButton } from './GoogleSignInButton';

interface HistoryViewProps {
  entries: HistoryEntry[];
  questionSetsCount: number;
  totalStoredQuestions: number;
  accessToken: string | null;
  driveUser: User | null;
  isSigningIn: boolean;
  driveRefreshTick: number;
  storageRefreshTick: number;
  onDriveSignIn: () => void;
  onDriveLogout: () => void;
  onDriveAuthExpired: () => void;
  onReopenEntry: (entry: HistoryEntry) => void;
  onDownloadEntry: (entry: HistoryEntry, version?: ProjectVersion) => void;
  onRenameEntry: (id: string, newName: string) => void;
  onDuplicateEntry: (entry: HistoryEntry) => void;
  onRestoreVersion: (entryId: string, version: ProjectVersion) => void;
  onRequestDeleteEntry: (entry: HistoryEntry) => void;
  onExportBackup: () => void;
  onSaveBackupToDrive: () => void;
  onImportBackupFile: (file: File) => void;
  onImportDriveFile: (file: DriveFileItem) => void;
  onDownloadDriveFile: (file: DriveFileItem) => void;
  onRequestDeleteDriveFile: (file: DriveFileItem) => void;
}

type FilterType = 'All' | 'Extraction' | 'PPTX' | 'Compilation';
type FileTypeFilter = 'All' | HistoryFileType;
type DateFilterPreset = 'all' | 'today' | '7d' | '30d' | 'custom';
type LedgerSource = 'local' | 'drive';

function inferEntryFileType(entry: HistoryEntry): HistoryFileType {
  if (entry.fileType) return entry.fileType;
  const lower = entry.name.toLowerCase();
  if (lower.endsWith('.pptx')) return 'PPTX';
  if (lower.endsWith('.docx')) return 'DOCX';
  if (lower.endsWith('.xlsx')) return 'XLSX';
  if (lower.endsWith('.txt')) return 'TXT';
  if (lower.endsWith('.pdf')) return 'PDF';
  if (entry.type === 'PPTX') return 'PPTX';
  if (entry.type === 'Compilation') return 'DOCX';
  return 'PDF';
}

function getEntryDate(entry: HistoryEntry): Date | null {
  if (entry.updatedAtIso) {
    const d = new Date(entry.updatedAtIso);
    if (!Number.isNaN(d.getTime())) return d;
  }
  if (entry.createdAtIso) {
    const d = new Date(entry.createdAtIso);
    if (!Number.isNaN(d.getTime())) return d;
  }
  const datePart = entry.timestamp.split('·')[0]?.trim();
  if (datePart) {
    const d = new Date(datePart);
    if (!Number.isNaN(d.getTime())) return d;
  }
  return null;
}

export function HistoryView({
  entries,
  questionSetsCount,
  totalStoredQuestions,
  accessToken,
  driveUser,
  isSigningIn,
  driveRefreshTick,
  storageRefreshTick,
  onDriveSignIn,
  onDriveLogout,
  onDriveAuthExpired,
  onReopenEntry,
  onDownloadEntry,
  onRenameEntry,
  onDuplicateEntry,
  onRestoreVersion,
  onRequestDeleteEntry,
  onExportBackup,
  onSaveBackupToDrive,
  onImportBackupFile,
  onImportDriveFile,
  onDownloadDriveFile,
  onRequestDeleteDriveFile,
}: HistoryViewProps) {
  const [source, setSource] = useState<LedgerSource>('local');
  const [activeFilter, setActiveFilter] = useState<FilterType>('All');
  const [fileTypeFilter, setFileTypeFilter] = useState<FileTypeFilter>('All');
  const [dateFilter, setDateFilter] = useState<DateFilterPreset>('all');
  const [customFromDate, setCustomFromDate] = useState('');
  const [customToDate, setCustomToDate] = useState('');
  const [searchQuery, setSearchQuery] = useState('');

  // Inline rename state
  const [renamingId, setRenamingId] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState('');

  // Version history modal state
  const [versionModalEntryId, setVersionModalEntryId] = useState<string | null>(
    null,
  );

  // Real storage metrics state
  const [storageMetrics, setStorageMetrics] =
    useState<StudioStorageMetrics | null>(null);

  // Google Drive state
  const [driveFiles, setDriveFiles] = useState<DriveFileItem[]>([]);
  const [driveQuota, setDriveQuota] = useState<DriveStorageQuota | null>(null);
  const [loadingDrive, setLoadingDrive] = useState(false);
  const [driveError, setDriveError] = useState<string | null>(null);

  const backupInputRef = useRef<HTMLInputElement | null>(null);

  // Measure real storage from browser storage providers (localStorage + IndexedDB + StorageManager)
  useEffect(() => {
    let active = true;
    void measureRealStudioStorage().then((metrics) => {
      if (active) setStorageMetrics(metrics);
    });
    return () => {
      active = false;
    };
  }, [entries, questionSetsCount, totalStoredQuestions, storageRefreshTick]);

  const fetchDriveData = useCallback(
    async (token: string, query: string) => {
      setLoadingDrive(true);
      setDriveError(null);
      try {
        const [files, quota] = await Promise.all([
          listDriveFiles({ token, search: query, filter: 'all', pageSize: 35 }),
          getDriveStorageQuota(token),
        ]);
        setDriveFiles(files);
        setDriveQuota(quota);
      } catch (err) {
        if (err instanceof DriveAuthError) {
          onDriveAuthExpired();
        } else {
          setDriveError(
            err instanceof Error
              ? err.message
              : 'Failed to load Google Drive files.',
          );
        }
      } finally {
        setLoadingDrive(false);
      }
    },
    [onDriveAuthExpired],
  );

  useEffect(() => {
    if (source !== 'drive' || !accessToken) return;
    const timer = setTimeout(() => {
      void fetchDriveData(accessToken, searchQuery);
    }, 180);
    return () => clearTimeout(timer);
  }, [source, accessToken, searchQuery, driveRefreshTick, fetchDriveData]);

  const categoryCounts = useMemo(() => {
    return {
      All: entries.length,
      Extraction: entries.filter((e) => e.type === 'Extraction').length,
      PPTX: entries.filter((e) => e.type === 'PPTX').length,
      Compilation: entries.filter((e) => e.type === 'Compilation').length,
    };
  }, [entries]);

  const filteredLocalEntries = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const now = new Date();
    const startOfToday = new Date(
      now.getFullYear(),
      now.getMonth(),
      now.getDate(),
    );

    return entries.filter((entry) => {
      if (activeFilter !== 'All' && entry.type !== activeFilter) return false;

      const fType = inferEntryFileType(entry);
      if (fileTypeFilter !== 'All' && fType !== fileTypeFilter) return false;

      if (dateFilter !== 'all') {
        const d = getEntryDate(entry);
        if (!d) return false;
        if (dateFilter === 'today' && d < startOfToday) return false;
        if (
          dateFilter === '7d' &&
          now.getTime() - d.getTime() > 7 * 24 * 60 * 60 * 1000
        ) {
          return false;
        }
        if (
          dateFilter === '30d' &&
          now.getTime() - d.getTime() > 30 * 24 * 60 * 60 * 1000
        ) {
          return false;
        }
        if (dateFilter === 'custom') {
          if (customFromDate) {
            const fromD = new Date(`${customFromDate}T00:00:00`);
            if (d < fromD) return false;
          }
          if (customToDate) {
            const toD = new Date(`${customToDate}T23:59:59`);
            if (d > toD) return false;
          }
        }
      }

      if (!q) return true;
      const sourceFilesText = [
        entry.sourceFileName ?? '',
        ...(entry.sourceFileNames ?? []),
      ].join(' ');
      const hay = `${entry.name} ${sourceFilesText} ${entry.subMeta} ${entry.type} ${fType}`.toLowerCase();
      return hay.includes(q);
    });
  }, [
    entries,
    activeFilter,
    fileTypeFilter,
    dateFilter,
    customFromDate,
    customToDate,
    searchQuery,
  ]);

  const filteredDriveFiles = useMemo(() => {
    const now = new Date();
    const startOfToday = new Date(
      now.getFullYear(),
      now.getMonth(),
      now.getDate(),
    );

    return driveFiles.filter((file) => {
      const lbl = formatDriveMimeLabel(file.mimeType);
      if (activeFilter === 'PPTX' && lbl !== 'PPTX' && lbl !== 'Google Slides') {
        return false;
      }
      if (activeFilter === 'Extraction' && lbl !== 'PDF' && lbl !== 'TXT') {
        return false;
      }
      if (
        activeFilter === 'Compilation' &&
        lbl !== 'DOCX' &&
        lbl !== 'Google Doc'
      ) {
        return false;
      }
      if (fileTypeFilter !== 'All') {
        if (
          fileTypeFilter === 'PPTX' &&
          lbl !== 'PPTX' &&
          lbl !== 'Google Slides'
        ) {
          return false;
        } else if (
          fileTypeFilter === 'DOCX' &&
          lbl !== 'DOCX' &&
          lbl !== 'Google Doc'
        ) {
          return false;
        } else if (
          fileTypeFilter !== 'PPTX' &&
          fileTypeFilter !== 'DOCX' &&
          lbl !== fileTypeFilter
        ) {
          return false;
        }
      }
      if (dateFilter !== 'all' && file.modifiedTime) {
        const d = new Date(file.modifiedTime);
        if (dateFilter === 'today' && d < startOfToday) return false;
        if (
          dateFilter === '7d' &&
          now.getTime() - d.getTime() > 7 * 24 * 60 * 60 * 1000
        ) {
          return false;
        }
        if (
          dateFilter === '30d' &&
          now.getTime() - d.getTime() > 30 * 24 * 60 * 60 * 1000
        ) {
          return false;
        }
        if (dateFilter === 'custom') {
          if (customFromDate && d < new Date(`${customFromDate}T00:00:00`)) {
            return false;
          }
          if (customToDate && d > new Date(`${customToDate}T23:59:59`)) {
            return false;
          }
        }
      }
      return true;
    });
  }, [
    driveFiles,
    activeFilter,
    fileTypeFilter,
    dateFilter,
    customFromDate,
    customToDate,
  ]);

  const activeVersionEntry = useMemo(
    () => entries.find((e) => e.id === versionModalEntryId) ?? null,
    [entries, versionModalEntryId],
  );

  const showDriveQuota =
    source === 'drive' && driveQuota && driveQuota.limitBytes > 0;
  const usedGB = showDriveQuota ? driveQuota.usageBytes / 1024 ** 3 : 0;
  const maxGB = showDriveQuota ? driveQuota.limitBytes / 1024 ** 3 : 0;
  const drivePct = Math.min(100, maxGB > 0 ? (usedGB / maxGB) * 100 : 0);
  const availGB = Math.max(0, maxGB - usedGB);

  const totalStudioStoredBytes =
    (storageMetrics?.localStorageBytes ?? 0) +
    (storageMetrics?.indexedDbBytes ?? 0);
  const browserQuotaBytes = storageMetrics?.browserQuotaBytes ?? null;
  const browserUsageBytes = storageMetrics?.browserUsageBytes ?? null;
  const browserPct =
    browserQuotaBytes && browserUsageBytes !== null
      ? Math.min(100, (browserUsageBytes / browserQuotaBytes) * 100)
      : null;

  const filterButtons: { key: FilterType; label: string }[] = [
    { key: 'All', label: 'All' },
    { key: 'Extraction', label: 'Extractions' },
    { key: 'PPTX', label: 'PPTX Decks' },
    { key: 'Compilation', label: 'Compiled Docs' },
  ];

  const startRename = (entry: HistoryEntry) => {
    setRenamingId(entry.id);
    setRenameDraft(entry.name);
  };

  const commitRename = (entryId: string) => {
    const trimmed = renameDraft.trim();
    if (trimmed) {
      onRenameEntry(entryId, trimmed);
    }
    setRenamingId(null);
    setRenameDraft('');
  };

  const getReopenLabel = (type: HistoryEntry['type']) => {
    if (type === 'Extraction') return 'Open in Extractor';
    if (type === 'PPTX') return 'Open in PPT Inserter';
    return 'Open in Compilation';
  };

  const hasActiveFilters =
    activeFilter !== 'All' ||
    fileTypeFilter !== 'All' ||
    dateFilter !== 'all' ||
    searchQuery.trim() !== '';

  return (
    <main className="flex-1 w-full max-w-7xl mx-auto px-4 sm:px-6 md:px-8 py-6 sm:py-10">
      {/* Editorial Header & Real Storage Summary */}
      <section className="grid grid-cols-1 lg:grid-cols-12 gap-6 lg:gap-8 items-start mb-7 sm:mb-9">
        <div className="lg:col-span-7 min-w-0">
          <p className="font-label text-xs font-semibold tracking-wider text-tertiary uppercase mb-2">
            Archival Ledger &amp; Version Control
          </p>
          <h1 className="font-headline text-2xl sm:text-4xl font-bold text-on-surface tracking-tight leading-tight">
            Document &amp; Deck History
          </h1>
          <p className="font-body text-on-surface-variant text-sm sm:text-base mt-2 max-w-2xl leading-relaxed">
            Manage extractions, PowerPoint decks, compiled assessments, and
            Google Drive files. Re-open projects in their workspace, inspect or
            restore previous versions, and export recoverable backups.
          </p>

          {/* Source Switcher + Backup Controls */}
          <div className="mt-5 flex flex-wrap items-center gap-2.5">
            <div className="inline-flex items-center p-1 rounded-lg bg-surface-container-low border border-outline-variant/20">
              <button
                type="button"
                onClick={() => setSource('local')}
                className={`min-h-[38px] px-3.5 py-1.5 rounded-md font-label text-xs font-semibold transition-all cursor-pointer whitespace-nowrap ${
                  source === 'local'
                    ? 'bg-surface-container-lowest text-primary shadow-xs'
                    : 'text-on-surface-variant hover:text-on-surface'
                }`}
              >
                Studio Archive
              </button>
              <button
                type="button"
                onClick={() => setSource('drive')}
                className={`min-h-[38px] inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-md font-label text-xs font-semibold transition-all cursor-pointer whitespace-nowrap ${
                  source === 'drive'
                    ? 'bg-surface-container-lowest text-primary shadow-xs'
                    : 'text-on-surface-variant hover:text-on-surface'
                }`}
              >
                <span className="material-symbols-outlined text-[15px]">
                  add_to_drive
                </span>
                <span>Google Drive</span>
              </button>
            </div>

            {/* Backup & Restore Actions */}
            <button
              type="button"
              onClick={onExportBackup}
              className="min-h-[40px] inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-surface-container-low hover:bg-surface-container-high border border-outline-variant/20 font-label text-xs font-semibold text-on-surface cursor-pointer"
            >
              <span className="material-symbols-outlined text-[16px] text-primary">
                cloud_download
              </span>
              <span>Export Backup</span>
            </button>

            <input
              ref={backupInputRef}
              type="file"
              accept=".json,application/json"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) onImportBackupFile(file);
                e.target.value = '';
              }}
            />
            <button
              type="button"
              onClick={() => backupInputRef.current?.click()}
              className="min-h-[40px] inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-surface-container-low hover:bg-surface-container-high border border-outline-variant/20 font-label text-xs font-semibold text-on-surface cursor-pointer"
            >
              <span className="material-symbols-outlined text-[16px] text-secondary">
                restore
              </span>
              <span>Restore Backup</span>
            </button>

            {accessToken && driveUser ? (
              <div className="flex flex-wrap items-center gap-2 font-label text-xs text-on-surface-variant min-w-0">
                <button
                  type="button"
                  onClick={onSaveBackupToDrive}
                  className="min-h-[38px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-surface-container-low hover:bg-surface-container-high border border-outline-variant/20 text-primary font-semibold cursor-pointer"
                >
                  <span className="material-symbols-outlined text-[15px]">
                    backup
                  </span>
                  <span>Backup to Drive</span>
                </button>
                <span className="truncate max-w-[180px]">
                  {driveUser.email}
                </span>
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

        {/* Real Storage Usage Card (Zero Fabricated Numbers) */}
        <div className="lg:col-span-5 bg-surface-container-low rounded-xl p-4 sm:p-5 border border-outline-variant/15 min-w-0 space-y-3">
          {showDriveQuota ? (
            <>
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-2 min-w-0">
                  <span className="material-symbols-outlined text-[18px] text-primary shrink-0">
                    add_to_drive
                  </span>
                  <span className="font-label text-xs font-semibold text-on-surface truncate">
                    Google Drive Storage (Live Quota)
                  </span>
                </div>
                <span className="font-label text-xs text-on-surface-variant tabular-nums shrink-0">
                  {usedGB.toFixed(2)} GB / {maxGB.toFixed(2)} GB
                </span>
              </div>
              <div className="w-full h-2 bg-surface-container-highest rounded-full overflow-hidden">
                <div
                  className="h-full bg-gradient-to-r from-primary to-primary-container rounded-full transition-all duration-300"
                  style={{ width: `${drivePct.toFixed(1)}%` }}
                />
              </div>
              <div className="flex items-center justify-between text-xs font-label text-on-surface-variant tabular-nums">
                <span>
                  {driveFiles.length} Drive file
                  {driveFiles.length === 1 ? '' : 's'}
                </span>
                <span className="text-primary font-medium">
                  {availGB.toFixed(2)} GB available
                </span>
              </div>
            </>
          ) : (
            <>
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-2 min-w-0">
                  <span className="material-symbols-outlined text-[18px] text-primary shrink-0">
                    storage
                  </span>
                  <span className="font-label text-xs font-semibold text-on-surface truncate">
                    Actual Browser Storage Usage
                  </span>
                </div>
                <span className="font-label text-xs font-semibold text-primary tabular-nums shrink-0">
                  {formatExactBytes(totalStudioStoredBytes)}
                </span>
              </div>

              <div className="grid grid-cols-2 gap-2 text-xs">
                <div className="bg-surface-container-lowest rounded-lg p-2.5 border border-outline-variant/10">
                  <span className="block font-label text-[11px] text-on-surface-variant">
                    Archive Data (localStorage)
                  </span>
                  <span className="font-headline text-sm font-bold text-on-surface tabular-nums">
                    {formatExactBytes(storageMetrics?.localStorageBytes ?? 0)}
                  </span>
                </div>
                <div className="bg-surface-container-lowest rounded-lg p-2.5 border border-outline-variant/10">
                  <span className="block font-label text-[11px] text-on-surface-variant">
                    Saved Outputs (IndexedDB)
                  </span>
                  <span className="font-headline text-sm font-bold text-on-surface tabular-nums">
                    {formatExactBytes(storageMetrics?.indexedDbBytes ?? 0)}
                    <span className="font-label text-[11px] font-normal text-on-surface-variant ml-1">
                      ({storageMetrics?.indexedDbArtifactCount ?? 0} file
                      {(storageMetrics?.indexedDbArtifactCount ?? 0) === 1
                        ? ''
                        : 's'}
                      )
                    </span>
                  </span>
                </div>
              </div>

              {browserQuotaBytes && browserUsageBytes !== null && browserPct !== null && (
                <div className="space-y-1">
                  <div className="flex items-center justify-between font-label text-[11px] text-on-surface-variant tabular-nums">
                    <span>Browser Origin Quota</span>
                    <span>
                      {formatExactBytes(browserUsageBytes)} /{' '}
                      {formatExactBytes(browserQuotaBytes)}
                    </span>
                  </div>
                  <div className="w-full h-1.5 bg-surface-container-highest rounded-full overflow-hidden">
                    <div
                      className="h-full bg-gradient-to-r from-primary to-primary-container rounded-full"
                      style={{ width: `${Math.max(1, browserPct).toFixed(2)}%` }}
                    />
                  </div>
                </div>
              )}

              <div className="grid grid-cols-3 gap-2 text-center pt-1">
                <div className="bg-surface-container-lowest rounded-lg py-1.5 px-2 border border-outline-variant/10">
                  <p className="font-headline text-sm font-bold text-on-surface tabular-nums">
                    {entries.length}
                  </p>
                  <p className="font-label text-[10px] text-on-surface-variant">
                    Projects
                  </p>
                </div>
                <div className="bg-surface-container-lowest rounded-lg py-1.5 px-2 border border-outline-variant/10">
                  <p className="font-headline text-sm font-bold text-on-surface tabular-nums">
                    {questionSetsCount}
                  </p>
                  <p className="font-label text-[10px] text-on-surface-variant">
                    Question Sets
                  </p>
                </div>
                <div className="bg-surface-container-lowest rounded-lg py-1.5 px-2 border border-outline-variant/10">
                  <p className="font-headline text-sm font-bold text-primary tabular-nums">
                    {totalStoredQuestions}
                  </p>
                  <p className="font-label text-[10px] text-on-surface-variant">
                    Questions
                  </p>
                </div>
              </div>
            </>
          )}
        </div>
      </section>

      {/* Category Tabs, File Type Filter, Date Filter & Search */}
      <section className="space-y-3 mb-6">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          {/* Category Tabs */}
          <div
            aria-label="Filter archive by category"
            className="flex flex-wrap items-center gap-2"
            role="tablist"
          >
            {filterButtons.map((btn) => {
              const active = activeFilter === btn.key;
              return (
                <button
                  key={btn.key}
                  type="button"
                  role="tab"
                  aria-selected={active}
                  onClick={() => setActiveFilter(btn.key)}
                  className={`min-h-[40px] px-3.5 py-2 rounded-lg font-label text-xs transition-all duration-200 cursor-pointer whitespace-nowrap inline-flex items-center gap-1.5 ${
                    active
                      ? 'bg-primary text-on-primary font-semibold shadow-sm'
                      : 'bg-surface-container-low text-on-surface-variant font-medium hover:bg-surface-container-high hover:text-on-surface'
                  }`}
                >
                  <span>{btn.label}</span>
                  {source === 'local' && (
                    <span
                      className={`px-1.5 py-0.5 rounded text-[10px] tabular-nums ${
                        active
                          ? 'bg-on-primary/20 text-on-primary'
                          : 'bg-surface-container-high text-on-surface-variant'
                      }`}
                    >
                      {categoryCounts[btn.key]}
                    </span>
                  )}
                </button>
              );
            })}
          </div>

          {/* Search Bar */}
          <div className="flex items-center gap-2 w-full lg:w-auto">
            <div className="relative flex-1 lg:w-80">
              <span className="material-symbols-outlined text-[18px] text-outline absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none">
                search
              </span>
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder={
                  source === 'drive'
                    ? 'Search Google Drive files...'
                    : 'Search project name or source filename...'
                }
                className="w-full min-h-[42px] pl-10 pr-4 py-2 bg-surface-container-lowest rounded-xl text-sm font-body text-on-surface placeholder:text-outline ring-1 ring-outline-variant/20 focus:ring-2 focus:ring-primary focus:outline-none transition-all"
              />
            </div>
            {source === 'drive' && accessToken && (
              <button
                type="button"
                onClick={() => void fetchDriveData(accessToken, searchQuery)}
                title="Refresh Google Drive files"
                aria-label="Refresh Google Drive files"
                className="w-10 h-10 rounded-xl bg-surface-container-lowest ring-1 ring-outline-variant/20 text-on-surface-variant hover:text-primary transition-colors cursor-pointer shrink-0 flex items-center justify-center"
              >
                <span className="material-symbols-outlined text-[18px]">
                  refresh
                </span>
              </button>
            )}
          </div>
        </div>

        {/* Secondary Filter Bar: File Type & Date Range */}
        <div className="flex flex-wrap items-center gap-2.5 p-3 rounded-xl bg-surface-container-low border border-outline-variant/15">
          <div className="flex items-center gap-2">
            <label
              htmlFor="history-file-type"
              className="font-label text-xs text-on-surface-variant whitespace-nowrap"
            >
              File Type:
            </label>
            <select
              id="history-file-type"
              value={fileTypeFilter}
              onChange={(e) =>
                setFileTypeFilter(e.target.value as FileTypeFilter)
              }
              className="min-h-[36px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 py-1 text-xs font-body text-on-surface focus:border-primary focus:outline-none"
            >
              <option value="All">All Types</option>
              <option value="PDF">PDF</option>
              <option value="DOCX">DOCX</option>
              <option value="PPTX">PPTX</option>
              <option value="XLSX">XLSX</option>
              <option value="TXT">TXT</option>
            </select>
          </div>

          <div className="flex items-center gap-2">
            <label
              htmlFor="history-date-filter"
              className="font-label text-xs text-on-surface-variant whitespace-nowrap"
            >
              Date:
            </label>
            <select
              id="history-date-filter"
              value={dateFilter}
              onChange={(e) =>
                setDateFilter(e.target.value as DateFilterPreset)
              }
              className="min-h-[36px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 py-1 text-xs font-body text-on-surface focus:border-primary focus:outline-none"
            >
              <option value="all">All Dates</option>
              <option value="today">Today</option>
              <option value="7d">Last 7 Days</option>
              <option value="30d">Last 30 Days</option>
              <option value="custom">Custom Range</option>
            </select>
          </div>

          {dateFilter === 'custom' && (
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="date"
                value={customFromDate}
                onChange={(e) => setCustomFromDate(e.target.value)}
                aria-label="Filter from date"
                className="min-h-[36px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 py-1 text-xs font-body text-on-surface"
              />
              <span className="font-label text-xs text-on-surface-variant">
                to
              </span>
              <input
                type="date"
                value={customToDate}
                onChange={(e) => setCustomToDate(e.target.value)}
                aria-label="Filter to date"
                className="min-h-[36px] rounded-lg bg-surface-container-lowest border border-outline-variant/25 px-2.5 py-1 text-xs font-body text-on-surface"
              />
            </div>
          )}

          {hasActiveFilters && (
            <button
              type="button"
              onClick={() => {
                setActiveFilter('All');
                setFileTypeFilter('All');
                setDateFilter('all');
                setCustomFromDate('');
                setCustomToDate('');
                setSearchQuery('');
              }}
              className="ml-auto font-label text-xs font-semibold text-primary hover:underline cursor-pointer"
            >
              Reset All Filters
            </button>
          )}
        </div>
      </section>

      {/* Ledger Body: Responsive Cards on Mobile/Tablet, Structured Ledger on Desktop */}
      <section className="bg-surface-container-low rounded-xl p-3 sm:p-4 border border-outline-variant/15">
        {/* Desktop Column Headers */}
        <div className="hidden lg:grid lg:grid-cols-12 gap-3 px-4 py-2.5 font-label text-xs font-semibold text-on-surface-variant tracking-wide">
          <div className="col-span-4">Project &amp; Source Filename</div>
          <div className="col-span-2">Category &amp; File</div>
          <div className="col-span-2">
            {source === 'drive' ? 'File Size' : 'Counts & Size'}
          </div>
          <div className="col-span-2">
            {source === 'drive' ? 'Last Modified' : 'Updated & Version'}
          </div>
          <div className="col-span-2 text-right">Actions</div>
        </div>

        {source === 'drive' ? (
          !accessToken ? (
            <div className="py-12 sm:py-14 px-4 text-center flex flex-col items-center justify-center gap-4">
              <div className="w-12 h-12 rounded-xl bg-primary-fixed/60 text-primary flex items-center justify-center">
                <span className="material-symbols-outlined text-2xl">
                  add_to_drive
                </span>
              </div>
              <div className="space-y-1 max-w-md">
                <p className="font-headline text-lg font-semibold text-on-surface">
                  Sign in to browse your Google Drive
                </p>
                <p className="font-body text-sm text-on-surface-variant">
                  Import exam PDFs, Word papers, or PowerPoint templates from
                  Drive, and manage your saved Alexandria decks and backups.
                </p>
              </div>
              <GoogleSignInButton
                onClick={onDriveSignIn}
                loading={isSigningIn}
              />
            </div>
          ) : loadingDrive ? (
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-1 gap-3 p-1">
              {[1, 2, 3, 4].map((n) => (
                <div
                  key={n}
                  className="h-32 lg:h-16 rounded-xl bg-surface-container-lowest animate-pulse"
                />
              ))}
            </div>
          ) : driveError ? (
            <div className="py-10 px-4 text-center space-y-3">
              <span className="material-symbols-outlined text-3xl text-error">
                error
              </span>
              <p className="font-body text-sm text-on-surface">{driveError}</p>
              <button
                type="button"
                onClick={() => void fetchDriveData(accessToken, searchQuery)}
                className="min-h-[42px] px-5 py-2 rounded-lg bg-primary text-on-primary font-label text-xs font-semibold cursor-pointer"
              >
                Retry
              </button>
            </div>
          ) : filteredDriveFiles.length === 0 ? (
            <div className="py-14 px-4 text-center space-y-2">
              <span className="material-symbols-outlined text-4xl text-outline">
                folder_off
              </span>
              <p className="font-headline text-lg font-semibold text-on-surface">
                No matching Google Drive files
              </p>
              <p className="font-body text-sm text-on-surface-variant">
                Try another filter or save a presentation or compiled document
                to Drive.
              </p>
            </div>
          ) : (
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-1 gap-3">
              {filteredDriveFiles.map((file) => {
                const mimeLabel = formatDriveMimeLabel(file.mimeType);
                const isSlide =
                  mimeLabel === 'PPTX' || mimeLabel === 'Google Slides';
                const iconName = isSlide
                  ? 'slideshow'
                  : mimeLabel === 'PDF'
                    ? 'picture_as_pdf'
                    : 'description';
                const iconBoxClass = isSlide
                  ? 'bg-tertiary-fixed/70 text-on-tertiary-fixed-variant'
                  : mimeLabel === 'PDF'
                    ? 'bg-primary-fixed/60 text-primary'
                    : 'bg-secondary-container text-on-secondary-fixed-variant';
                const modified = file.modifiedTime
                  ? new Date(file.modifiedTime).toLocaleDateString('en-US', {
                      month: 'short',
                      day: 'numeric',
                      year: 'numeric',
                    })
                  : '—';

                return (
                  <article
                    key={file.id}
                    className="bg-surface-container-lowest rounded-xl p-4 sm:p-5 flex flex-col justify-between gap-3.5 lg:grid lg:grid-cols-12 lg:gap-3 lg:items-center lg:px-4 lg:py-3.5 transition-all duration-200 hover:bg-surface-bright border border-outline-variant/15 lg:border-outline-variant/10 min-w-0"
                  >
                    <div className="lg:col-span-4 flex items-start lg:items-center gap-3 min-w-0">
                      <div
                        className={`w-10 h-10 rounded-lg flex items-center justify-center shrink-0 ${iconBoxClass}`}
                      >
                        <span className="material-symbols-outlined text-[20px]">
                          {iconName}
                        </span>
                      </div>
                      <div className="min-w-0 flex-1">
                        <h2 className="font-body font-semibold text-sm text-on-surface break-words line-clamp-2 lg:truncate">
                          {file.name}
                        </h2>
                        <div className="flex flex-wrap items-center gap-1.5 mt-1 lg:hidden">
                          <span className="inline-flex items-center px-2 py-0.5 rounded bg-surface-container-high font-label text-[11px] font-medium text-on-surface-variant">
                            {mimeLabel}
                          </span>
                          <span className="inline-flex items-center px-2 py-0.5 rounded bg-primary-fixed/50 font-label text-[11px] font-medium text-primary">
                            Google Drive
                          </span>
                        </div>
                      </div>
                    </div>

                    <div className="grid grid-cols-2 gap-3 py-2 border-y border-outline-variant/15 lg:hidden">
                      <div>
                        <span className="block font-label text-[11px] text-on-surface-variant">
                          File Size
                        </span>
                        <span className="font-body text-sm font-medium text-on-surface tabular-nums">
                          {formatDriveFileSize(file.size)}
                        </span>
                      </div>
                      <div>
                        <span className="block font-label text-[11px] text-on-surface-variant">
                          Modified
                        </span>
                        <span className="font-body text-sm font-medium text-on-surface tabular-nums">
                          {modified}
                        </span>
                      </div>
                    </div>

                    <div className="lg:col-span-2 hidden lg:flex items-center">
                      <span className="font-label text-xs font-medium text-on-surface-variant">
                        {mimeLabel}
                      </span>
                    </div>

                    <div className="lg:col-span-2 hidden lg:flex flex-col">
                      <span className="font-body text-sm font-medium text-on-surface tabular-nums">
                        {formatDriveFileSize(file.size)}
                      </span>
                      <span className="font-label text-[11px] text-on-surface-variant">
                        Google Drive
                      </span>
                    </div>

                    <div className="lg:col-span-2 hidden lg:flex flex-col">
                      <span className="font-label text-xs text-on-surface-variant tabular-nums">
                        {modified}
                      </span>
                    </div>

                    <div className="lg:col-span-2 flex items-center justify-between lg:justify-end gap-1.5">
                      <button
                        type="button"
                        onClick={() => onImportDriveFile(file)}
                        className="flex-1 lg:flex-none min-h-[38px] lg:min-h-[32px] px-2.5 py-1.5 rounded-lg bg-surface-container-high text-primary font-label text-xs font-semibold hover:bg-primary-fixed transition-colors cursor-pointer whitespace-nowrap"
                      >
                        {isSlide ? 'Load Template' : 'Open'}
                      </button>
                      <button
                        type="button"
                        onClick={() => onDownloadDriveFile(file)}
                        title="Download from Google Drive"
                        aria-label={`Download ${file.name}`}
                        className="w-9 h-9 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-high hover:text-primary transition-colors cursor-pointer shrink-0"
                      >
                        <span className="material-symbols-outlined text-[18px]">
                          download
                        </span>
                      </button>
                      <button
                        type="button"
                        onClick={() => onRequestDeleteDriveFile(file)}
                        title="Delete from Google Drive"
                        aria-label={`Delete ${file.name} from Google Drive`}
                        className="w-9 h-9 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-error-container hover:text-on-error-container transition-colors cursor-pointer shrink-0"
                      >
                        <span className="material-symbols-outlined text-[18px]">
                          delete
                        </span>
                      </button>
                    </div>
                  </article>
                );
              })}
            </div>
          )
        ) : filteredLocalEntries.length === 0 ? (
          <div className="py-14 px-4 text-center space-y-3">
            <span className="material-symbols-outlined text-4xl text-outline">
              folder_off
            </span>
            <p className="font-headline text-lg font-semibold text-on-surface">
              No matching archival projects
            </p>
            <p className="font-body text-sm text-on-surface-variant">
              Adjust your search, file type, or date filter to view stored
              projects.
            </p>
            {hasActiveFilters && (
              <button
                type="button"
                onClick={() => {
                  setActiveFilter('All');
                  setFileTypeFilter('All');
                  setDateFilter('all');
                  setCustomFromDate('');
                  setCustomToDate('');
                  setSearchQuery('');
                }}
                className="mt-2 min-h-[40px] px-5 py-2 rounded-lg bg-surface-container-high text-primary font-label text-xs font-semibold hover:bg-primary-fixed transition-colors cursor-pointer"
              >
                Reset All Filters
              </button>
            )}
          </div>
        ) : (
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-1 gap-3">
            {filteredLocalEntries.map((entry) => {
              const fType = inferEntryFileType(entry);
              const iconName =
                entry.type === 'PPTX'
                  ? 'slideshow'
                  : entry.type === 'Compilation'
                    ? 'library_books'
                    : 'picture_as_pdf';
              const iconBoxClass =
                entry.type === 'PPTX'
                  ? 'bg-tertiary-fixed/70 text-on-tertiary-fixed-variant'
                  : entry.type === 'Compilation'
                    ? 'bg-secondary-container text-on-secondary-fixed-variant'
                    : 'bg-primary-fixed/60 text-primary';
              const typeBadgeClass =
                entry.type === 'PPTX'
                  ? 'bg-tertiary-fixed/60 text-on-tertiary-fixed'
                  : entry.type === 'Compilation'
                    ? 'bg-secondary-container text-on-secondary-fixed'
                    : 'bg-primary-fixed/70 text-on-primary-fixed';

              const versionCount = entry.versions?.length ?? 1;
              const currentVer = entry.currentVersion ?? versionCount;
              const isRenaming = renamingId === entry.id;
              const sizeText =
                entry.sizeBytes !== undefined && entry.sizeBytes > 0
                  ? formatExactBytes(entry.sizeBytes)
                  : '—';
              const sourceLabel =
                entry.sourceFileNames && entry.sourceFileNames.length > 1
                  ? `${entry.sourceFileNames[0]} +${entry.sourceFileNames.length - 1} more`
                  : entry.sourceFileName || entry.name;

              const actualCountDetail =
                entry.type === 'PPTX'
                  ? `${entry.slideCount ?? 0} slide${entry.slideCount === 1 ? '' : 's'}${entry.questionCount ? ` · ${entry.questionCount} Qs` : ''}`
                  : `${entry.questionCount ?? 0} question${entry.questionCount === 1 ? '' : 's'}`;

              return (
                <article
                  key={entry.id}
                  className="bg-surface-container-lowest rounded-xl p-4 sm:p-5 flex flex-col justify-between gap-3 lg:grid lg:grid-cols-12 lg:gap-3 lg:items-center lg:px-4 lg:py-3.5 transition-all duration-200 hover:bg-surface-bright border border-outline-variant/15 lg:border-outline-variant/10 min-w-0"
                >
                  {/* Name & Source Filename */}
                  <div className="lg:col-span-4 flex items-start gap-3 min-w-0">
                    <div
                      className={`w-10 h-10 rounded-lg flex items-center justify-center shrink-0 ${iconBoxClass}`}
                    >
                      <span className="material-symbols-outlined text-[20px]">
                        {iconName}
                      </span>
                    </div>
                    <div className="min-w-0 flex-1">
                      {isRenaming ? (
                        <div className="flex items-center gap-1.5">
                          <input
                            type="text"
                            value={renameDraft}
                            onChange={(e) => setRenameDraft(e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') commitRename(entry.id);
                              if (e.key === 'Escape') setRenamingId(null);
                            }}
                            autoFocus
                            aria-label="Rename project"
                            className="flex-1 min-w-0 min-h-[34px] rounded-md bg-surface-container-low border border-primary px-2 py-1 text-xs font-body text-on-surface focus:outline-none"
                          />
                          <button
                            type="button"
                            onClick={() => commitRename(entry.id)}
                            className="px-2 py-1 rounded bg-primary text-on-primary font-label text-[11px] font-semibold cursor-pointer"
                          >
                            Save
                          </button>
                          <button
                            type="button"
                            onClick={() => setRenamingId(null)}
                            className="px-2 py-1 rounded bg-surface-container-high text-on-surface-variant font-label text-[11px] cursor-pointer"
                          >
                            Cancel
                          </button>
                        </div>
                      ) : (
                        <h2 className="font-body font-semibold text-sm text-on-surface break-words line-clamp-2 lg:truncate">
                          {entry.name}
                        </h2>
                      )}
                      <p className="font-label text-[11px] text-on-surface-variant truncate mt-0.5">
                        Source: {sourceLabel}
                      </p>
                      <div className="flex flex-wrap items-center gap-1.5 mt-1.5 lg:hidden">
                        <span
                          className={`inline-flex items-center px-2 py-0.5 rounded font-label text-[11px] font-medium ${typeBadgeClass}`}
                        >
                          {entry.type}
                        </span>
                        <span className="inline-flex items-center px-2 py-0.5 rounded bg-surface-container-high font-label text-[11px] font-medium text-on-surface-variant">
                          {fType}
                        </span>
                        <button
                          type="button"
                          onClick={() => setVersionModalEntryId(entry.id)}
                          className="inline-flex items-center gap-0.5 px-2 py-0.5 rounded bg-primary-fixed/40 text-primary font-label text-[11px] font-semibold cursor-pointer"
                        >
                          v{currentVer} ({versionCount})
                        </button>
                      </div>
                    </div>
                  </div>

                  {/* Mobile/Tablet Metadata Strip */}
                  <div className="grid grid-cols-2 gap-3 py-2.5 border-y border-outline-variant/15 lg:hidden">
                    <div className="min-w-0">
                      <span className="block font-label text-[11px] text-on-surface-variant">
                        Actual Counts &amp; Size
                      </span>
                      <span className="block font-body text-xs font-semibold text-on-surface tabular-nums">
                        {entry.questionCount !== undefined ||
                        entry.slideCount !== undefined
                          ? actualCountDetail
                          : entry.countLabel}
                      </span>
                      <span className="block font-label text-[11px] text-on-surface-variant tabular-nums">
                        {sizeText} · {entry.subMeta}
                      </span>
                    </div>
                    <div className="min-w-0">
                      <span className="block font-label text-[11px] text-on-surface-variant">
                        Updated
                      </span>
                      <span className="block font-body text-xs font-medium text-on-surface tabular-nums">
                        {entry.timestamp}
                      </span>
                    </div>
                  </div>

                  {/* Desktop Category & File Type */}
                  <div className="lg:col-span-2 hidden lg:flex flex-wrap items-center gap-1.5">
                    <span
                      className={`inline-flex items-center px-2.5 py-0.5 rounded-md font-label text-xs font-medium ${typeBadgeClass}`}
                    >
                      {entry.type}
                    </span>
                    <span className="inline-flex items-center px-2 py-0.5 rounded-md bg-surface-container-high font-label text-[11px] font-semibold text-on-surface-variant">
                      {fType}
                    </span>
                  </div>

                  {/* Desktop Actual Counts & Exact Byte Size */}
                  <div className="lg:col-span-2 hidden lg:flex flex-col min-w-0">
                    <span className="font-body text-sm font-medium text-on-surface tabular-nums truncate">
                      {entry.questionCount !== undefined ||
                      entry.slideCount !== undefined
                        ? actualCountDetail
                        : entry.countLabel}
                    </span>
                    <span className="font-label text-xs text-on-surface-variant tabular-nums truncate mt-0.5">
                      {sizeText} · {entry.subMeta}
                    </span>
                  </div>

                  {/* Desktop Timestamp & Version Badge */}
                  <div className="lg:col-span-2 hidden lg:flex flex-col gap-1 min-w-0">
                    <span className="font-label text-xs text-on-surface-variant tabular-nums truncate">
                      {entry.timestamp}
                    </span>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => setVersionModalEntryId(entry.id)}
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-primary-fixed/40 hover:bg-primary-fixed/70 text-primary font-label text-[11px] font-semibold cursor-pointer"
                      >
                        <span className="material-symbols-outlined text-[13px]">
                          history
                        </span>
                        <span>
                          v{currentVer} ({versionCount})
                        </span>
                      </button>
                      <span
                        className={`inline-flex items-center px-1.5 py-0.5 rounded font-label text-[10px] font-semibold ${
                          entry.status === 'Needs Review'
                            ? 'bg-tertiary-fixed text-on-tertiary-fixed'
                            : 'bg-secondary-container text-on-secondary-fixed'
                        }`}
                      >
                        {entry.status}
                      </span>
                    </div>
                  </div>

                  {/* Actions Row */}
                  <div className="lg:col-span-2 flex flex-wrap items-center justify-between lg:justify-end gap-1">
                    <button
                      type="button"
                      onClick={() => onReopenEntry(entry)}
                      title={getReopenLabel(entry.type)}
                      className="flex-1 lg:flex-none min-h-[36px] lg:min-h-[30px] px-2.5 py-1 rounded-lg bg-surface-container-high text-primary font-label text-xs font-semibold hover:bg-primary-fixed transition-colors cursor-pointer whitespace-nowrap"
                    >
                      Re-open
                    </button>
                    <button
                      type="button"
                      onClick={() => onDownloadEntry(entry)}
                      title="Download output"
                      aria-label={`Download ${entry.name}`}
                      className="w-8 h-8 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-high hover:text-primary transition-colors cursor-pointer shrink-0"
                    >
                      <span className="material-symbols-outlined text-[17px]">
                        download
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => startRename(entry)}
                      title="Rename project"
                      aria-label={`Rename ${entry.name}`}
                      className="w-8 h-8 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-high hover:text-primary transition-colors cursor-pointer shrink-0"
                    >
                      <span className="material-symbols-outlined text-[17px]">
                        edit
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => onDuplicateEntry(entry)}
                      title="Duplicate project"
                      aria-label={`Duplicate ${entry.name}`}
                      className="w-8 h-8 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-high hover:text-primary transition-colors cursor-pointer shrink-0"
                    >
                      <span className="material-symbols-outlined text-[17px]">
                        content_copy
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setVersionModalEntryId(entry.id)}
                      title="Version history"
                      aria-label={`Version history for ${entry.name}`}
                      className="w-8 h-8 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-high hover:text-primary transition-colors cursor-pointer shrink-0"
                    >
                      <span className="material-symbols-outlined text-[17px]">
                        history
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => onRequestDeleteEntry(entry)}
                      title="Delete permanently"
                      aria-label={`Delete ${entry.name}`}
                      className="w-8 h-8 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-error-container hover:text-on-error-container transition-colors cursor-pointer shrink-0"
                    >
                      <span className="material-symbols-outlined text-[17px]">
                        delete
                      </span>
                    </button>
                  </div>
                </article>
              );
            })}
          </div>
        )}
      </section>

      {/* Version History & Restoration Modal */}
      {activeVersionEntry && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label={`Version History for ${activeVersionEntry.name}`}
          className="fixed inset-0 z-50 bg-black/65 backdrop-blur-xs flex items-center justify-center p-3 sm:p-6"
        >
          <div className="bg-surface-container-low border border-outline-variant/30 rounded-2xl w-full max-w-2xl max-h-[85vh] flex flex-col overflow-hidden shadow-2xl">
            <div className="p-4 sm:p-5 border-b border-outline-variant/20 flex items-center justify-between gap-3">
              <div className="min-w-0">
                <p className="font-label text-xs uppercase tracking-wider text-primary font-semibold">
                  Version History · {activeVersionEntry.type}
                </p>
                <h2 className="font-headline text-lg font-bold text-on-surface truncate">
                  {activeVersionEntry.name}
                </h2>
              </div>
              <button
                type="button"
                onClick={() => setVersionModalEntryId(null)}
                aria-label="Close version history"
                className="w-9 h-9 rounded-lg flex items-center justify-center text-on-surface-variant hover:bg-surface-container-high cursor-pointer shrink-0"
              >
                <span className="material-symbols-outlined">close</span>
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-4 sm:p-5 space-y-3">
              {(activeVersionEntry.versions ?? []).length === 0 ? (
                <p className="text-sm font-body text-on-surface-variant text-center py-8">
                  No version snapshots recorded yet for this project.
                </p>
              ) : (
                [...(activeVersionEntry.versions ?? [])]
                  .sort((a, b) => b.versionNumber - a.versionNumber)
                  .map((ver) => {
                    const isCurrent =
                      ver.versionNumber ===
                      (activeVersionEntry.currentVersion ??
                        activeVersionEntry.versions?.length);
                    return (
                      <div
                        key={ver.id}
                        className={`p-3.5 rounded-xl border space-y-2 ${
                          isCurrent
                            ? 'bg-surface-container-lowest border-primary/40'
                            : 'bg-surface-container-lowest/70 border-outline-variant/20'
                        }`}
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <div className="flex items-center gap-2 min-w-0">
                            <span className="px-2 py-0.5 rounded bg-primary-fixed/60 text-on-primary-fixed font-label text-xs font-bold tabular-nums">
                              v{ver.versionNumber}
                            </span>
                            <span className="font-body text-sm font-semibold text-on-surface truncate">
                              {ver.name}
                            </span>
                            {isCurrent && (
                              <span className="px-2 py-0.5 rounded bg-secondary-container text-on-secondary-fixed font-label text-[10px] font-semibold">
                                Current
                              </span>
                            )}
                          </div>
                          <span className="font-label text-xs text-on-surface-variant tabular-nums">
                            {ver.timestamp}
                          </span>
                        </div>

                        <p className="font-body text-xs text-on-surface-variant">
                          {ver.note}
                        </p>

                        <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                          <span className="font-label text-[11px] text-on-surface-variant tabular-nums">
                            {ver.fileType} · {formatExactBytes(ver.sizeBytes)}
                            {ver.questionCount !== undefined
                              ? ` · ${ver.questionCount} Qs`
                              : ''}
                            {ver.slideCount !== undefined
                              ? ` · ${ver.slideCount} slides`
                              : ''}
                          </span>

                          <div className="flex items-center gap-2">
                            <button
                              type="button"
                              onClick={() =>
                                onDownloadEntry(activeVersionEntry, ver)
                              }
                              className="min-h-[32px] px-2.5 py-1 rounded-lg bg-surface-container-high text-on-surface font-label text-xs font-medium hover:text-primary cursor-pointer"
                            >
                              Download
                            </button>
                            {!isCurrent && (
                              <button
                                type="button"
                                onClick={() => {
                                  onRestoreVersion(activeVersionEntry.id, ver);
                                  setVersionModalEntryId(null);
                                }}
                                className="min-h-[32px] px-3 py-1 rounded-lg bg-primary text-on-primary font-label text-xs font-semibold hover:opacity-90 cursor-pointer"
                              >
                                Restore v{ver.versionNumber}
                              </button>
                            )}
                          </div>
                        </div>
                      </div>
                    );
                  })
              )}
            </div>
          </div>
        </div>
      )}
    </main>
  );
}

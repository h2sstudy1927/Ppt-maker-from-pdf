import { useCallback, useEffect, useMemo, useState } from 'react';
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
import type { HistoryEntry } from '../types';
import { GoogleSignInButton } from './GoogleSignInButton';

interface HistoryViewProps {
  entries: HistoryEntry[];
  questionSetsCount: number;
  totalStoredQuestions: number;
  accessToken: string | null;
  driveUser: User | null;
  isSigningIn: boolean;
  driveRefreshTick: number;
  onDriveSignIn: () => void;
  onDriveLogout: () => void;
  onDriveAuthExpired: () => void;
  onReopenEntry: (entry: HistoryEntry) => void;
  onDownloadEntry: (entry: HistoryEntry) => void;
  onDeleteEntry: (id: string, name: string) => void;
  onImportDriveFile: (file: DriveFileItem) => void;
  onDownloadDriveFile: (file: DriveFileItem) => void;
  onRequestDeleteDriveFile: (file: DriveFileItem) => void;
}

type FilterType = 'All' | 'Extraction' | 'PPTX' | 'Compilation';
type LedgerSource = 'local' | 'drive';

function formatBytesReadable(bytes: number): string {
  if (bytes >= 1024 * 1024) {
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }
  return `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

export function HistoryView({
  entries,
  questionSetsCount,
  totalStoredQuestions,
  accessToken,
  driveUser,
  isSigningIn,
  driveRefreshTick,
  onDriveSignIn,
  onDriveLogout,
  onDriveAuthExpired,
  onReopenEntry,
  onDownloadEntry,
  onDeleteEntry,
  onImportDriveFile,
  onDownloadDriveFile,
  onRequestDeleteDriveFile,
}: HistoryViewProps) {
  const [source, setSource] = useState<LedgerSource>('local');
  const [activeFilter, setActiveFilter] = useState<FilterType>('All');
  const [searchQuery, setSearchQuery] = useState('');

  const [driveFiles, setDriveFiles] = useState<DriveFileItem[]>([]);
  const [driveQuota, setDriveQuota] = useState<DriveStorageQuota | null>(null);
  const [loadingDrive, setLoadingDrive] = useState(false);
  const [driveError, setDriveError] = useState<string | null>(null);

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

  const filteredLocalEntries = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return entries.filter((entry) => {
      const matchesFilter =
        activeFilter === 'All' || entry.type === activeFilter;
      const matchesSearch =
        !q ||
        entry.name.toLowerCase().includes(q) ||
        entry.subMeta.toLowerCase().includes(q) ||
        entry.type.toLowerCase().includes(q);
      return matchesFilter && matchesSearch;
    });
  }, [entries, activeFilter, searchQuery]);

  const filteredDriveFiles = useMemo(() => {
    if (activeFilter === 'All') return driveFiles;
    return driveFiles.filter((file) => {
      const lbl = formatDriveMimeLabel(file.mimeType);
      if (activeFilter === 'PPTX') {
        return lbl === 'PPTX' || lbl === 'Google Slides';
      }
      if (activeFilter === 'Extraction') {
        return lbl === 'PDF' || lbl === 'TXT';
      }
      if (activeFilter === 'Compilation') {
        return lbl === 'DOCX' || lbl === 'Google Doc';
      }
      return true;
    });
  }, [driveFiles, activeFilter]);

  const localCacheBytes = useMemo(() => {
    try {
      let total = 0;
      for (const key of [
        'alexandria_question_sets_v1',
        'alexandria_history_v1',
        'alexandria_theme_v1',
      ]) {
        const val = localStorage.getItem(key);
        if (val) total += new Blob([val]).size;
      }
      return total;
    } catch {
      return 0;
    }
  }, [entries, questionSetsCount, totalStoredQuestions]);

  const showDriveQuota =
    source === 'drive' && driveQuota && driveQuota.limitBytes > 0;
  const usedGB = showDriveQuota ? driveQuota.usageBytes / 1024 ** 3 : 0;
  const maxGB = showDriveQuota ? driveQuota.limitBytes / 1024 ** 3 : 0;
  const pct = Math.min(100, maxGB > 0 ? (usedGB / maxGB) * 100 : 0);
  const availGB = Math.max(0, maxGB - usedGB);

  const filterButtons: { key: FilterType; label: string }[] = [
    { key: 'All', label: 'All' },
    { key: 'Extraction', label: 'Extractions' },
    { key: 'PPTX', label: 'PPTX Decks' },
    { key: 'Compilation', label: 'Compiled Docs' },
  ];

  return (
    <main className="flex-1 w-full max-w-7xl mx-auto px-4 sm:px-6 md:px-8 py-6 sm:py-10">
      {/* Editorial Header & Storage Summary */}
      <section className="grid grid-cols-1 lg:grid-cols-12 gap-6 lg:gap-8 items-end mb-7 sm:mb-10">
        <div className="lg:col-span-8 min-w-0">
          <p className="font-label text-xs font-semibold tracking-wider text-tertiary uppercase mb-2">
            Archival Ledger
          </p>
          <h1 className="font-headline text-2xl sm:text-4xl font-bold text-on-surface tracking-tight leading-tight">
            Document &amp; Deck History
          </h1>
          <p className="font-body text-on-surface-variant text-sm sm:text-base mt-2 max-w-2xl leading-relaxed">
            Review past extractions, PowerPoint deck insertions, compiled
            question banks, and synced Google Drive files. Re-open any document
            in the studio or export archival copies.
          </p>

          {/* Source Switcher */}
          <div className="mt-5 flex flex-wrap items-center gap-3">
            <div className="inline-flex items-center p-1 rounded-lg bg-surface-container-low border border-outline-variant/20">
              <button
                type="button"
                onClick={() => setSource('local')}
                className={`min-h-[40px] px-3.5 py-1.5 rounded-md font-label text-xs font-semibold transition-all cursor-pointer whitespace-nowrap ${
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
                className={`min-h-[40px] inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-md font-label text-xs font-semibold transition-all cursor-pointer whitespace-nowrap ${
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

            {accessToken && driveUser ? (
              <div className="flex flex-wrap items-center gap-2 font-label text-xs text-on-surface-variant min-w-0">
                <span className="truncate max-w-[220px]">
                  Connected as {driveUser.email}
                </span>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={onDriveLogout}
                  className="text-primary hover:underline font-semibold cursor-pointer whitespace-nowrap min-h-[36px] inline-flex items-center"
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

        {/* Storage / Archive Summary Card */}
        <div className="lg:col-span-4 bg-surface-container-low rounded-xl p-4 sm:p-5 border border-outline-variant/15 min-w-0">
          {showDriveQuota ? (
            <>
              <div className="flex items-center justify-between mb-2 gap-2">
                <div className="flex items-center gap-2 min-w-0">
                  <span className="material-symbols-outlined text-[18px] text-primary shrink-0">
                    add_to_drive
                  </span>
                  <span className="font-label text-xs font-semibold text-on-surface truncate">
                    Google Drive Storage
                  </span>
                </div>
                <span className="font-label text-xs text-on-surface-variant tabular-nums shrink-0">
                  {usedGB.toFixed(2)} GB / {maxGB.toFixed(2)} GB
                </span>
              </div>
              <div className="w-full h-2 bg-surface-container-highest rounded-full overflow-hidden mb-2.5">
                <div
                  className="h-full bg-gradient-to-r from-primary to-primary-container rounded-full transition-all duration-300"
                  style={{ width: `${pct.toFixed(1)}%` }}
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
              <div className="flex items-center justify-between mb-3 gap-2">
                <div className="flex items-center gap-2 min-w-0">
                  <span className="material-symbols-outlined text-[18px] text-primary shrink-0">
                    inventory_2
                  </span>
                  <span className="font-label text-xs font-semibold text-on-surface truncate">
                    Studio Archive Overview
                  </span>
                </div>
                <span className="font-label text-xs text-on-surface-variant tabular-nums shrink-0">
                  {formatBytesReadable(localCacheBytes)} cached
                </span>
              </div>
              <div className="grid grid-cols-3 gap-2 text-center">
                <div className="bg-surface-container-lowest rounded-lg py-2 px-1.5 sm:px-2 border border-outline-variant/10">
                  <p className="font-headline text-base font-bold text-on-surface tabular-nums">
                    {entries.length}
                  </p>
                  <p className="font-label text-[11px] text-on-surface-variant">
                    Archive Jobs
                  </p>
                </div>
                <div className="bg-surface-container-lowest rounded-lg py-2 px-1.5 sm:px-2 border border-outline-variant/10">
                  <p className="font-headline text-base font-bold text-on-surface tabular-nums">
                    {questionSetsCount}
                  </p>
                  <p className="font-label text-[11px] text-on-surface-variant">
                    Saved Sets
                  </p>
                </div>
                <div className="bg-surface-container-lowest rounded-lg py-2 px-1.5 sm:px-2 border border-outline-variant/10">
                  <p className="font-headline text-base font-bold text-primary tabular-nums">
                    {totalStoredQuestions}
                  </p>
                  <p className="font-label text-[11px] text-on-surface-variant">
                    Questions
                  </p>
                </div>
              </div>
            </>
          )}
        </div>
      </section>

      {/* Search & Filter Controls */}
      <section className="flex flex-col md:flex-row md:items-center justify-between gap-3.5 sm:gap-4 mb-6 sm:mb-8">
        <div
          aria-label="Filter archive by type"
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
                className={`min-h-[40px] px-3.5 sm:px-4 py-2 rounded-lg font-label text-xs transition-all duration-200 cursor-pointer whitespace-nowrap ${
                  active
                    ? 'bg-primary text-on-primary font-semibold shadow-sm'
                    : 'bg-surface-container-low text-on-surface-variant font-medium hover:bg-surface-container-high hover:text-on-surface'
                }`}
              >
                {btn.label}
              </button>
            );
          })}
        </div>

        {/* Search Bar */}
        <div className="flex items-center gap-2 w-full md:w-auto">
          <div className="relative flex-1 md:w-80">
            <span className="material-symbols-outlined text-[18px] text-outline absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none">
              search
            </span>
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder={
                source === 'drive'
                  ? 'Search files in Google Drive...'
                  : 'Search documents, decks...'
              }
              className="w-full min-h-[44px] pl-10 pr-4 py-2.5 bg-surface-container-lowest rounded-xl text-sm font-body text-on-surface placeholder:text-outline ring-1 ring-outline-variant/20 focus:ring-2 focus:ring-primary focus:outline-none transition-all"
            />
          </div>
          {source === 'drive' && accessToken && (
            <button
              type="button"
              onClick={() => void fetchDriveData(accessToken, searchQuery)}
              title="Refresh Google Drive files"
              aria-label="Refresh Google Drive files"
              className="w-11 h-11 rounded-xl bg-surface-container-lowest ring-1 ring-outline-variant/20 text-on-surface-variant hover:text-primary transition-colors cursor-pointer shrink-0 flex items-center justify-center"
            >
              <span className="material-symbols-outlined text-[18px]">
                refresh
              </span>
            </button>
          )}
        </div>
      </section>

      {/* Ledger Body: Responsive Cards on Mobile & Tablet, 12-Col Ledger on Desktop */}
      <section className="bg-surface-container-low rounded-xl p-3 sm:p-4 border border-outline-variant/15">
        {/* Column Headers (Desktop only) */}
        <div className="hidden lg:grid lg:grid-cols-12 gap-4 px-5 py-3 font-label text-xs font-semibold text-on-surface-variant tracking-wide">
          <div className="col-span-4">Document / Deck Name</div>
          <div className="col-span-2">Type</div>
          <div className="col-span-2">
            {source === 'drive' ? 'Size' : 'Count'}
          </div>
          <div className="col-span-2">
            {source === 'drive' ? 'Last Modified' : 'Timestamp'}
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
                  Drive, and manage your saved Alexandria decks.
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
                    className="bg-surface-container-lowest rounded-xl p-4 sm:p-5 flex flex-col justify-between gap-3.5 lg:grid lg:grid-cols-12 lg:gap-4 lg:items-center lg:px-5 lg:py-4 transition-all duration-200 hover:bg-surface-bright border border-outline-variant/15 lg:border-outline-variant/10 min-w-0"
                  >
                    {/* Card Header / Name */}
                    <div className="lg:col-span-4 flex items-start lg:items-center gap-3.5 min-w-0">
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
                        <div className="flex flex-wrap items-center gap-1.5 mt-1.5 lg:hidden">
                          <span className="inline-flex items-center px-2 py-0.5 rounded bg-surface-container-high font-label text-[11px] font-medium text-on-surface-variant">
                            {mimeLabel}
                          </span>
                          <span className="inline-flex items-center px-2 py-0.5 rounded bg-primary-fixed/50 font-label text-[11px] font-medium text-primary">
                            Google Drive
                          </span>
                        </div>
                      </div>
                    </div>

                    {/* Mobile/Tablet Metadata Strip */}
                    <div className="grid grid-cols-2 gap-3 py-2.5 border-y border-outline-variant/15 lg:hidden">
                      <div className="min-w-0">
                        <span className="block font-label text-[11px] text-on-surface-variant">
                          File Size
                        </span>
                        <span className="font-body text-sm font-medium text-on-surface tabular-nums">
                          {formatDriveFileSize(file.size)}
                        </span>
                      </div>
                      <div className="min-w-0">
                        <span className="block font-label text-[11px] text-on-surface-variant">
                          Last Modified
                        </span>
                        <span className="font-body text-sm font-medium text-on-surface tabular-nums">
                          {modified}
                        </span>
                      </div>
                    </div>

                    {/* Desktop Columns */}
                    <div className="lg:col-span-2 hidden lg:flex items-center">
                      <span className="font-label text-xs font-medium text-on-surface-variant">
                        {mimeLabel}
                      </span>
                    </div>

                    <div className="lg:col-span-2 hidden lg:flex flex-col">
                      <span className="font-body text-sm font-medium text-on-surface tabular-nums">
                        {formatDriveFileSize(file.size)}
                      </span>
                      <span className="font-label text-xs text-on-surface-variant">
                        Google Drive
                      </span>
                    </div>

                    <div className="lg:col-span-2 hidden lg:flex flex-col">
                      <span className="font-label text-xs text-on-surface-variant tabular-nums">
                        {modified}
                      </span>
                    </div>

                    {/* Card Footer / Desktop Actions */}
                    <div className="lg:col-span-2 flex items-center justify-between lg:justify-end gap-2">
                      <button
                        type="button"
                        onClick={() => onImportDriveFile(file)}
                        className="flex-1 lg:flex-none min-h-[42px] lg:min-h-[34px] px-3 py-2 lg:py-1.5 rounded-lg bg-surface-container-high text-primary font-label text-xs font-semibold hover:bg-primary-fixed transition-colors cursor-pointer whitespace-nowrap"
                      >
                        {isSlide ? 'Load Template' : 'Open in Studio'}
                      </button>
                      <button
                        type="button"
                        onClick={() => onDownloadDriveFile(file)}
                        title="Download from Google Drive"
                        aria-label={`Download ${file.name}`}
                        className="w-10 h-10 lg:w-9 lg:h-9 rounded-lg flex items-center justify-center text-on-surface-variant bg-surface-container-low lg:bg-transparent hover:bg-surface-container-high hover:text-primary transition-colors cursor-pointer shrink-0"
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
                        className="w-10 h-10 lg:w-9 lg:h-9 rounded-lg flex items-center justify-center text-on-surface-variant bg-surface-container-low lg:bg-transparent hover:bg-error-container hover:text-on-error-container transition-colors cursor-pointer shrink-0"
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
              No matching archival entries
            </p>
            <p className="font-body text-sm text-on-surface-variant">
              Try adjusting your search query or selecting a different filter.
            </p>
            {(activeFilter !== 'All' || searchQuery.trim() !== '') && (
              <button
                type="button"
                onClick={() => {
                  setActiveFilter('All');
                  setSearchQuery('');
                }}
                className="mt-2 min-h-[42px] px-5 py-2 rounded-lg bg-surface-container-high text-primary font-label text-xs font-semibold hover:bg-primary-fixed transition-colors cursor-pointer"
              >
                Reset Filters
              </button>
            )}
          </div>
        ) : (
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-1 gap-3">
            {filteredLocalEntries.map((entry) => {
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

              return (
                <article
                  key={entry.id}
                  className="bg-surface-container-lowest rounded-xl p-4 sm:p-5 flex flex-col justify-between gap-3.5 lg:grid lg:grid-cols-12 lg:gap-4 lg:items-center lg:px-5 lg:py-4 transition-all duration-200 hover:bg-surface-bright border border-outline-variant/15 lg:border-outline-variant/10 min-w-0"
                >
                  {/* Card Header / Name & Icon */}
                  <div className="lg:col-span-4 flex items-start lg:items-center gap-3.5 min-w-0">
                    <div
                      className={`w-10 h-10 rounded-lg flex items-center justify-center shrink-0 ${iconBoxClass}`}
                    >
                      <span className="material-symbols-outlined text-[20px]">
                        {iconName}
                      </span>
                    </div>
                    <div className="min-w-0 flex-1">
                      <h2 className="font-body font-semibold text-sm text-on-surface break-words line-clamp-2 lg:truncate">
                        {entry.name}
                      </h2>
                      <div className="flex flex-wrap items-center gap-1.5 mt-1.5 lg:hidden">
                        <span
                          className={`inline-flex items-center px-2 py-0.5 rounded font-label text-[11px] font-medium ${typeBadgeClass}`}
                        >
                          {entry.type}
                        </span>
                        <span
                          className={`inline-flex items-center px-2 py-0.5 rounded font-label text-[11px] font-medium ${
                            entry.status === 'Needs Review'
                              ? 'bg-tertiary-fixed text-on-tertiary-fixed'
                              : 'bg-secondary-container text-on-secondary-fixed'
                          }`}
                        >
                          {entry.status}
                        </span>
                      </div>
                    </div>
                  </div>

                  {/* Mobile & Tablet Structured Metadata Strip */}
                  <div className="grid grid-cols-2 gap-3 py-2.5 border-y border-outline-variant/15 lg:hidden">
                    <div className="min-w-0">
                      <span className="block font-label text-[11px] text-on-surface-variant">
                        Items &amp; Details
                      </span>
                      <span className="block font-body text-sm font-medium text-on-surface tabular-nums truncate">
                        {entry.countLabel}
                      </span>
                      {entry.hasWarning ? (
                        <span className="font-label text-[11px] text-tertiary flex items-center gap-1 mt-0.5">
                          <span className="material-symbols-outlined text-[13px] shrink-0">
                            warning
                          </span>
                          <span className="truncate">{entry.subMeta}</span>
                        </span>
                      ) : (
                        <span className="block font-label text-[11px] text-on-surface-variant mt-0.5 tabular-nums truncate">
                          {entry.subMeta}
                          {entry.sizeBytes && entry.sizeBytes > 0
                            ? ` · ${formatBytesReadable(entry.sizeBytes)}`
                            : ''}
                        </span>
                      )}
                    </div>
                    <div className="min-w-0">
                      <span className="block font-label text-[11px] text-on-surface-variant">
                        Recorded
                      </span>
                      <span className="block font-body text-sm font-medium text-on-surface tabular-nums">
                        {entry.timestamp}
                      </span>
                    </div>
                  </div>

                  {/* Desktop Type */}
                  <div className="lg:col-span-2 hidden lg:flex items-center gap-2">
                    <span
                      className={`inline-flex items-center px-2.5 py-1 rounded-lg font-label text-xs font-medium ${typeBadgeClass}`}
                    >
                      {entry.type}
                    </span>
                  </div>

                  {/* Desktop Count & Meta */}
                  <div className="lg:col-span-2 hidden lg:flex flex-col">
                    <span className="font-body text-sm font-medium text-on-surface tabular-nums">
                      {entry.countLabel}
                    </span>
                    {entry.hasWarning ? (
                      <span className="font-label text-xs text-tertiary flex items-center gap-1 mt-0.5">
                        <span className="material-symbols-outlined text-[14px]">
                          warning
                        </span>
                        <span>{entry.subMeta}</span>
                      </span>
                    ) : (
                      <span className="font-label text-xs text-on-surface-variant mt-0.5 tabular-nums">
                        {entry.subMeta}
                        {entry.sizeBytes && entry.sizeBytes > 0
                          ? ` · ${formatBytesReadable(entry.sizeBytes)}`
                          : ''}
                      </span>
                    )}
                  </div>

                  {/* Desktop Timestamp & Status */}
                  <div className="lg:col-span-2 hidden lg:flex flex-col gap-1">
                    <span className="font-label text-xs text-on-surface-variant tabular-nums">
                      {entry.timestamp}
                    </span>
                    <span
                      className={`inline-flex w-fit items-center px-2 py-0.5 rounded font-label text-[11px] font-semibold ${
                        entry.status === 'Needs Review'
                          ? 'bg-tertiary-fixed text-on-tertiary-fixed'
                          : 'bg-secondary-container text-on-secondary-fixed'
                      }`}
                    >
                      {entry.status}
                    </span>
                  </div>

                  {/* Card Footer / Desktop Actions */}
                  <div className="lg:col-span-2 flex items-center justify-between lg:justify-end gap-2">
                    <button
                      type="button"
                      onClick={() => onReopenEntry(entry)}
                      className="flex-1 lg:flex-none min-h-[42px] lg:min-h-[34px] px-3 py-2 lg:py-1.5 rounded-lg bg-surface-container-high text-primary font-label text-xs font-semibold hover:bg-primary-fixed transition-colors cursor-pointer whitespace-nowrap"
                    >
                      Re-open in Editor
                    </button>
                    <button
                      type="button"
                      onClick={() => onDownloadEntry(entry)}
                      title="Download"
                      aria-label={`Download ${entry.name}`}
                      className="w-10 h-10 lg:w-9 lg:h-9 rounded-lg flex items-center justify-center text-on-surface-variant bg-surface-container-low lg:bg-transparent hover:bg-surface-container-high hover:text-primary transition-colors cursor-pointer shrink-0"
                    >
                      <span className="material-symbols-outlined text-[18px]">
                        download
                      </span>
                    </button>
                    <button
                      type="button"
                      onClick={() => onDeleteEntry(entry.id, entry.name)}
                      title="Delete"
                      aria-label={`Delete ${entry.name}`}
                      className="w-10 h-10 lg:w-9 lg:h-9 rounded-lg flex items-center justify-center text-on-surface-variant bg-surface-container-low lg:bg-transparent hover:bg-error-container hover:text-on-error-container transition-colors cursor-pointer shrink-0"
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
        )}
      </section>
    </main>
  );
}

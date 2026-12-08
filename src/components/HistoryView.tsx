import { useMemo, useState } from 'react';
import type { HistoryEntry } from '../types';

interface HistoryViewProps {
  entries: HistoryEntry[];
  onReopenEntry: (entry: HistoryEntry) => void;
  onDownloadEntry: (entry: HistoryEntry) => void;
  onDeleteEntry: (id: string, name: string) => void;
}

type FilterType = 'All' | 'Extraction' | 'PPTX' | 'Compilation';

export function HistoryView({
  entries,
  onReopenEntry,
  onDownloadEntry,
  onDeleteEntry,
}: HistoryViewProps) {
  const [activeFilter, setActiveFilter] = useState<FilterType>('All');
  const [searchQuery, setSearchQuery] = useState('');

  const filteredEntries = useMemo(() => {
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

  const totalUsedGB = useMemo(() => {
    const mb = entries.reduce((sum, e) => sum + e.sizeMB, 0);
    return mb / 1024;
  }, [entries]);

  const maxGB = 5.0;
  const pct = Math.min(100, (totalUsedGB / maxGB) * 100);
  const availGB = Math.max(0, maxGB - totalUsedGB);

  const filterButtons: { key: FilterType; label: string }[] = [
    { key: 'All', label: 'All' },
    { key: 'Extraction', label: 'Extractions' },
    { key: 'PPTX', label: 'PPTX Decks' },
    { key: 'Compilation', label: 'Compiled Docs' },
  ];

  return (
    <main className="flex-1 w-full max-w-7xl mx-auto px-6 md:px-8 py-10">
      {/* Editorial Header & Storage Summary */}
      <section className="grid grid-cols-1 lg:grid-cols-12 gap-8 items-end mb-10">
        <div className="lg:col-span-8">
          <p className="font-label text-xs font-semibold tracking-wider text-tertiary uppercase mb-2">
            Archival Ledger
          </p>
          <h1 className="font-headline text-3xl sm:text-4xl font-bold text-on-surface tracking-tight leading-tight">
            Document &amp; Deck History
          </h1>
          <p className="font-body text-on-surface-variant text-sm sm:text-base mt-2 max-w-2xl leading-relaxed">
            Review past extractions, PowerPoint deck insertions, and compiled
            question banks. Re-open any workspace in the editor or export
            archival copies.
          </p>
        </div>

        {/* Storage Summary Card */}
        <div className="lg:col-span-4 bg-surface-container-low rounded-xl p-5 border border-outline-variant/15">
          <div className="flex items-center justify-between mb-2">
            <div className="flex items-center gap-2">
              <span className="material-symbols-outlined text-[18px] text-primary">
                cloud_done
              </span>
              <span className="font-label text-xs font-semibold text-on-surface">
                Archive Storage
              </span>
            </div>
            <span className="font-label text-xs text-on-surface-variant tabular-nums">
              {totalUsedGB.toFixed(2)} GB / 5.00 GB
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
              {entries.length} archived job{entries.length === 1 ? '' : 's'}
            </span>
            <span className="text-primary font-medium">
              {availGB.toFixed(2)} GB available
            </span>
          </div>
        </div>
      </section>

      {/* Search & Filter Controls */}
      <section className="flex flex-col md:flex-row md:items-center justify-between gap-4 mb-8">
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
                className={`px-4 py-2 rounded-lg font-label text-xs transition-all duration-200 cursor-pointer whitespace-nowrap ${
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
        <div className="relative w-full md:w-80">
          <span className="material-symbols-outlined text-[18px] text-outline absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none">
            search
          </span>
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Search documents, decks..."
            className="w-full pl-10 pr-4 py-2.5 bg-surface-container-lowest rounded-xl text-sm font-body text-on-surface placeholder:text-outline ring-1 ring-outline-variant/20 focus:ring-2 focus:ring-primary focus:outline-none transition-all"
          />
        </div>
      </section>

      {/* History Table / Card List */}
      <section className="bg-surface-container-low rounded-xl p-3 sm:p-4 border border-outline-variant/15">
        {/* Column Headers (Desktop) */}
        <div className="hidden lg:grid lg:grid-cols-12 gap-4 px-5 py-3 font-label text-xs font-semibold text-on-surface-variant tracking-wide">
          <div className="col-span-4">Document / Deck Name</div>
          <div className="col-span-2">Type</div>
          <div className="col-span-2">Count</div>
          <div className="col-span-2">Timestamp</div>
          <div className="col-span-2 text-right">Actions</div>
        </div>

        {filteredEntries.length === 0 ? (
          <div className="py-14 text-center space-y-3">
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
                className="mt-2 px-4 py-2 rounded-lg bg-surface-container-high text-primary font-label text-xs font-semibold hover:bg-primary-fixed transition-colors cursor-pointer"
              >
                Reset Filters
              </button>
            )}
          </div>
        ) : (
          <div className="space-y-2.5">
            {filteredEntries.map((entry) => {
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
                  className="bg-surface-container-lowest rounded-xl px-5 py-4 grid grid-cols-1 lg:grid-cols-12 gap-4 items-center transition-all duration-200 hover:bg-surface-bright border border-outline-variant/10"
                >
                  {/* Name & Icon */}
                  <div className="lg:col-span-4 flex items-start sm:items-center gap-3.5 min-w-0">
                    <div
                      className={`w-10 h-10 rounded-lg flex items-center justify-center shrink-0 ${iconBoxClass}`}
                    >
                      <span className="material-symbols-outlined text-[20px]">
                        {iconName}
                      </span>
                    </div>
                    <div className="min-w-0">
                      <h2 className="font-body font-semibold text-sm text-on-surface truncate">
                        {entry.name}
                      </h2>
                      <div className="flex items-center gap-2 mt-1 lg:hidden">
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

                  {/* Type */}
                  <div className="lg:col-span-2 hidden lg:flex items-center gap-2">
                    <span
                      className={`inline-flex items-center px-2.5 py-1 rounded-lg font-label text-xs font-medium ${typeBadgeClass}`}
                    >
                      {entry.type}
                    </span>
                  </div>

                  {/* Count & Meta */}
                  <div className="lg:col-span-2 flex flex-col">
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
                      <span className="font-label text-xs text-on-surface-variant mt-0.5">
                        {entry.subMeta}
                      </span>
                    )}
                  </div>

                  {/* Timestamp & Status */}
                  <div className="lg:col-span-2 flex flex-col gap-1">
                    <span className="font-label text-xs text-on-surface-variant tabular-nums">
                      {entry.timestamp}
                    </span>
                    <span
                      className={`hidden lg:inline-flex w-fit items-center px-2 py-0.5 rounded font-label text-[11px] font-semibold ${
                        entry.status === 'Needs Review'
                          ? 'bg-tertiary-fixed text-on-tertiary-fixed'
                          : 'bg-secondary-container text-on-secondary-fixed'
                      }`}
                    >
                      {entry.status}
                    </span>
                  </div>

                  {/* Actions */}
                  <div className="lg:col-span-2 flex items-center justify-start lg:justify-end gap-1.5">
                    <button
                      type="button"
                      onClick={() => onReopenEntry(entry)}
                      className="px-3 py-1.5 rounded-lg bg-surface-container-high text-primary font-label text-xs font-semibold hover:bg-primary-fixed transition-colors cursor-pointer whitespace-nowrap"
                    >
                      Re-open in Editor
                    </button>
                    <button
                      type="button"
                      onClick={() => onDownloadEntry(entry)}
                      title="Download"
                      aria-label={`Download ${entry.name}`}
                      className="p-2 rounded-lg text-on-surface-variant hover:bg-surface-container-high hover:text-primary transition-colors cursor-pointer"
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
                      className="p-2 rounded-lg text-on-surface-variant hover:bg-error-container hover:text-on-error-container transition-colors cursor-pointer"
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

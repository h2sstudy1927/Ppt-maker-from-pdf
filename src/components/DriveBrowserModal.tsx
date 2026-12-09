import { useCallback, useEffect, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  DriveAuthError,
  type DriveFileFilter,
  type DriveFileItem,
  formatDriveFileSize,
  formatDriveMimeLabel,
  listDriveFiles,
} from '../services/googleDrive';
import { GoogleSignInButton } from './GoogleSignInButton';

interface DriveBrowserModalProps {
  open: boolean;
  title: string;
  subtitle: string;
  filter: DriveFileFilter;
  accessToken: string | null;
  user: User | null;
  isSigningIn: boolean;
  onSignIn: () => Promise<string | null>;
  onAuthExpired: () => void;
  onSelectFile: (file: DriveFileItem, token: string) => Promise<void>;
  onClose: () => void;
}

export function DriveBrowserModal({
  open,
  title,
  subtitle,
  filter,
  accessToken,
  user,
  isSigningIn,
  onSignIn,
  onAuthExpired,
  onSelectFile,
  onClose,
}: DriveBrowserModalProps) {
  const [search, setSearch] = useState('');
  const [files, setFiles] = useState<DriveFileItem[]>([]);
  const [loading, setLoading] = useState(false);
  const [importingId, setImportingId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  const loadFiles = useCallback(
    async (token: string, query: string) => {
      setLoading(true);
      setError(null);
      try {
        const items = await listDriveFiles({
          token,
          search: query,
          filter,
          pageSize: 30,
        });
        setFiles(items);
      } catch (err) {
        if (err instanceof DriveAuthError) {
          onAuthExpired();
        } else {
          setError(
            err instanceof Error
              ? err.message
              : 'Could not load Google Drive files.',
          );
        }
      } finally {
        setLoading(false);
      }
    },
    [filter, onAuthExpired],
  );

  useEffect(() => {
    if (!open || !accessToken) return;
    const timer = setTimeout(() => {
      void loadFiles(accessToken, search);
    }, 180);
    return () => clearTimeout(timer);
  }, [open, accessToken, search, loadFiles]);

  if (!open) return null;

  const handleImportClick = async (file: DriveFileItem) => {
    if (!accessToken) return;
    setImportingId(file.id);
    setError(null);
    try {
      await onSelectFile(file, accessToken);
      onClose();
    } catch (err) {
      if (err instanceof DriveAuthError) {
        onAuthExpired();
      } else {
        setError(
          err instanceof Error ? err.message : 'Failed to import file.',
        );
      }
    } finally {
      setImportingId(null);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="drive-browser-title"
      className="fixed inset-0 z-50 flex items-center justify-center p-3 sm:p-4 bg-black/60 backdrop-blur-xs"
    >
      <div className="w-full max-w-2xl rounded-xl bg-surface-container-lowest border border-outline-variant/30 shadow-2xl flex flex-col max-h-[90dvh] sm:max-h-[82vh] overflow-hidden">
        {/* Header */}
        <div className="px-4 sm:px-6 py-4 sm:py-5 border-b border-outline-variant/20 flex items-start justify-between gap-3">
          <div className="min-w-0">
            <h2
              id="drive-browser-title"
              className="font-headline text-lg sm:text-xl font-bold text-on-surface"
            >
              {title}
            </h2>
            <p className="font-body text-xs text-on-surface-variant mt-1 leading-relaxed">
              {subtitle}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close Google Drive browser"
            className="w-10 h-10 rounded-lg flex items-center justify-center shrink-0 text-on-surface-variant hover:bg-surface-container-high hover:text-on-surface transition-colors cursor-pointer"
          >
            <span className="material-symbols-outlined text-xl">close</span>
          </button>
        </div>

        {/* Body */}
        {!accessToken ? (
          <div className="p-6 sm:p-10 flex flex-col items-center justify-center text-center gap-4 overflow-y-auto">
            <div className="w-12 h-12 rounded-xl bg-primary-fixed/60 text-primary flex items-center justify-center">
              <span className="material-symbols-outlined text-2xl">
                add_to_drive
              </span>
            </div>
            <div className="space-y-1.5 max-w-sm">
              <h3 className="font-headline text-base font-semibold text-on-surface">
                Connect Google Drive
              </h3>
              <p className="font-body text-sm text-on-surface-variant">
                Sign in with your Google account to browse exam papers, load
                PowerPoint templates, and save generated decks to Drive.
              </p>
            </div>
            <GoogleSignInButton
              onClick={() => void onSignIn()}
              loading={isSigningIn}
            />
          </div>
        ) : (
          <>
            {/* Search Bar */}
            <div className="px-4 sm:px-6 py-3.5 bg-surface-container-low border-b border-outline-variant/15 flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-3">
              <div className="relative flex-1 min-w-0">
                <span className="material-symbols-outlined text-[18px] text-outline absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none">
                  search
                </span>
                <input
                  type="text"
                  value={search}
                  onChange={(e) => setSearch(e.target.value)}
                  placeholder="Search files in your Google Drive..."
                  className="w-full min-h-[44px] pl-9 pr-3 py-2 rounded-lg bg-surface-container-lowest border border-outline-variant/25 text-sm text-on-surface placeholder:text-outline focus:border-primary focus:ring-0 focus:outline-none"
                />
              </div>
              <div className="flex items-center justify-between sm:justify-end gap-2 text-xs font-label text-on-surface-variant shrink-0">
                <span className="truncate max-w-[200px]">
                  {user?.email ?? 'Google Drive Connected'}
                </span>
                <button
                  type="button"
                  onClick={() => void loadFiles(accessToken, search)}
                  className="w-10 h-10 rounded-lg flex items-center justify-center hover:bg-surface-container-high text-on-surface-variant hover:text-primary transition-colors cursor-pointer shrink-0"
                  title="Refresh files"
                  aria-label="Refresh Drive files"
                >
                  <span className="material-symbols-outlined text-[18px]">
                    refresh
                  </span>
                </button>
              </div>
            </div>

            {/* File List */}
            <div className="flex-1 overflow-y-auto p-3 sm:p-4 space-y-2">
              {error && (
                <div className="px-4 py-3 rounded-lg bg-error-container text-on-error-container text-xs font-label flex items-center gap-2">
                  <span className="material-symbols-outlined text-base shrink-0">
                    error
                  </span>
                  <span className="min-w-0 break-words">{error}</span>
                </div>
              )}

              {loading ? (
                <div className="space-y-2.5 py-2">
                  {[1, 2, 3, 4].map((i) => (
                    <div
                      key={i}
                      className="h-16 rounded-lg bg-surface-container-low animate-pulse"
                    />
                  ))}
                </div>
              ) : files.length === 0 ? (
                <div className="py-12 text-center space-y-2 px-4">
                  <span className="material-symbols-outlined text-4xl text-outline">
                    folder_open
                  </span>
                  <p className="font-headline text-base font-semibold text-on-surface">
                    No matching files in Google Drive
                  </p>
                  <p className="font-body text-xs text-on-surface-variant">
                    Try a different search term or upload a compatible file to
                    your Drive.
                  </p>
                </div>
              ) : (
                files.map((file) => {
                  const isImporting = importingId === file.id;
                  const typeLabel = formatDriveMimeLabel(file.mimeType);
                  const modified = file.modifiedTime
                    ? new Date(file.modifiedTime).toLocaleDateString('en-US', {
                        month: 'short',
                        day: 'numeric',
                        year: 'numeric',
                      })
                    : '';

                  return (
                    <div
                      key={file.id}
                      className="rounded-lg bg-surface-container-low hover:bg-surface-container px-3.5 sm:px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-3 transition-colors"
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        <span className="material-symbols-outlined text-primary text-xl shrink-0">
                          {typeLabel === 'PPTX' || typeLabel === 'Google Slides'
                            ? 'slideshow'
                            : typeLabel === 'PDF'
                              ? 'picture_as_pdf'
                              : 'description'}
                        </span>
                        <div className="min-w-0">
                          <p className="font-body text-sm font-medium text-on-surface truncate">
                            {file.name}
                          </p>
                          <p className="font-label text-xs text-on-surface-variant tabular-nums">
                            {typeLabel} · {formatDriveFileSize(file.size)}
                            {modified ? ` · ${modified}` : ''}
                          </p>
                        </div>
                      </div>
                      <button
                        type="button"
                        disabled={Boolean(importingId)}
                        onClick={() => void handleImportClick(file)}
                        className="w-full sm:w-auto min-h-[40px] px-4 py-2 rounded-lg bg-primary text-on-primary font-label text-xs font-semibold hover:opacity-95 transition-opacity disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
                      >
                        {isImporting ? 'Importing...' : 'Import'}
                      </button>
                    </div>
                  );
                })
              )}
            </div>
          </>
        )}
      </div>
    </div>
  );
}

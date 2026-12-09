interface ConfirmModalProps {
  open: boolean;
  title: string;
  description: string;
  confirmLabel: string;
  destructive?: boolean;
  busy?: boolean;
  onConfirm: () => void;
  onCancel: () => void;
}

export function ConfirmModal({
  open,
  title,
  description,
  confirmLabel,
  destructive = false,
  busy = false,
  onConfirm,
  onCancel,
}: ConfirmModalProps) {
  if (!open) return null;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="confirm-modal-title"
      className="fixed inset-0 z-50 flex items-center justify-center p-3 sm:p-4 bg-black/60 backdrop-blur-xs"
    >
      <div className="w-full max-w-md max-h-[90dvh] overflow-y-auto rounded-xl bg-surface-container-lowest border border-outline-variant/30 shadow-2xl p-5 sm:p-6 space-y-5">
        <div className="flex items-start gap-3">
          <div
            className={`w-10 h-10 rounded-lg flex items-center justify-center shrink-0 ${
              destructive
                ? 'bg-error-container text-on-error-container'
                : 'bg-primary-fixed text-on-primary-fixed'
            }`}
          >
            <span className="material-symbols-outlined text-[20px]">
              {destructive ? 'warning' : 'cloud_upload'}
            </span>
          </div>
          <div className="space-y-1.5 min-w-0">
            <h2
              id="confirm-modal-title"
              className="font-headline text-lg font-bold text-on-surface break-words"
            >
              {title}
            </h2>
            <p className="font-body text-sm text-on-surface-variant leading-relaxed break-words">
              {description}
            </p>
          </div>
        </div>

        <div className="flex flex-col-reverse sm:flex-row sm:items-center justify-end gap-2.5 sm:gap-3 pt-2">
          <button
            type="button"
            disabled={busy}
            onClick={onCancel}
            className="w-full sm:w-auto min-h-[44px] px-4 py-2.5 rounded-lg bg-surface-container-high hover:bg-surface-variant text-on-surface font-label text-xs font-semibold transition-colors cursor-pointer disabled:opacity-50 whitespace-nowrap"
          >
            Cancel
          </button>
          <button
            type="button"
            disabled={busy}
            onClick={onConfirm}
            className={`w-full sm:w-auto min-h-[44px] px-4 py-2.5 rounded-lg font-label text-xs font-semibold transition-all cursor-pointer disabled:opacity-60 whitespace-nowrap ${
              destructive
                ? 'bg-error text-on-error hover:opacity-90'
                : 'bg-primary text-on-primary hover:opacity-95'
            }`}
          >
            {busy ? 'Working...' : confirmLabel}
          </button>
        </div>
      </div>
    </div>
  );
}

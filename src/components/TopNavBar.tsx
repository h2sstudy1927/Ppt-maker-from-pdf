import type { StudioView, ThemeMode } from '../types';

interface TopNavBarProps {
  activeView: StudioView;
  onNavigate: (view: StudioView) => void;
  theme: ThemeMode;
  onToggleTheme: () => void;
}

const NAV_ITEMS: { id: StudioView; label: string }[] = [
  { id: 'extractor', label: 'Question Extractor' },
  { id: 'inserter', label: 'PPT Inserter' },
  { id: 'compilation', label: 'Compilation' },
  { id: 'history', label: 'History' },
];

export function TopNavBar({
  activeView,
  onNavigate,
  theme,
  onToggleTheme,
}: TopNavBarProps) {
  const isLanding = activeView === 'landing';

  return (
    <header className="sticky top-0 z-40 w-full bg-surface-container-low/90 backdrop-blur-xl border-b border-outline-variant/20 no-print">
      <nav className="flex justify-between items-center gap-8 w-full px-6 md:px-8 max-w-7xl mx-auto h-16">
        {/* Zone 1: Brand Wordmark */}
        <button
          type="button"
          onClick={() => onNavigate('landing')}
          className="flex items-center gap-2.5 text-left whitespace-nowrap shrink-0 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-primary rounded-md"
        >
          {isLanding && (
            <span className="material-symbols-outlined text-primary text-2xl">
              auto_stories
            </span>
          )}
          <span className="font-headline text-xl font-bold tracking-tight text-on-surface">
            Alexandria
          </span>
        </button>

        {/* Zone 2: Primary Navigation Links */}
        <div className="hidden md:flex items-center gap-8">
          {NAV_ITEMS.map((item) => {
            const isActive = activeView === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => onNavigate(item.id)}
                className={`font-label text-sm whitespace-nowrap shrink-0 transition-colors duration-200 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-primary rounded px-1 py-0.5 ${
                  isActive
                    ? 'text-primary font-semibold'
                    : 'text-on-surface-variant hover:text-primary font-medium'
                }`}
              >
                {item.label}
              </button>
            );
          })}
        </div>

        {/* Zone 3: Single Primary Action */}
        <div className="flex items-center gap-3 shrink-0">
          {isLanding ? (
            <button
              type="button"
              onClick={() => onNavigate('extractor')}
              className="inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-primary-container hover:bg-primary text-on-primary-container font-label text-sm font-semibold whitespace-nowrap shrink-0 transition-all duration-200 active:scale-[0.98] cursor-pointer"
            >
              <span>Launch Studio</span>
              <span className="material-symbols-outlined text-base">
                arrow_forward
              </span>
            </button>
          ) : (
            <button
              type="button"
              onClick={onToggleTheme}
              title={
                theme === 'dark'
                  ? 'Switch to Editorial Light theme'
                  : 'Switch to Obsidian Dark theme'
              }
              className="inline-flex items-center gap-2 px-3 py-1.5 rounded-lg bg-surface-container-high hover:bg-surface-variant text-on-surface font-label text-xs font-medium whitespace-nowrap shrink-0 transition-colors duration-200 cursor-pointer"
            >
              <span className="material-symbols-outlined text-base text-primary">
                {theme === 'dark' ? 'light_mode' : 'dark_mode'}
              </span>
              <span>{theme === 'dark' ? 'Editorial Light' : 'Obsidian Dark'}</span>
            </button>
          )}
        </div>
      </nav>

      {/* Mobile Navigation Strip */}
      <div className="md:hidden flex items-center gap-4 px-6 pb-2.5 overflow-x-auto border-t border-outline-variant/10">
        {NAV_ITEMS.map((item) => {
          const isActive = activeView === item.id;
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => onNavigate(item.id)}
              className={`font-label text-xs whitespace-nowrap shrink-0 py-1.5 transition-colors cursor-pointer ${
                isActive
                  ? 'text-primary font-semibold border-b-2 border-primary'
                  : 'text-on-surface-variant'
              }`}
            >
              {item.label}
            </button>
          );
        })}
      </div>
    </header>
  );
}

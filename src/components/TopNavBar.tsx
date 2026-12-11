import { useEffect, useState } from 'react';
import type { StudioView, ThemeMode } from '../types';

interface TopNavBarProps {
  activeView: StudioView;
  onNavigate: (view: StudioView) => void;
  theme: ThemeMode;
  onToggleTheme: () => void;
}

const NAV_ITEMS: { id: StudioView; label: string; icon: string }[] = [
  { id: 'workspace', label: 'AI Workspace', icon: 'auto_awesome' },
  { id: 'extractor', label: 'Question Extractor', icon: 'document_scanner' },
  { id: 'inserter', label: 'PPT Inserter', icon: 'slideshow' },
  { id: 'compilation', label: 'Compilation', icon: 'library_books' },
  { id: 'history', label: 'History', icon: 'history' },
];

export function TopNavBar({
  activeView,
  onNavigate,
  theme,
  onToggleTheme,
}: TopNavBarProps) {
  const [menuOpen, setMenuOpen] = useState(false);
  const isLanding = activeView === 'landing';

  useEffect(() => {
    if (!menuOpen) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setMenuOpen(false);
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [menuOpen]);

  const handleNavClick = (view: StudioView) => {
    setMenuOpen(false);
    onNavigate(view);
  };

  return (
    <header className="sticky top-0 z-40 w-full bg-surface-container-low/95 backdrop-blur-xl border-b border-outline-variant/20 no-print">
      <nav
        aria-label="Primary Navigation"
        className="flex justify-between items-center gap-3 md:gap-4 lg:gap-8 w-full px-4 sm:px-6 lg:px-8 max-w-7xl mx-auto h-14 md:h-16"
      >
        {/* Zone 1: Brand Wordmark */}
        <button
          type="button"
          onClick={() => handleNavClick('landing')}
          className="flex items-center gap-2 text-left whitespace-nowrap shrink-0 cursor-pointer min-h-[44px] focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-primary rounded-md"
        >
          {isLanding && (
            <span className="material-symbols-outlined text-primary text-2xl">
              auto_stories
            </span>
          )}
          <span className="font-headline text-lg sm:text-xl font-bold tracking-tight text-on-surface">
            Alexandria
          </span>
        </button>

        {/* Zone 2: Desktop & Tablet Navigation Links */}
        <div className="hidden md:flex items-center gap-4 lg:gap-8">
          {NAV_ITEMS.map((item) => {
            const isActive = activeView === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => handleNavClick(item.id)}
                className={`font-label text-sm whitespace-nowrap shrink-0 transition-colors duration-200 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-primary rounded px-1.5 py-2 min-h-[40px] ${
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

        {/* Zone 3: Primary Action + Mobile Hamburger Trigger */}
        <div className="flex items-center gap-2 sm:gap-3 shrink-0">
          {isLanding ? (
            <button
              type="button"
              onClick={() => handleNavClick('extractor')}
              className="inline-flex items-center gap-1.5 sm:gap-2 px-3 sm:px-4 min-h-[40px] sm:min-h-[42px] rounded-lg bg-gradient-to-r from-primary to-primary-container hover:brightness-110 text-on-primary font-label text-xs sm:text-sm font-semibold whitespace-nowrap shrink-0 transition-all duration-200 active:scale-[0.98] cursor-pointer"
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
              aria-label={
                theme === 'dark'
                  ? 'Switch to Editorial Light theme'
                  : 'Switch to Obsidian Dark theme'
              }
              className="inline-flex items-center justify-center gap-2 px-2.5 sm:px-3 min-h-[40px] min-w-[40px] rounded-lg bg-surface-container-high hover:bg-surface-variant text-on-surface font-label text-xs font-medium whitespace-nowrap shrink-0 transition-colors duration-200 cursor-pointer"
            >
              <span className="material-symbols-outlined text-[18px] text-primary">
                {theme === 'dark' ? 'light_mode' : 'dark_mode'}
              </span>
              <span className="hidden lg:inline">
                {theme === 'dark' ? 'Editorial Light' : 'Obsidian Dark'}
              </span>
            </button>
          )}

          {/* Compact Mobile Hamburger Button */}
          <button
            type="button"
            onClick={() => setMenuOpen((prev) => !prev)}
            aria-label={menuOpen ? 'Close navigation menu' : 'Open navigation menu'}
            aria-expanded={menuOpen}
            aria-controls="mobile-nav-drawer"
            className="md:hidden inline-flex items-center justify-center w-11 h-11 -mr-1.5 rounded-lg text-on-surface hover:bg-surface-container-high transition-colors cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-primary"
          >
            <span className="material-symbols-outlined text-[24px]">
              {menuOpen ? 'close' : 'menu'}
            </span>
          </button>
        </div>
      </nav>

      {/* Mobile Dropdown Drawer */}
      {menuOpen && (
        <>
          <div
            className="md:hidden fixed inset-0 top-14 z-30 bg-black/50 backdrop-blur-[2px]"
            aria-hidden="true"
            onClick={() => setMenuOpen(false)}
          />
          <div
            id="mobile-nav-drawer"
            role="region"
            aria-label="Mobile Navigation Menu"
            className="md:hidden absolute left-0 right-0 top-full z-40 bg-surface-container-low border-b border-outline-variant/25 shadow-2xl px-4 py-3 space-y-1 max-h-[calc(100dvh-3.5rem)] overflow-y-auto"
          >
            {NAV_ITEMS.map((item) => {
              const isActive = activeView === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => handleNavClick(item.id)}
                  className={`w-full flex items-center justify-between gap-3 px-3.5 min-h-[48px] rounded-xl font-label text-sm transition-colors cursor-pointer ${
                    isActive
                      ? 'bg-primary-fixed/25 text-primary font-semibold'
                      : 'text-on-surface hover:bg-surface-container-high font-medium'
                  }`}
                >
                  <span className="flex items-center gap-3">
                    <span className="material-symbols-outlined text-[20px]">
                      {item.icon}
                    </span>
                    <span>{item.label}</span>
                  </span>
                  {isActive && (
                    <span className="material-symbols-outlined text-[18px] text-primary">
                      check
                    </span>
                  )}
                </button>
              );
            })}

            {!isLanding && (
              <div className="pt-2 mt-2 border-t border-outline-variant/20 flex items-center justify-between gap-2">
                <button
                  type="button"
                  onClick={() => handleNavClick('landing')}
                  className="flex-1 flex items-center justify-center gap-2 px-3 min-h-[44px] rounded-lg bg-surface-container-lowest text-on-surface-variant hover:text-on-surface font-label text-xs font-medium cursor-pointer"
                >
                  <span className="material-symbols-outlined text-[17px]">
                    home
                  </span>
                  <span>Overview</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    onToggleTheme();
                    setMenuOpen(false);
                  }}
                  className="flex-1 flex items-center justify-center gap-2 px-3 min-h-[44px] rounded-lg bg-surface-container-high text-on-surface font-label text-xs font-medium cursor-pointer"
                >
                  <span className="material-symbols-outlined text-[17px] text-primary">
                    {theme === 'dark' ? 'light_mode' : 'dark_mode'}
                  </span>
                  <span>{theme === 'dark' ? 'Light Theme' : 'Dark Theme'}</span>
                </button>
              </div>
            )}
          </div>
        </>
      )}
    </header>
  );
}

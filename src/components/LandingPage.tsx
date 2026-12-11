import { useState } from 'react';
import type { StudioView } from '../types';

interface LandingPageProps {
  onNavigate: (view: StudioView) => void;
}

const PREVIEW_SLIDES = [
  {
    slideLabel: 'Slide 04 / 18',
    kicker: 'Section II · Classical Mechanics',
    marks: '12 Marks',
    question:
      'Q4. A projectile is launched from an inclined plane at angle θ with initial velocity v₀.',
    subtext:
      'Derive the horizontal range R along the incline and determine the launch angle that maximizes displacement:',
    formula: 'R = (v₀² sin 2θ) / g   ·   Δx = v₀ₓt + ½aₓt²',
    footerLeft: 'Department of Physics · Lecture Deck',
    footerRight: 'MathML Preserved',
  },
  {
    slideLabel: 'Slide 05 / 18',
    kicker: 'Section II · Rotational Dynamics',
    marks: '8 Marks',
    question:
      'Q5. A uniform rod of length L and mass M is pivoted at one end and released from rest.',
    subtext:
      'Compute the moment of inertia about the pivot axis and initial angular acceleration:',
    formula: 'I = ML² / 3   ·   α = 3g / (2L)',
    footerLeft: 'Department of Physics · Lecture Deck',
    footerRight: 'Vector Equations Intact',
  },
];

export function LandingPage({ onNavigate }: LandingPageProps) {
  const [previewIdx, setPreviewIdx] = useState(0);
  const currentPreview = PREVIEW_SLIDES[previewIdx];

  return (
    <div className="flex flex-col min-h-[calc(100vh-4rem)]">
      <main className="flex-1">
        {/* Hero Section */}
        <section className="relative overflow-hidden pt-10 pb-14 sm:pt-16 sm:pb-20 lg:pt-24 lg:pb-32 bg-[radial-gradient(ellipse_at_top_right,color-mix(in_srgb,var(--color-primary)_16%,transparent),transparent_55%),radial-gradient(ellipse_at_bottom_left,color-mix(in_srgb,var(--color-secondary)_12%,transparent),transparent_50%)]">
          <div className="max-w-7xl mx-auto px-4 sm:px-6 md:px-8">
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-8 lg:gap-12 items-center">
              {/* Left Column: Editorial Copy & CTAs */}
              <div className="lg:col-span-6 space-y-5 sm:space-y-6 min-w-0">
                <p className="inline-flex items-center gap-2 text-secondary font-label text-xs font-semibold tracking-wide">
                  <span className="material-symbols-outlined text-sm">
                    auto_awesome
                  </span>
                  <span>Obsidian Academic Automation</span>
                </p>

                <h1
                  className="font-display text-3xl sm:text-4xl lg:text-5xl font-semibold text-on-surface tracking-tight leading-[1.16]"
                  style={{ textWrap: 'balance' }}
                >
                  Transform Exam Papers into Polished Presentations
                </h1>

                <p className="font-body text-base sm:text-lg text-on-surface-variant max-w-xl leading-relaxed">
                  Educators and academic teams insert Word and PDF question sets
                  directly into master PowerPoint templates—preserving scholarly
                  typography, diagrams, and complex math notation without manual
                  reformatting.
                </p>

                <div className="flex flex-col sm:flex-row sm:flex-wrap items-stretch sm:items-center gap-3 sm:gap-4 pt-2">
                  <button
                    type="button"
                    onClick={() => onNavigate('workspace')}
                    className="inline-flex items-center justify-center gap-2.5 px-6 min-h-[48px] rounded-lg bg-gradient-to-r from-primary to-primary-container hover:brightness-110 text-on-primary font-label text-sm font-semibold shadow-[0_8px_24px_color-mix(in_srgb,var(--color-primary)_30%,transparent)] transition-all duration-200 active:scale-[0.98] cursor-pointer whitespace-nowrap shrink-0"
                  >
                    <span className="material-symbols-outlined text-lg">
                      auto_awesome
                    </span>
                    <span>Open AI Workspace</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onNavigate('inserter')}
                    className="inline-flex items-center justify-center gap-2.5 px-6 min-h-[48px] rounded-lg bg-surface-container-high hover:bg-surface-bright text-primary font-label text-sm font-semibold transition-all duration-200 active:scale-[0.98] cursor-pointer whitespace-nowrap shrink-0"
                  >
                    <span className="material-symbols-outlined text-lg">
                      slideshow
                    </span>
                    <span>Open PPT Inserter</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onNavigate('extractor')}
                    className="inline-flex items-center justify-center gap-2.5 px-6 min-h-[48px] rounded-lg bg-surface-container-high hover:bg-surface-bright text-on-surface font-label text-sm font-semibold transition-all duration-200 active:scale-[0.98] cursor-pointer whitespace-nowrap shrink-0"
                  >
                    <span className="material-symbols-outlined text-lg">
                      document_scanner
                    </span>
                    <span>Try Question Extractor</span>
                  </button>
                </div>
              </div>

              {/* Right Column: Studio Preview Card */}
              <div className="lg:col-span-6 min-w-0">
                <div className="rounded-xl bg-surface-container-low p-4 sm:p-5 shadow-[0_32px_64px_rgba(0,0,0,0.45)] ring-1 ring-outline-variant/20">
                  {/* Studio Window Header */}
                  <div className="flex items-center justify-between pb-3.5 sm:pb-4 gap-3">
                    <div className="flex items-center gap-2 min-w-0">
                      <span className="w-2.5 h-2.5 rounded-full bg-accent-coral/70 shrink-0" />
                      <span className="w-2.5 h-2.5 rounded-full bg-tertiary/70 shrink-0" />
                      <span className="w-2.5 h-2.5 rounded-full bg-secondary/70 shrink-0" />
                      <span className="ml-1.5 font-label text-xs font-semibold text-on-surface-variant truncate">
                        PHYS-204_Midterm_Master.pptx
                      </span>
                    </div>
                    <button
                      type="button"
                      onClick={() =>
                        setPreviewIdx((i) => (i + 1) % PREVIEW_SLIDES.length)
                      }
                      className="px-2.5 py-1.5 min-h-[34px] rounded-lg bg-primary/15 hover:bg-primary/25 text-primary font-label text-[11px] font-semibold tabular-nums transition-colors cursor-pointer whitespace-nowrap shrink-0"
                    >
                      {currentPreview.slideLabel}
                    </button>
                  </div>

                  {/* 16:9 Slide Preview Canvas (flexible height on narrow mobile so content never clips) */}
                  <div
                    onClick={() => onNavigate('inserter')}
                    role="button"
                    tabIndex={0}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' || e.key === ' ') {
                        onNavigate('inserter');
                      }
                    }}
                    className="sm:aspect-video w-full rounded-lg bg-surface-container-lowest p-4 sm:p-6 md:p-8 flex flex-col justify-between gap-4 ring-1 ring-outline-variant/15 relative overflow-hidden cursor-pointer hover:ring-primary/40 transition-all"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-label text-[11px] font-medium text-tertiary tracking-wider uppercase truncate">
                        {currentPreview.kicker}
                      </span>
                      <span className="font-label text-[11px] text-on-surface-variant tabular-nums shrink-0">
                        {currentPreview.marks}
                      </span>
                    </div>

                    <div className="space-y-3 sm:space-y-4 my-auto min-w-0">
                      <h2 className="font-headline text-base sm:text-xl text-on-surface leading-snug font-medium">
                        {currentPreview.question}
                      </h2>
                      <p className="font-body text-xs sm:text-sm text-on-surface-variant leading-relaxed">
                        {currentPreview.subtext}
                      </p>
                      <div className="px-3 sm:px-4 py-2.5 sm:py-3 rounded-lg bg-surface-container max-w-full overflow-x-auto font-headline text-sm sm:text-lg text-secondary tracking-wide">
                        {currentPreview.formula}
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center justify-between gap-2 pt-2">
                      <span className="font-label text-[11px] text-on-surface-variant truncate">
                        {currentPreview.footerLeft}
                      </span>
                      <div className="flex items-center gap-1.5 text-secondary font-label text-[11px] font-medium shrink-0">
                        <span className="material-symbols-outlined text-sm">
                          check_circle
                        </span>
                        <span>{currentPreview.footerRight}</span>
                      </div>
                    </div>
                  </div>

                  {/* Studio Status Bar */}
                  <div className="flex flex-wrap items-center justify-between gap-2 pt-3.5 sm:pt-4 text-on-surface-variant font-label text-[11px]">
                    <span className="flex items-center gap-1.5">
                      <span className="material-symbols-outlined text-sm text-primary">
                        layers
                      </span>
                      <span>Master Layout: Dark Editorial 16:9</span>
                    </span>
                    <span>Auto-mapped from PDF</span>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </section>

        {/* 3-Column Feature Grid */}
        <section className="py-14 sm:py-20 bg-surface-container-lowest" id="features">
          <div className="max-w-7xl mx-auto px-4 sm:px-6 md:px-8">
            <div className="max-w-2xl mb-10 sm:mb-14 space-y-3">
              <span className="font-label text-xs font-semibold text-primary uppercase tracking-wider block">
                Core Studio Modules
              </span>
              <h2 className="font-headline text-2xl sm:text-3xl lg:text-4xl font-semibold text-on-surface tracking-tight">
                Precision tools for academic publishing
              </h2>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-5 sm:gap-6">
              {/* Card 0: AI Workspace */}
              <article
                onClick={() => onNavigate('workspace')}
                className="rounded-xl bg-surface-container-low p-6 sm:p-7 space-y-5 hover:bg-surface-container hover:border-indigo-400/50 transition-all duration-200 cursor-pointer border border-outline-variant/20"
              >
                <div className="w-11 h-11 rounded-lg bg-indigo-500/15 text-indigo-400 flex items-center justify-center">
                  <span className="material-symbols-outlined text-2xl">
                    auto_awesome
                  </span>
                </div>
                <div className="space-y-2.5">
                  <h3 className="font-headline text-xl font-medium text-on-surface">
                    AI Workspace
                  </h3>
                  <p className="font-body text-sm sm:text-base text-on-surface-variant leading-relaxed">
                    Upload PDFs, Word papers, images, and master PPTX templates
                    together—give plain-language instructions and download real
                    finished files.
                  </p>
                </div>
                <div className="pt-2 flex items-center justify-between text-indigo-400 font-label text-xs font-semibold">
                  <span>Multi-File AI Automation</span>
                  <span className="material-symbols-outlined text-base">
                    arrow_forward
                  </span>
                </div>
              </article>

              {/* Card 1: PPT Inserter */}
              <article
                onClick={() => onNavigate('inserter')}
                className="rounded-xl bg-surface-container-low p-6 sm:p-7 space-y-5 hover:bg-surface-container hover:border-primary/45 transition-all duration-200 cursor-pointer border border-outline-variant/20"
              >
                <div className="w-11 h-11 rounded-lg bg-primary/15 text-primary flex items-center justify-center">
                  <span className="material-symbols-outlined text-2xl">
                    slideshow
                  </span>
                </div>
                <div className="space-y-2.5">
                  <h3 className="font-headline text-xl font-medium text-on-surface">
                    PPT Inserter
                  </h3>
                  <p className="font-body text-sm sm:text-base text-on-surface-variant leading-relaxed">
                    Inject extracted question blocks directly into your
                    institution&apos;s master PowerPoint templates with automatic
                    slide pagination and consistent typography.
                  </p>
                </div>
                <div className="pt-2 flex items-center justify-between text-primary font-label text-xs font-semibold">
                  <span>Master Template Sync</span>
                  <span className="material-symbols-outlined text-base">
                    arrow_forward
                  </span>
                </div>
              </article>

              {/* Card 2: Question Extractor */}
              <article
                onClick={() => onNavigate('extractor')}
                className="rounded-xl bg-surface-container-low p-7 space-y-5 hover:bg-surface-container hover:border-secondary/45 transition-all duration-200 cursor-pointer border border-outline-variant/20"
              >
                <div className="w-11 h-11 rounded-lg bg-secondary/15 text-secondary flex items-center justify-center">
                  <span className="material-symbols-outlined text-2xl">
                    document_scanner
                  </span>
                </div>
                <div className="space-y-2.5">
                  <h3 className="font-headline text-xl font-medium text-on-surface">
                    Question Extractor
                  </h3>
                  <p className="font-body text-sm sm:text-base text-on-surface-variant leading-relaxed">
                    High-accuracy structural parsing for Word and PDF exam
                    papers. Preserves LaTeX equations, subscripts, tables, and
                    embedded figures.
                  </p>
                </div>
                <div className="pt-2 flex items-center justify-between text-secondary font-label text-xs font-semibold">
                  <span>OCR &amp; Math Preservation</span>
                  <span className="material-symbols-outlined text-base">
                    arrow_forward
                  </span>
                </div>
              </article>

              {/* Card 3: Compilation & Archival History */}
              <article
                onClick={() => onNavigate('compilation')}
                className="rounded-xl bg-surface-container-low p-7 space-y-5 hover:bg-surface-container hover:border-tertiary/45 transition-all duration-200 cursor-pointer border border-outline-variant/20"
              >
                <div className="w-11 h-11 rounded-lg bg-tertiary/15 text-tertiary flex items-center justify-center">
                  <span className="material-symbols-outlined text-2xl">
                    inventory_2
                  </span>
                </div>
                <div className="space-y-2.5">
                  <h3 className="font-headline text-xl font-medium text-on-surface">
                    Compilation &amp; Archival History
                  </h3>
                  <p className="font-body text-sm sm:text-base text-on-surface-variant leading-relaxed">
                    Merge multiple question banks into unified review decks and
                    access versioned archival history for instant re-export across
                    semesters.
                  </p>
                </div>
                <div className="pt-2 flex items-center justify-between text-tertiary font-label text-xs font-semibold">
                  <span>Versioned Question Banks</span>
                  <span className="material-symbols-outlined text-base">
                    arrow_forward
                  </span>
                </div>
              </article>
            </div>
          </div>
        </section>

        {/* 3-Step Workflow Strip */}
        <section className="py-14 sm:py-20 bg-surface">
          <div className="max-w-7xl mx-auto px-4 sm:px-6 md:px-8">
            <div className="flex flex-col md:flex-row md:items-end justify-between mb-10 sm:mb-12 gap-3 sm:gap-4">
              <div className="space-y-2">
                <span className="font-label text-xs font-semibold text-secondary uppercase tracking-wider block">
                  Workflow
                </span>
                <h2 className="font-headline text-2xl sm:text-3xl font-medium text-on-surface">
                  From raw exam paper to presentation deck in three steps
                </h2>
              </div>
              <span className="font-body text-sm text-on-surface-variant">
                Zero manual copy-pasting required
              </span>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-5 sm:gap-6">
              <div className="rounded-xl bg-surface-container p-6 flex items-start gap-4 border border-outline-variant/15">
                <div className="w-10 h-10 rounded-lg bg-primary/15 text-primary font-label text-sm font-semibold flex items-center justify-center shrink-0 tabular-nums">
                  01
                </div>
                <div className="space-y-1.5">
                  <h3 className="font-headline text-lg font-medium text-on-surface">
                    Upload Files
                  </h3>
                  <p className="font-body text-sm text-on-surface-variant leading-relaxed">
                    Drop Word (.docx) or PDF question papers into the studio.
                    Alexandria automatically segments questions, marks, and
                    equations.
                  </p>
                </div>
              </div>

              <div className="rounded-xl bg-surface-container p-6 flex items-start gap-4 border border-outline-variant/15">
                <div className="w-10 h-10 rounded-lg bg-secondary/15 text-secondary font-label text-sm font-semibold flex items-center justify-center shrink-0 tabular-nums">
                  02
                </div>
                <div className="space-y-1.5">
                  <h3 className="font-headline text-lg font-medium text-on-surface">
                    Select Slide Layout
                  </h3>
                  <p className="font-body text-sm text-on-surface-variant leading-relaxed">
                    Choose your master PowerPoint template and map question types
                    to clean, readable slide layouts.
                  </p>
                </div>
              </div>

              <div className="rounded-xl bg-surface-container p-6 flex items-start gap-4 border border-outline-variant/15">
                <div className="w-10 h-10 rounded-lg bg-tertiary/15 text-tertiary font-label text-sm font-semibold flex items-center justify-center shrink-0 tabular-nums">
                  03
                </div>
                <div className="space-y-1.5">
                  <h3 className="font-headline text-lg font-medium text-on-surface">
                    Export Final PPTX
                  </h3>
                  <p className="font-body text-sm text-on-surface-variant leading-relaxed">
                    Download your presentation-ready .pptx file with native
                    editable text, vector math, and preserved styling.
                  </p>
                </div>
              </div>
            </div>
          </div>
        </section>
      </main>

      {/* Minimal Editorial Footer */}
      <footer className="bg-surface-container-lowest py-10 sm:py-12 border-t border-outline-variant/15">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 md:px-8 flex flex-col md:flex-row items-center justify-between gap-6">
          <div className="flex items-center gap-3">
            <span className="material-symbols-outlined text-primary text-xl">
              auto_stories
            </span>
            <span className="font-headline text-lg font-bold text-on-surface">
              Alexandria
            </span>
            <span className="text-on-surface-variant font-body text-sm hidden sm:inline">
              · Question Paper Extractor &amp; PowerPoint Automation Studio
            </span>
          </div>

          <div className="flex flex-wrap items-center justify-center gap-x-5 gap-y-2 font-label text-xs font-semibold text-on-surface-variant">
            <button
              type="button"
              onClick={() => onNavigate('extractor')}
              className="hover:text-primary transition-colors duration-200 cursor-pointer whitespace-nowrap py-1.5"
            >
              Question Extractor
            </button>
            <button
              type="button"
              onClick={() => onNavigate('inserter')}
              className="hover:text-primary transition-colors duration-200 cursor-pointer whitespace-nowrap py-1.5"
            >
              PPT Inserter
            </button>
            <button
              type="button"
              onClick={() => onNavigate('compilation')}
              className="hover:text-primary transition-colors duration-200 cursor-pointer whitespace-nowrap py-1.5"
            >
              Compilation
            </button>
            <button
              type="button"
              onClick={() => onNavigate('history')}
              className="hover:text-primary transition-colors duration-200 cursor-pointer whitespace-nowrap py-1.5"
            >
              History
            </button>
          </div>

          <p className="font-label text-xs text-on-surface-variant text-center md:text-right">
            © 2025 Alexandria Studio. All rights reserved.
          </p>
        </div>
      </footer>
    </div>
  );
}

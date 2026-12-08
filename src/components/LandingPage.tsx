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
        <section className="relative overflow-hidden pt-16 pb-24 lg:pt-24 lg:pb-32">
          <div className="max-w-7xl mx-auto px-6 md:px-8">
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-12 items-center">
              {/* Left Column: Editorial Copy & CTAs */}
              <div className="lg:col-span-6 space-y-6">
                <p className="inline-flex items-center gap-2 text-secondary font-label text-xs font-semibold tracking-wide">
                  <span className="material-symbols-outlined text-sm">
                    auto_awesome
                  </span>
                  <span>Obsidian Academic Automation</span>
                </p>

                <h1
                  className="font-display text-4xl sm:text-5xl font-semibold text-on-surface tracking-tight leading-[1.16]"
                  style={{ textWrap: 'balance' }}
                >
                  Transform Exam Papers into Polished Presentations
                </h1>

                <p className="font-body text-lg text-on-surface-variant max-w-xl leading-relaxed">
                  Educators and academic teams insert Word and PDF question sets
                  directly into master PowerPoint templates—preserving scholarly
                  typography, diagrams, and complex math notation without manual
                  reformatting.
                </p>

                <div className="flex flex-wrap items-center gap-4 pt-2">
                  <button
                    type="button"
                    onClick={() => onNavigate('inserter')}
                    className="inline-flex items-center gap-2.5 px-6 py-3 rounded-lg bg-primary-container hover:bg-primary text-on-primary-container font-label text-sm font-semibold transition-all duration-200 active:scale-[0.98] cursor-pointer whitespace-nowrap shrink-0"
                  >
                    <span className="material-symbols-outlined text-lg">
                      slideshow
                    </span>
                    <span>Open PPT Inserter</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => onNavigate('extractor')}
                    className="inline-flex items-center gap-2.5 px-6 py-3 rounded-lg bg-surface-container-high hover:bg-surface-bright text-primary font-label text-sm font-semibold transition-all duration-200 active:scale-[0.98] cursor-pointer whitespace-nowrap shrink-0"
                  >
                    <span className="material-symbols-outlined text-lg">
                      document_scanner
                    </span>
                    <span>Try Question Extractor</span>
                  </button>
                </div>
              </div>

              {/* Right Column: Studio Preview Card */}
              <div className="lg:col-span-6">
                <div className="rounded-xl bg-surface-container-low p-5 shadow-[0_32px_64px_rgba(0,0,0,0.45)] ring-1 ring-outline-variant/20">
                  {/* Studio Window Header */}
                  <div className="flex items-center justify-between pb-4 gap-3">
                    <div className="flex items-center gap-2 min-w-0">
                      <span className="w-2.5 h-2.5 rounded-full bg-accent-coral/70 shrink-0" />
                      <span className="w-2.5 h-2.5 rounded-full bg-tertiary/70 shrink-0" />
                      <span className="w-2.5 h-2.5 rounded-full bg-secondary/70 shrink-0" />
                      <span className="ml-2 font-label text-xs font-semibold text-on-surface-variant truncate">
                        PHYS-204_Midterm_Master.pptx
                      </span>
                    </div>
                    <button
                      type="button"
                      onClick={() =>
                        setPreviewIdx((i) => (i + 1) % PREVIEW_SLIDES.length)
                      }
                      className="px-2.5 py-1 rounded-lg bg-primary/15 hover:bg-primary/25 text-primary font-label text-[11px] font-semibold tabular-nums transition-colors cursor-pointer whitespace-nowrap shrink-0"
                    >
                      {currentPreview.slideLabel}
                    </button>
                  </div>

                  {/* 16:9 Slide Preview Canvas */}
                  <div
                    onClick={() => onNavigate('inserter')}
                    role="button"
                    tabIndex={0}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' || e.key === ' ') {
                        onNavigate('inserter');
                      }
                    }}
                    className="aspect-video w-full rounded-lg bg-surface-container-lowest p-6 md:p-8 flex flex-col justify-between ring-1 ring-outline-variant/15 relative overflow-hidden cursor-pointer hover:ring-primary/40 transition-all"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-label text-[11px] font-medium text-tertiary tracking-wider uppercase">
                        {currentPreview.kicker}
                      </span>
                      <span className="font-label text-[11px] text-on-surface-variant tabular-nums">
                        {currentPreview.marks}
                      </span>
                    </div>

                    <div className="space-y-4 my-auto">
                      <h2 className="font-headline text-lg sm:text-xl text-on-surface leading-snug font-medium">
                        {currentPreview.question}
                      </h2>
                      <p className="font-body text-sm text-on-surface-variant">
                        {currentPreview.subtext}
                      </p>
                      <div className="px-4 py-3 rounded-lg bg-surface-container inline-block font-headline text-base sm:text-lg text-secondary tracking-wide">
                        {currentPreview.formula}
                      </div>
                    </div>

                    <div className="flex items-center justify-between pt-2">
                      <span className="font-label text-[11px] text-on-surface-variant">
                        {currentPreview.footerLeft}
                      </span>
                      <div className="flex items-center gap-1.5 text-secondary font-label text-[11px] font-medium">
                        <span className="material-symbols-outlined text-sm">
                          check_circle
                        </span>
                        <span>{currentPreview.footerRight}</span>
                      </div>
                    </div>
                  </div>

                  {/* Studio Status Bar */}
                  <div className="flex items-center justify-between pt-4 text-on-surface-variant font-label text-[11px]">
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
        <section className="py-20 bg-surface-container-lowest" id="features">
          <div className="max-w-7xl mx-auto px-6 md:px-8">
            <div className="max-w-2xl mb-14 space-y-3">
              <span className="font-label text-xs font-semibold text-primary uppercase tracking-wider block">
                Core Studio Modules
              </span>
              <h2 className="font-headline text-3xl sm:text-4xl font-semibold text-on-surface tracking-tight">
                Precision tools for academic publishing
              </h2>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
              {/* Card 1: PPT Inserter */}
              <article
                onClick={() => onNavigate('inserter')}
                className="rounded-xl bg-surface-container-low p-7 space-y-5 hover:bg-surface-container transition-colors duration-200 cursor-pointer border border-outline-variant/15"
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
                className="rounded-xl bg-surface-container-low p-7 space-y-5 hover:bg-surface-container transition-colors duration-200 cursor-pointer border border-outline-variant/15"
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
                className="rounded-xl bg-surface-container-low p-7 space-y-5 hover:bg-surface-container transition-colors duration-200 cursor-pointer border border-outline-variant/15"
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
        <section className="py-20 bg-surface">
          <div className="max-w-7xl mx-auto px-6 md:px-8">
            <div className="flex flex-col md:flex-row md:items-end justify-between mb-12 gap-4">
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

            <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
              <div className="rounded-xl bg-surface-container p-6 flex items-start gap-4">
                <div className="w-10 h-10 rounded-lg bg-surface-container-high text-primary font-label text-sm font-semibold flex items-center justify-center shrink-0 tabular-nums">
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

              <div className="rounded-xl bg-surface-container p-6 flex items-start gap-4">
                <div className="w-10 h-10 rounded-lg bg-surface-container-high text-primary font-label text-sm font-semibold flex items-center justify-center shrink-0 tabular-nums">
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

              <div className="rounded-xl bg-surface-container p-6 flex items-start gap-4">
                <div className="w-10 h-10 rounded-lg bg-surface-container-high text-secondary font-label text-sm font-semibold flex items-center justify-center shrink-0 tabular-nums">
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
      <footer className="bg-surface-container-lowest py-12 border-t border-outline-variant/15">
        <div className="max-w-7xl mx-auto px-6 md:px-8 flex flex-col md:flex-row items-center justify-between gap-6">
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

          <div className="flex items-center gap-6 font-label text-xs font-semibold text-on-surface-variant">
            <button
              type="button"
              onClick={() => onNavigate('extractor')}
              className="hover:text-primary transition-colors duration-200 cursor-pointer whitespace-nowrap"
            >
              Question Extractor
            </button>
            <button
              type="button"
              onClick={() => onNavigate('inserter')}
              className="hover:text-primary transition-colors duration-200 cursor-pointer whitespace-nowrap"
            >
              PPT Inserter
            </button>
            <button
              type="button"
              onClick={() => onNavigate('compilation')}
              className="hover:text-primary transition-colors duration-200 cursor-pointer whitespace-nowrap"
            >
              Compilation
            </button>
            <button
              type="button"
              onClick={() => onNavigate('history')}
              className="hover:text-primary transition-colors duration-200 cursor-pointer whitespace-nowrap"
            >
              History
            </button>
          </div>

          <p className="font-label text-xs text-on-surface-variant">
            © 2025 Alexandria Studio. All rights reserved.
          </p>
        </div>
      </footer>
    </div>
  );
}

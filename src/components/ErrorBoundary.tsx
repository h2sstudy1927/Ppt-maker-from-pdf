import { Component, type ErrorInfo, type ReactNode } from 'react';

interface ErrorBoundaryProps {
  children: ReactNode;
}

interface ErrorBoundaryState {
  hasError: boolean;
  message: string;
}

export class ErrorBoundary extends Component<
  ErrorBoundaryProps,
  ErrorBoundaryState
> {
  state: ErrorBoundaryState = {
    hasError: false,
    message: '',
  };

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      message: error?.message || 'An unexpected rendering error occurred.',
    };
  }

  componentDidCatch(error: Error, info: ErrorInfo) {
    console.error('Alexandria ErrorBoundary caught error:', error, info);
  }

  handleRecover = () => {
    this.setState({ hasError: false, message: '' });
  };

  render() {
    if (this.state.hasError) {
      return (
        <div className="min-h-screen bg-surface text-on-surface flex items-center justify-center p-6">
          <div className="max-w-md w-full rounded-xl bg-surface-container-low border border-outline-variant/25 p-7 space-y-5 shadow-xl">
            <div className="flex items-center gap-3">
              <div className="w-10 h-10 rounded-lg bg-error-container text-on-error-container flex items-center justify-center shrink-0">
                <span className="material-symbols-outlined text-xl">error</span>
              </div>
              <div>
                <h1 className="font-headline text-lg font-bold text-on-surface">
                  Alexandria Studio Recovery
                </h1>
                <p className="font-label text-xs text-on-surface-variant">
                  A workspace error interrupted rendering
                </p>
              </div>
            </div>
            <p className="font-body text-sm text-on-surface-variant leading-relaxed">
              {this.state.message}
            </p>
            <div className="flex items-center gap-3 pt-1">
              <button
                type="button"
                onClick={this.handleRecover}
                className="px-4 py-2 rounded-lg bg-primary text-on-primary font-label text-xs font-semibold cursor-pointer hover:opacity-95 transition-opacity"
              >
                Return to Studio
              </button>
              <button
                type="button"
                onClick={() => window.location.reload()}
                className="px-4 py-2 rounded-lg bg-surface-container-high text-on-surface font-label text-xs font-semibold cursor-pointer hover:bg-surface-variant transition-colors"
              >
                Reload Page
              </button>
            </div>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}

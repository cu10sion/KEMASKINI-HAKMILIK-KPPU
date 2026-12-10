import React from 'react';
import { AlertCircle, RotateCcw } from 'lucide-react';

interface ErrorBoundaryProps {
  children: React.ReactNode;
}

interface ErrorBoundaryState {
  hasError: boolean;
  errorMessage: string;
}

export class ErrorBoundary extends React.Component<ErrorBoundaryProps, ErrorBoundaryState> {
  constructor(props: ErrorBoundaryProps) {
    super(props);
    this.state = { hasError: false, errorMessage: '' };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      errorMessage: error.message || 'Ralat tidak dijangka telah berlaku.',
    };
  }

  componentDidCatch(error: Error, errorInfo: React.ErrorInfo): void {
    console.error('ErrorBoundary caught an error:', error, errorInfo);
  }

  render() {
    if (this.state.hasError) {
      let displayMessage = this.state.errorMessage;
      try {
        const parsed = JSON.parse(this.state.errorMessage) as {
          error?: string;
          operationType?: string;
          path?: string;
        };
        if (parsed && typeof parsed === 'object' && parsed.error) {
          displayMessage = `Ralat pangkalan data (${parsed.operationType || 'operasi'}${
            parsed.path ? ` · ${parsed.path}` : ''
          }): ${parsed.error}`;
        }
      } catch {
        // Not JSON
      }

      return (
        <div className="flex min-h-screen items-center justify-center bg-slate-50 px-4">
          <div className="w-full max-w-md rounded-2xl border border-slate-200 bg-white p-6 text-slate-900">
            <div className="flex items-start gap-3">
              <AlertCircle className="mt-0.5 h-5 w-5 shrink-0 text-red-600" />
              <div className="min-w-0">
                <h1 className="text-base font-semibold text-slate-900">
                  Berlaku Gangguan Aplikasi
                </h1>
                <p className="mt-1.5 break-words text-xs leading-relaxed text-slate-600">
                  {displayMessage}
                </p>
              </div>
            </div>
            <div className="mt-5 flex justify-end">
              <button
                type="button"
                onClick={() => window.location.reload()}
                className="inline-flex h-9 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800"
              >
                <RotateCcw className="h-3.5 w-3.5" />
                <span>Muat Semula</span>
              </button>
            </div>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}

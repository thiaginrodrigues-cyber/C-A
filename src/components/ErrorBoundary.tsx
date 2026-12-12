import React from 'react';

interface ErrorBoundaryState {
  hasError: boolean;
  message: string;
}

export class ErrorBoundary extends React.Component<
  { children: React.ReactNode },
  ErrorBoundaryState
> {
  constructor(props: { children: React.ReactNode }) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      message: error.message || 'Ocorreu um erro inesperado ao renderizar o painel.',
    };
  }

  override componentDidCatch(error: Error, info: React.ErrorInfo) {
    console.error('App ErrorBoundary caught:', error, info);
  }

  override render() {
    if (this.state.hasError) {
      return (
        <div className="flex min-h-screen items-center justify-center bg-[#050709] px-6 text-slate-100">
          <div className="max-w-md rounded-2xl border border-red-500/30 bg-[#0B0E14] p-6 text-center shadow-2xl">
            <h2 className="text-base font-semibold text-white">
              Não foi possível carregar o painel
            </h2>
            <p className="mt-2 text-xs leading-relaxed text-slate-400">
              {this.state.message}
            </p>
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="mt-5 rounded-full border border-white/35 bg-gradient-to-r from-[#E3B868] via-[#E5D3A8] to-[#98E2EC] px-5 py-2 text-xs font-semibold text-[#11151C] hover:brightness-105"
            >
              Recarregar página
            </button>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}

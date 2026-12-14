import React, { Component, ErrorInfo, ReactNode } from 'react';

interface Props {
  children: ReactNode;
}

interface State {
  hasError: boolean;
  error: Error | null;
  errorInfo: ErrorInfo | null;
}

export class ErrorBoundary extends Component<Props, State> {
  public state: State = {
    hasError: false,
    error: null,
    errorInfo: null
  };

  public static getDerivedStateFromError(error: Error): State {
    return { hasError: true, error, errorInfo: null };
  }

  public componentDidCatch(error: Error, errorInfo: ErrorInfo) {
    console.error("Uncaught error:", error, errorInfo);
    this.setState({ error, errorInfo });
  }

  public render() {
    if (this.state.hasError) {
      return (
        <div style={{ padding: '40px', background: '#0f172a', color: '#f8fafc', minHeight: '100vh', fontFamily: 'sans-serif' }}>
          <div style={{ maxWidth: '800px', margin: '0 auto', background: '#1e293b', border: '1px solid #334155', borderRadius: '12px', padding: '24px', boxShadow: '0 20px 25px -5px rgb(0 0 0 / 0.5)' }}>
            <h2 style={{ color: '#f43f5e', fontSize: '24px', marginBottom: '12px' }}>⚠️ Terjadi Kesalahan Render (Runtime Error)</h2>
            <p style={{ color: '#94a3b8', marginBottom: '16px' }}>Aplikasi mengalami kendala saat merender komponen. Hal ini sering disebabkan oleh data cache local/session yang usang.</p>
            <div style={{ background: '#0f172a', padding: '16px', borderRadius: '8px', color: '#fca5a5', fontFamily: 'monospace', fontSize: '13px', overflowX: 'auto', marginBottom: '20px', maxHeight: '200px' }}>
              {this.state.error && this.state.error.toString()}
              <br />
              {this.state.errorInfo && this.state.errorInfo.componentStack}
            </div>
            <button
              onClick={() => {
                localStorage.clear();
                sessionStorage.clear();
                window.location.href = '/';
              }}
              style={{ background: '#2563eb', color: 'white', border: 'none', padding: '10px 20px', borderRadius: '6px', fontWeight: 'bold', cursor: 'pointer' }}
            >
              Reset Cache & Muat Ulang Aplikasi
            </button>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}

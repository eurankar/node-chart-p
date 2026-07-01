import * as React from 'react';

/**
 * State interface for ErrorBoundary component
 */
interface IErrorBoundaryState {
  error: Error | undefined;
  errorInfo: React.ErrorInfo | undefined;
}

/**
 * ErrorBoundary component - catches errors in child components
 * Displays user-friendly error message and logs detailed error info to console
 */
export default class ErrorBoundary extends React.Component<
  React.PropsWithChildren<unknown>,
  IErrorBoundaryState
> {
  public constructor(props: React.PropsWithChildren<unknown>) {
    super(props);
    this.state = {
      error: undefined,
      errorInfo: undefined
    };
  }

  /**
   * Update state when error is caught
   */
  public static getDerivedStateFromError(error: Error): Partial<IErrorBoundaryState> {
    return { error };
  }

  /**
   * Log error details to console
   */
  public componentDidCatch(error: Error, errorInfo: React.ErrorInfo): void {
    this.setState({ errorInfo });
    console.error('Node chart component failed to render:', error, errorInfo);
  }

  public render(): React.ReactNode {
    const { error, errorInfo } = this.state;

    if (error) {
      return (
        <div
          style={{
            padding: '20px',
            backgroundColor: '#fde7e9',
            border: '1px solid #f1b0b7',
            borderRadius: '2px',
            fontFamily:
              "-apple-system, BlinkMacSystemFont, 'Segoe UI', 'Roboto', sans-serif"
          }}
          role="alert"
        >
          <h2
            style={{
              marginTop: 0,
              marginBottom: '12px',
              color: '#a4262c',
              fontSize: '16px',
              fontWeight: 600
            }}
          >
            Chart failed to render
          </h2>

          <div
            style={{
              fontWeight: 600,
              color: '#8a262c',
              marginBottom: '8px',
              fontSize: '14px'
            }}
          >
            {error.message}
          </div>

          {errorInfo?.componentStack && (
            <details
              style={{
                marginTop: '12px',
                cursor: 'pointer'
              }}
            >
              <summary
                style={{
                  fontWeight: 500,
                  color: '#605e5c',
                  marginBottom: '8px',
                  userSelect: 'none'
                }}
              >
                Technical details
              </summary>
              <pre
                style={{
                  whiteSpace: 'pre-wrap',
                  wordWrap: 'break-word',
                  backgroundColor: 'rgba(0, 0, 0, 0.04)',
                  padding: '8px',
                  borderRadius: '2px',
                  fontSize: '12px',
                  color: '#605e5c',
                  margin: '8px 0 0 0',
                  overflow: 'auto'
                }}
              >
                {errorInfo.componentStack}
              </pre>
            </details>
          )}

          <div
            style={{
              marginTop: '12px',
              fontSize: '13px',
              color: '#605e5c'
            }}
          >
            Please check the browser console for more details and contact your administrator if the
            problem persists.
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}

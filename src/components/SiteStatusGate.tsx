import { useCallback, useEffect, useState, type ReactNode } from 'react';
import { Loader2, RefreshCw } from 'lucide-react';
import { AdminPanel } from './AdminPanel';
import { MaintenancePage } from './MaintenancePage';

interface SiteStatusGateProps {
  children: ReactNode;
}

function isAdminPath(pathname: string): boolean {
  return pathname === '/admin' || pathname.startsWith('/admin/');
}

export function SiteStatusGate({ children }: SiteStatusGateProps) {
  const [pathname] = useState(() =>
    typeof window !== 'undefined' ? window.location.pathname : '/',
  );
  const adminRoute = isAdminPath(pathname);

  const [status, setStatus] = useState<'loading' | 'online' | 'offline' | 'error'>(
    adminRoute ? 'online' : 'loading',
  );
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  const checkSiteStatus = useCallback(async () => {
    if (adminRoute) return;

    try {
      const response = await fetch('/api/site-status', {
        method: 'GET',
        cache: 'no-store',
      });
      const data = (await response.json()) as {
        isOnline?: boolean;
        error?: string;
      };

      if (!response.ok || typeof data.isOnline !== 'boolean') {
        throw new Error(data.error || 'Unable to verify website status.');
      }

      setStatus(data.isOnline ? 'online' : 'offline');
      setErrorMessage(null);
    } catch (err) {
      setStatus('error');
      setErrorMessage(
        err instanceof Error ? err.message : 'Unable to verify website status.',
      );
    }
  }, [adminRoute]);

  useEffect(() => {
    if (adminRoute) return;
    void checkSiteStatus();

    const handleVisibilityOrFocus = () => {
      if (document.visibilityState === 'visible') {
        void checkSiteStatus();
      }
    };

    window.addEventListener('focus', handleVisibilityOrFocus);
    document.addEventListener('visibilitychange', handleVisibilityOrFocus);
    return () => {
      window.removeEventListener('focus', handleVisibilityOrFocus);
      document.removeEventListener('visibilitychange', handleVisibilityOrFocus);
    };
  }, [adminRoute, checkSiteStatus]);

  if (adminRoute) {
    return <AdminPanel />;
  }

  if (status === 'loading') {
    return (
      <div className="flex min-h-screen items-center justify-center bg-slate-50 px-4">
        <div className="flex items-center gap-3 rounded-xl border border-slate-200 bg-white px-5 py-3.5 shadow-sm">
          <Loader2 className="h-5 w-5 animate-spin text-indigo-600" />
          <span className="text-sm font-medium text-slate-600">Loading...</span>
        </div>
      </div>
    );
  }

  if (status === 'offline') {
    return <MaintenancePage />;
  }

  if (status === 'error') {
    return (
      <div className="flex min-h-screen items-center justify-center bg-slate-50 px-4">
        <div className="w-full max-w-md rounded-2xl border border-slate-200 bg-white p-6 text-center shadow-sm">
          <h1 className="text-lg font-bold text-slate-900">
            Service Status Unavailable
          </h1>
          <p className="mt-2 text-sm text-slate-600">
            {errorMessage || 'Unable to check website availability right now.'}
          </p>
          <button
            type="button"
            onClick={() => {
              setStatus('loading');
              void checkSiteStatus();
            }}
            className="mt-5 inline-flex items-center gap-2 rounded-xl bg-indigo-600 px-4 py-2 text-sm font-semibold text-white transition hover:bg-indigo-700"
          >
            <RefreshCw className="h-4 w-4" />
            Retry
          </button>
        </div>
      </div>
    );
  }

  return <>{children}</>;
}

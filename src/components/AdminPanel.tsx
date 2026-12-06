import { useCallback, useEffect, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  ExternalLink,
  Loader2,
  Lock,
  LogOut,
  Power,
  PowerOff,
  RefreshCw,
  ShieldCheck,
} from 'lucide-react';

interface SiteStatusResponse {
  isOnline: boolean;
  updatedAt?: string;
  updatedBy?: string;
  storage?: string;
  error?: string;
}

interface SessionResponse {
  authenticated: boolean;
  username?: string;
  error?: string;
}

interface NotificationState {
  type: 'success' | 'error';
  message: string;
}

export function AdminPanel() {
  const [checkingSession, setCheckingSession] = useState(true);
  const [authenticated, setAuthenticated] = useState(false);
  const [adminUsername, setAdminUsername] = useState<string>('admin');

  const [usernameInput, setUsernameInput] = useState('admin');
  const [passwordInput, setPasswordInput] = useState('');
  const [isLoggingIn, setIsLoggingIn] = useState(false);
  const [loginError, setLoginError] = useState<string | null>(null);

  const [isOnline, setIsOnline] = useState<boolean | null>(null);
  const [updatedAt, setUpdatedAt] = useState<string | null>(null);
  const [storageMode, setStorageMode] = useState<string | null>(null);
  const [isLoadingStatus, setIsLoadingStatus] = useState(false);
  const [isUpdatingStatus, setIsUpdatingStatus] = useState(false);

  const [pendingAction, setPendingAction] = useState<'on' | 'off' | null>(null);
  const [notification, setNotification] = useState<NotificationState | null>(null);

  const fetchSiteStatus = useCallback(async () => {
    setIsLoadingStatus(true);
    try {
      const res = await fetch('/api/site-status', {
        method: 'GET',
        cache: 'no-store',
      });
      const data = (await res.json()) as SiteStatusResponse;
      if (!res.ok) {
        throw new Error(data.error || 'Failed to load website status.');
      }
      setIsOnline(Boolean(data.isOnline));
      setUpdatedAt(data.updatedAt ?? null);
      setStorageMode(data.storage ?? null);
    } catch (err) {
      const msg =
        err instanceof Error ? err.message : 'Unable to fetch website status.';
      setNotification({ type: 'error', message: msg });
    } finally {
      setIsLoadingStatus(false);
    }
  }, []);

  const checkSession = useCallback(async () => {
    setCheckingSession(true);
    try {
      const res = await fetch('/api/admin/session', {
        method: 'GET',
        cache: 'no-store',
      });
      const data = (await res.json()) as SessionResponse;
      if (res.ok && data.authenticated) {
        setAuthenticated(true);
        if (data.username) {
          setAdminUsername(data.username);
        }
        await fetchSiteStatus();
      } else {
        setAuthenticated(false);
        if (!res.ok && data.error) {
          setLoginError(data.error);
        }
      }
    } catch {
      setAuthenticated(false);
      setLoginError('Unable to reach authentication server.');
    } finally {
      setCheckingSession(false);
    }
  }, [fetchSiteStatus]);

  useEffect(() => {
    void checkSession();
  }, [checkSession]);

  const handleLogin = async (e: FormEvent) => {
    e.preventDefault();
    setLoginError(null);
    setNotification(null);
    setIsLoggingIn(true);

    try {
      const res = await fetch('/api/admin/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          username: usernameInput,
          password: passwordInput,
        }),
      });
      const data = (await res.json()) as SessionResponse;
      if (!res.ok || !data.authenticated) {
        throw new Error(data.error || 'Invalid administrator credentials.');
      }

      setAuthenticated(true);
      setAdminUsername(data.username || usernameInput);
      setPasswordInput('');
      await fetchSiteStatus();
      setNotification({
        type: 'success',
        message: 'Signed in as administrator.',
      });
    } catch (err) {
      setLoginError(
        err instanceof Error ? err.message : 'Failed to sign in.',
      );
    } finally {
      setIsLoggingIn(false);
    }
  };

  const handleLogout = async () => {
    setNotification(null);
    try {
      await fetch('/api/admin/logout', { method: 'POST' });
    } finally {
      setAuthenticated(false);
      setIsOnline(null);
      setPendingAction(null);
    }
  };

  const handleConfirmToggle = async () => {
    if (!pendingAction) return;
    const targetOnline = pendingAction === 'on';
    setIsUpdatingStatus(true);
    setNotification(null);

    try {
      const res = await fetch('/api/admin/site-status', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ isOnline: targetOnline }),
      });
      const data = (await res.json()) as SiteStatusResponse;

      if (res.status === 401) {
        setAuthenticated(false);
        setPendingAction(null);
        setLoginError('Your session has expired. Please sign in again.');
        return;
      }

      if (!res.ok) {
        throw new Error(data.error || 'Failed to update website status.');
      }

      setIsOnline(Boolean(data.isOnline));
      setUpdatedAt(data.updatedAt ?? new Date().toISOString());
      setStorageMode(data.storage ?? storageMode);
      setPendingAction(null);
      setNotification({
        type: 'success',
        message: data.isOnline
          ? 'Website is now ONLINE. All visitors can access the website.'
          : 'Website is now OFFLINE / MAINTENANCE MODE. Visitors see the maintenance page.',
      });
    } catch (err) {
      setNotification({
        type: 'error',
        message:
          err instanceof Error
            ? err.message
            : 'Failed to update website status.',
      });
      setPendingAction(null);
    } finally {
      setIsUpdatingStatus(false);
    }
  };

  if (checkingSession) {
    return (
      <div className="flex min-h-screen items-center justify-center bg-slate-50 px-4">
        <div className="flex items-center gap-3 rounded-xl border border-slate-200 bg-white px-6 py-4 shadow-sm">
          <Loader2 className="h-5 w-5 animate-spin text-indigo-600" />
          <span className="text-sm font-medium text-slate-700">
            Verifying administrator session...
          </span>
        </div>
      </div>
    );
  }

  if (!authenticated) {
    return (
      <div className="flex min-h-screen items-center justify-center bg-gradient-to-br from-slate-50 via-white to-indigo-50/70 px-4 py-10">
        <div className="w-full max-w-md rounded-2xl border border-slate-200 bg-white p-6 shadow-xl shadow-slate-200/60 sm:p-8">
          <div className="mb-6 flex items-center gap-3">
            <div className="flex h-11 w-11 items-center justify-center rounded-xl bg-indigo-50 text-indigo-600 ring-1 ring-indigo-100">
              <Lock className="h-5 w-5" />
            </div>
            <div>
              <h1 className="text-lg font-bold text-slate-900">
                Admin Control Panel
              </h1>
              <p className="text-xs text-slate-500">
                Sign in to manage website availability
              </p>
            </div>
          </div>

          {loginError && (
            <div
              role="alert"
              className="mb-4 flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50 px-3.5 py-3 text-sm text-red-800"
            >
              <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" />
              <span>{loginError}</span>
            </div>
          )}

          <form onSubmit={(e) => void handleLogin(e)} className="space-y-4">
            <div>
              <label
                htmlFor="admin-username"
                className="mb-1.5 block text-xs font-semibold tracking-wide text-slate-700 uppercase"
              >
                Username
              </label>
              <input
                id="admin-username"
                type="text"
                autoComplete="username"
                required
                value={usernameInput}
                onChange={(e) => setUsernameInput(e.target.value)}
                className="w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 outline-none transition focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20"
                placeholder="admin"
              />
            </div>

            <div>
              <label
                htmlFor="admin-password"
                className="mb-1.5 block text-xs font-semibold tracking-wide text-slate-700 uppercase"
              >
                Password
              </label>
              <input
                id="admin-password"
                type="password"
                autoComplete="current-password"
                required
                value={passwordInput}
                onChange={(e) => setPasswordInput(e.target.value)}
                className="w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 outline-none transition focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20"
                placeholder="Enter administrator password"
              />
            </div>

            <button
              type="submit"
              disabled={isLoggingIn}
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white shadow-sm transition hover:bg-indigo-700 disabled:cursor-not-allowed disabled:opacity-60"
            >
              {isLoggingIn ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  Signing in...
                </>
              ) : (
                <>
                  <ShieldCheck className="h-4 w-4" />
                  Sign In to Admin Panel
                </>
              )}
            </button>
          </form>

          <div className="mt-6 border-t border-slate-100 pt-4 text-center">
            <a
              href="/"
              className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-500 hover:text-slate-800"
            >
              Return to Website
              <ExternalLink className="h-3.5 w-3.5" />
            </a>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-50 via-white to-indigo-50/50 px-4 py-8 sm:px-6 sm:py-12">
      <div className="mx-auto max-w-2xl">
        {/* Header Bar */}
        <header className="mb-6 flex flex-col gap-3 rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:flex-row sm:items-center sm:justify-between">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-indigo-600 text-white">
              <ShieldCheck className="h-5 w-5" />
            </div>
            <div>
              <h1 className="text-lg font-bold text-slate-900">
                Website ON/OFF Control Panel
              </h1>
              <p className="text-xs text-slate-500">
                Signed in as <span className="font-semibold text-slate-700">{adminUsername}</span>
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <a
              href="/"
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 transition hover:bg-slate-50"
            >
              View Website
              <ExternalLink className="h-3.5 w-3.5" />
            </a>
            <button
              type="button"
              onClick={() => void handleLogout()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 transition hover:bg-slate-50"
            >
              <LogOut className="h-3.5 w-3.5" />
              Sign Out
            </button>
          </div>
        </header>

        {/* Notifications */}
        {notification && (
          <div
            role="status"
            className={`mb-6 flex items-start gap-2.5 rounded-2xl border px-4 py-3.5 text-sm shadow-sm ${
              notification.type === 'success'
                ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
                : 'border-red-200 bg-red-50 text-red-900'
            }`}
          >
            {notification.type === 'success' ? (
              <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" />
            ) : (
              <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" />
            )}
            <span className="font-medium">{notification.message}</span>
          </div>
        )}

        {/* Main Control Card */}
        <section className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm sm:p-8">
          <div className="flex flex-col gap-3 border-b border-slate-100 pb-6 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <p className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
                Current Website Status
              </p>
              <div className="mt-2 flex items-center gap-2.5">
                {isOnline === null ? (
                  <span className="inline-flex items-center gap-2 rounded-full border border-slate-200 bg-slate-100 px-4 py-1.5 text-sm font-bold text-slate-600">
                    <Loader2 className="h-4 w-4 animate-spin" />
                    Loading status...
                  </span>
                ) : isOnline ? (
                  <span
                    data-testid="status-badge"
                    className="inline-flex items-center gap-2 rounded-full border border-emerald-200 bg-emerald-50 px-4 py-1.5 text-sm font-bold text-emerald-800"
                  >
                    <span aria-hidden="true">🟢</span>
                    ONLINE
                  </span>
                ) : (
                  <span
                    data-testid="status-badge"
                    className="inline-flex items-center gap-2 rounded-full border border-red-200 bg-red-50 px-4 py-1.5 text-sm font-bold text-red-800"
                  >
                    <span aria-hidden="true">🔴</span>
                    OFFLINE / MAINTENANCE MODE
                  </span>
                )}
              </div>
            </div>

            <button
              type="button"
              onClick={() => void fetchSiteStatus()}
              disabled={isLoadingStatus}
              className="inline-flex items-center justify-center gap-1.5 self-start rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2 text-xs font-semibold text-slate-700 transition hover:bg-slate-100 disabled:opacity-60"
            >
              <RefreshCw
                className={`h-3.5 w-3.5 ${isLoadingStatus ? 'animate-spin' : ''}`}
              />
              Refresh Status
            </button>
          </div>

          {/* Action Buttons */}
          <div className="mt-6 grid grid-cols-1 gap-4 sm:grid-cols-2">
            <button
              type="button"
              disabled={isOnline === true || isOnline === null || isUpdatingStatus}
              onClick={() => setPendingAction('on')}
              className="flex items-center justify-center gap-2.5 rounded-xl bg-emerald-600 px-5 py-4 text-sm font-bold text-white shadow-sm transition hover:bg-emerald-700 disabled:cursor-not-allowed disabled:bg-emerald-600/40"
            >
              <Power className="h-5 w-5" />
              TURN ON WEBSITE
            </button>

            <button
              type="button"
              disabled={isOnline === false || isOnline === null || isUpdatingStatus}
              onClick={() => setPendingAction('off')}
              className="flex items-center justify-center gap-2.5 rounded-xl bg-red-600 px-5 py-4 text-sm font-bold text-white shadow-sm transition hover:bg-red-700 disabled:cursor-not-allowed disabled:bg-red-600/40"
            >
              <PowerOff className="h-5 w-5" />
              TURN OFF WEBSITE
            </button>
          </div>

          <div className="mt-6 rounded-xl border border-slate-100 bg-slate-50/80 p-4 text-xs text-slate-600">
            <p className="font-semibold text-slate-700">How this works:</p>
            <ul className="mt-1.5 list-disc space-y-1 pl-4">
              <li>
                <strong>TURN OFF WEBSITE</strong> immediately activates maintenance mode for all visitors across every page.
              </li>
              <li>
                <strong>TURN ON WEBSITE</strong> immediately restores normal website access for all visitors.
              </li>
              <li>
                This admin panel (<code className="rounded bg-slate-200/70 px-1 py-0.5">/admin</code>) remains accessible even when the website is offline.
              </li>
            </ul>
            {(updatedAt || storageMode) && (
              <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border-t border-slate-200/80 pt-2.5 text-[11px] text-slate-500">
                {updatedAt && (
                  <span>
                    Last updated: {new Date(updatedAt).toLocaleString()}
                  </span>
                )}
                {storageMode && (
                  <span>
                    Storage: <strong className="text-slate-700">{storageMode}</strong>
                  </span>
                )}
              </div>
            )}
          </div>
        </section>
      </div>

      {/* Confirmation Popup Modal */}
      {pendingAction !== null && (
        <div
          role="dialog"
          aria-modal="true"
          aria-labelledby="confirm-modal-title"
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-xs"
        >
          <div className="w-full max-w-md rounded-2xl border border-slate-200 bg-white p-6 shadow-2xl">
            <h2
              id="confirm-modal-title"
              className="text-lg font-bold text-slate-900"
            >
              {pendingAction === 'off'
                ? 'Turn OFF Website?'
                : 'Turn ON Website?'}
            </h2>
            <p className="mt-2 text-sm leading-relaxed text-slate-600">
              {pendingAction === 'off'
                ? 'Are you sure you want to activate Maintenance Mode? All normal visitors will immediately see the maintenance page and will be blocked from accessing the website.'
                : 'Are you sure you want to bring the website back ONLINE? All normal visitors will immediately regain full access to the website.'}
            </p>

            <div className="mt-6 flex flex-col-reverse gap-2.5 sm:flex-row sm:justify-end">
              <button
                type="button"
                disabled={isUpdatingStatus}
                onClick={() => setPendingAction(null)}
                className="rounded-xl border border-slate-200 bg-white px-4 py-2.5 text-sm font-semibold text-slate-700 transition hover:bg-slate-50 disabled:opacity-60"
              >
                Cancel
              </button>
              <button
                type="button"
                disabled={isUpdatingStatus}
                onClick={() => void handleConfirmToggle()}
                className={`inline-flex items-center justify-center gap-2 rounded-xl px-4 py-2.5 text-sm font-semibold text-white transition disabled:opacity-60 ${
                  pendingAction === 'off'
                    ? 'bg-red-600 hover:bg-red-700'
                    : 'bg-emerald-600 hover:bg-emerald-700'
                }`}
              >
                {isUpdatingStatus && <Loader2 className="h-4 w-4 animate-spin" />}
                {pendingAction === 'off'
                  ? 'Confirm Turn OFF'
                  : 'Confirm Turn ON'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

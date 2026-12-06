import { Wrench } from 'lucide-react';

export function MaintenancePage() {
  return (
    <div className="flex min-h-screen items-center justify-center bg-gradient-to-br from-slate-50 via-white to-indigo-50/70 px-4 py-10">
      <main
        role="main"
        className="w-full max-w-lg rounded-2xl border border-slate-200/90 bg-white p-8 text-center shadow-xl shadow-slate-200/60 sm:p-10"
      >
        <div className="mx-auto mb-5 flex h-14 w-14 items-center justify-center rounded-2xl bg-red-50 text-red-600 ring-1 ring-red-100">
          <Wrench className="h-7 w-7" aria-hidden="true" />
        </div>

        <div className="mb-4 inline-flex items-center gap-2 rounded-full border border-red-200 bg-red-50 px-3.5 py-1 text-xs font-bold tracking-wider text-red-700 uppercase">
          <span className="h-2 w-2 rounded-full bg-red-600" aria-hidden="true" />
          Maintenance Mode
        </div>

        <h1 className="text-2xl font-extrabold tracking-tight text-slate-900 sm:text-3xl">
          We&apos;ll Be Back Soon
        </h1>

        <p className="mt-4 text-base leading-relaxed text-slate-600">
          We are currently performing scheduled maintenance. Our website will be
          back shortly. Thank you for your patience.
        </p>
      </main>
    </div>
  );
}

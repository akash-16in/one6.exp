import { useState, type FormEvent } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileBadge2,
  Loader2,
  RotateCcw,
  Sparkles,
  User,
  Hash,
} from 'lucide-react';
import { downloadDocxBytes } from '../lib/docxActivityReport';
import {
  fillCoverPageDocx,
  loadOriginalCoverPageBytes,
  validateCoverPageInputs,
  type CoverPageFieldErrors,
  type CoverPageRawInputs,
  type FilledCoverPageResult,
} from '../lib/coverPageDocx';

function createEmptyInputs(): CoverPageRawInputs {
  return {
    studentName: '',
    usn: '',
  };
}

export function EditCoverPageSection() {
  const [rawInputs, setRawInputs] = useState<CoverPageRawInputs>(createEmptyInputs);
  const [fieldErrors, setFieldErrors] = useState<CoverPageFieldErrors>({});
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [statusMessage, setStatusMessage] = useState<string | null>(null);

  const [isGenerating, setIsGenerating] = useState(false);
  const [generatedResult, setGeneratedResult] = useState<FilledCoverPageResult | null>(null);

  const handleFieldChange = (field: keyof CoverPageRawInputs, value: string) => {
    setRawInputs((prev) => ({ ...prev, [field]: value }));
    setFieldErrors((prev) => {
      if (!prev[field]) return prev;
      const next = { ...prev };
      delete next[field];
      return next;
    });
    setGeneratedResult(null);
    setErrorMessage(null);
    setStatusMessage(null);
  };

  const handleGenerate = async (e?: FormEvent) => {
    e?.preventDefault();
    setErrorMessage(null);
    setStatusMessage(null);

    const validation = validateCoverPageInputs(rawInputs);
    if (!validation.valid || !validation.values) {
      setFieldErrors(validation.errors);
      setErrorMessage('Please enter both Student Name and USN to generate the cover page.');
      return;
    }

    setFieldErrors({});
    setIsGenerating(true);
    try {
      const originalBytes = await loadOriginalCoverPageBytes();
      const result = await fillCoverPageDocx(originalBytes, validation.values);
      setGeneratedResult(result);
      setStatusMessage(
        `Cover page generated for ${result.studentName} (${result.usn}). Ready to download as ${result.filename}.`,
      );
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Failed to generate the cover page DOCX.',
      );
    } finally {
      setIsGenerating(false);
    }
  };

  const handleDownload = () => {
    if (!generatedResult) return;
    downloadDocxBytes(generatedResult.bytes, generatedResult.filename);
  };

  const handleReset = () => {
    setRawInputs(createEmptyInputs());
    setFieldErrors({});
    setGeneratedResult(null);
    setErrorMessage(null);
    setStatusMessage(null);
  };

  return (
    <section
      id="step-edit-cover-page"
      aria-label="Edit Cover Page"
      className="saas-card scroll-mt-24 p-5 sm:p-6"
    >
      {/* Header Row */}
      <div className="flex flex-col justify-between gap-4 border-b border-slate-100 pb-4 sm:flex-row sm:items-center">
        <div className="flex items-start gap-3.5 sm:items-center">
          <div className="flex h-12 w-12 shrink-0 items-center justify-center rounded-2xl bg-gradient-to-br from-indigo-600 to-purple-600 text-white shadow-md shadow-indigo-200/80">
            <FileBadge2 className="h-5.5 w-5.5" />
          </div>
          <div>
            <span className="mb-1 inline-flex items-center rounded-md border border-indigo-200 bg-indigo-50 px-2 py-0.5 text-[10px] font-bold tracking-wider text-indigo-700 uppercase">
              Cover Page • Reference 99.docx
            </span>
            <h2 className="text-base font-extrabold text-slate-900 sm:text-lg">
              Edit Cover Page
            </h2>
            <p className="mt-0.5 text-xs text-slate-500 sm:text-sm">
              Enter your Student Name and USN to update the official cover page while preserving all original formatting.
            </p>
          </div>
        </div>
      </div>

      {/* Form & Status */}
      <form onSubmit={(e) => void handleGenerate(e)} noValidate className="mt-5 space-y-5">
        {errorMessage && (
          <div
            role="alert"
            className="flex items-start gap-2.5 rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-xs font-medium text-rose-800 sm:text-sm animate-fade-in"
          >
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-rose-600" />
            <span>{errorMessage}</span>
          </div>
        )}

        {statusMessage && (
          <div
            role="status"
            className="flex items-start gap-2.5 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-xs font-medium text-emerald-800 sm:text-sm animate-fade-in"
          >
            <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" />
            <span>{statusMessage}</span>
          </div>
        )}

        <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
          {/* Student Name */}
          <div className="space-y-1.5">
            <label
              htmlFor="cover-page-student-name"
              className="flex items-center gap-1.5 text-xs font-semibold text-slate-800 sm:text-sm"
            >
              <User className="h-3.5 w-3.5 text-indigo-600" />
              <span>Student Name</span>
              <span className="text-rose-500" aria-hidden="true">*</span>
            </label>
            <input
              id="cover-page-student-name"
              type="text"
              autoComplete="name"
              placeholder="Enter your full name"
              value={rawInputs.studentName}
              onChange={(e) => handleFieldChange('studentName', e.target.value)}
              aria-invalid={Boolean(fieldErrors.studentName)}
              aria-describedby={fieldErrors.studentName ? 'cover-page-student-name-error' : undefined}
              className={`w-full rounded-xl border px-3.5 py-2.5 text-sm font-medium text-slate-900 placeholder:text-slate-400 outline-none transition-colors ${
                fieldErrors.studentName
                  ? 'border-rose-400 bg-rose-50/40 focus:border-rose-500 focus:ring-2 focus:ring-rose-200'
                  : 'border-slate-200 bg-slate-50/60 focus:border-indigo-400 focus:bg-white focus:ring-2 focus:ring-indigo-100'
              }`}
            />
            {fieldErrors.studentName && (
              <p
                id="cover-page-student-name-error"
                className="text-xs font-medium text-rose-600"
              >
                {fieldErrors.studentName}
              </p>
            )}
          </div>

          {/* USN */}
          <div className="space-y-1.5">
            <label
              htmlFor="cover-page-usn"
              className="flex items-center gap-1.5 text-xs font-semibold text-slate-800 sm:text-sm"
            >
              <Hash className="h-3.5 w-3.5 text-indigo-600" />
              <span>USN</span>
              <span className="text-rose-500" aria-hidden="true">*</span>
            </label>
            <input
              id="cover-page-usn"
              type="text"
              placeholder="Enter your USN"
              value={rawInputs.usn}
              onChange={(e) => handleFieldChange('usn', e.target.value)}
              aria-invalid={Boolean(fieldErrors.usn)}
              aria-describedby={fieldErrors.usn ? 'cover-page-usn-error' : undefined}
              className={`w-full rounded-xl border px-3.5 py-2.5 text-sm font-medium text-slate-900 placeholder:text-slate-400 outline-none transition-colors ${
                fieldErrors.usn
                  ? 'border-rose-400 bg-rose-50/40 focus:border-rose-500 focus:ring-2 focus:ring-rose-200'
                  : 'border-slate-200 bg-slate-50/60 focus:border-indigo-400 focus:bg-white focus:ring-2 focus:ring-indigo-100'
              }`}
            />
            {fieldErrors.usn && (
              <p
                id="cover-page-usn-error"
                className="text-xs font-medium text-rose-600"
              >
                {fieldErrors.usn}
              </p>
            )}
          </div>
        </div>

        {/* Action Buttons */}
        <div className="flex flex-col gap-3 pt-1 sm:flex-row sm:items-center sm:justify-between">
          <div className="flex flex-wrap items-center gap-2.5">
            <button
              type="submit"
              disabled={isGenerating}
              className="inline-flex items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-indigo-600 to-purple-600 px-5 py-2.5 text-sm font-semibold text-white shadow-sm shadow-indigo-200/70 transition-all hover:from-indigo-700 hover:to-purple-700 hover:shadow-md active:scale-[0.99] disabled:cursor-not-allowed disabled:opacity-50"
            >
              {isGenerating ? (
                <Loader2 className="h-4 w-4 animate-spin" />
              ) : (
                <Sparkles className="h-4 w-4" />
              )}
              <span>Generate Cover Page</span>
            </button>

            {generatedResult && (
              <button
                type="button"
                onClick={handleDownload}
                className="inline-flex items-center justify-center gap-2 rounded-xl bg-emerald-600 px-5 py-2.5 text-sm font-semibold text-white shadow-sm shadow-emerald-200/70 transition-all hover:bg-emerald-700 hover:shadow-md active:scale-[0.99]"
              >
                <Download className="h-4 w-4" />
                <span>Download Cover Page</span>
              </button>
            )}
          </div>

          <button
            type="button"
            onClick={handleReset}
            disabled={isGenerating}
            className="inline-flex items-center justify-center gap-1.5 rounded-xl border border-slate-200 bg-white px-4 py-2.5 text-xs font-semibold text-slate-600 transition-colors hover:bg-slate-50 disabled:opacity-50 sm:text-sm"
          >
            <RotateCcw className="h-3.5 w-3.5" />
            <span>Reset</span>
          </button>
        </div>
      </form>
    </section>
  );
}

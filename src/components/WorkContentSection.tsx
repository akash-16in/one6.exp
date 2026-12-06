import { useMemo, useState, type KeyboardEvent } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  ClipboardList,
  Download,
  FileSpreadsheet,
  Loader2,
  RotateCcw,
  Sparkles,
} from 'lucide-react';
import { downloadDocxBytes } from '../lib/docxActivityReport';
import {
  COMPLETED_WORK_CONTENT_FILENAME,
  ORIGINAL_WORK_CONTENT_FILENAME,
  WORK_CONTENT_ACTIVITIES,
  fillWorkContentDocx,
  formatHoursValue,
  loadOriginalWorkContentBytes,
  validateWorkContentInputs,
  type FilledWorkContentResult,
  type WorkContentActivityId,
  type WorkContentErrors,
  type WorkContentRawInputs,
} from '../lib/workContentDocx';

function createEmptyInputs(): WorkContentRawInputs {
  return {
    swachh_bharat: '',
    appropriate_technology: '',
    helping_students: '',
    digital_transaction: '',
    food_preservation: '',
  };
}

export function WorkContentSection() {
  const [isOpen, setIsOpen] = useState(false);
  const [isEntryOpen, setIsEntryOpen] = useState(false);

  const [rawInputs, setRawInputs] = useState<WorkContentRawInputs>(createEmptyInputs);
  const [fieldErrors, setFieldErrors] = useState<WorkContentErrors>({});
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [statusMessage, setStatusMessage] = useState<string | null>(null);

  const [isDownloadingOriginal, setIsDownloadingOriginal] = useState(false);
  const [isGenerating, setIsGenerating] = useState(false);
  const [generatedResult, setGeneratedResult] = useState<FilledWorkContentResult | null>(null);

  const liveValidation = useMemo(
    () => validateWorkContentInputs(rawInputs),
    [rawInputs],
  );

  const handleToggleOpen = () => {
    setIsOpen((prev) => !prev);
    setErrorMessage(null);
  };

  const handleDownloadOriginal = async () => {
    setErrorMessage(null);
    setStatusMessage(null);
    setIsDownloadingOriginal(true);
    try {
      const bytes = await loadOriginalWorkContentBytes();
      downloadDocxBytes(bytes, ORIGINAL_WORK_CONTENT_FILENAME);
      setStatusMessage(
        `Downloaded original reference document (${ORIGINAL_WORK_CONTENT_FILENAME}).`,
      );
    } catch (err) {
      setErrorMessage(
        err instanceof Error
          ? err.message
          : 'Failed to download the original Work Content document.',
      );
    } finally {
      setIsDownloadingOriginal(false);
    }
  };

  const handleInputChange = (id: WorkContentActivityId, value: string) => {
    setRawInputs((prev) => ({ ...prev, [id]: value }));
    setFieldErrors((prev) => {
      if (!prev[id]) return prev;
      const next = { ...prev };
      delete next[id];
      return next;
    });
    setGeneratedResult(null);
    setErrorMessage(null);
    setStatusMessage(null);
  };

  const handleKeyDownNumeric = (e: KeyboardEvent<HTMLInputElement>) => {
    if (e.key === '-' || e.key === '+' || e.key === 'e' || e.key === 'E') {
      e.preventDefault();
    }
  };

  const handleGenerateDocx = async () => {
    setErrorMessage(null);
    setStatusMessage(null);

    const validation = validateWorkContentInputs(rawInputs);
    if (!validation.valid || !validation.values) {
      setFieldErrors(validation.errors);
      setErrorMessage('Please enter valid non-negative hours for all five activities.');
      return;
    }

    setFieldErrors({});
    setIsGenerating(true);
    try {
      const originalBytes = await loadOriginalWorkContentBytes();
      const result = await fillWorkContentDocx(originalBytes, validation.values);
      setGeneratedResult(result);
      setStatusMessage(
        `Work Content DOCX generated successfully. Total = ${formatHoursValue(result.total)} Hours.`,
      );
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Failed to generate Work Content DOCX.',
      );
    } finally {
      setIsGenerating(false);
    }
  };

  const handleDownloadCompleted = () => {
    if (!generatedResult) return;
    downloadDocxBytes(generatedResult.bytes, COMPLETED_WORK_CONTENT_FILENAME);
  };

  const handleResetForm = () => {
    setRawInputs(createEmptyInputs());
    setFieldErrors({});
    setGeneratedResult(null);
    setErrorMessage(null);
    setStatusMessage(null);
  };

  return (
    <section
      id="step-work-content"
      aria-label="Work Content"
      className="scroll-mt-24 rounded-2xl border-2 border-red-400 bg-gradient-to-br from-white via-red-50/35 to-rose-50/45 p-5 shadow-sm shadow-red-100/80 transition-all sm:p-6"
    >
      {/* Header Row */}
      <div className="flex flex-col justify-between gap-4 sm:flex-row sm:items-center">
        <div className="flex items-start gap-3.5 sm:items-center">
          <div className="flex h-12 w-12 shrink-0 items-center justify-center rounded-2xl bg-gradient-to-br from-red-600 to-rose-600 text-white shadow-md shadow-red-200/80">
            <ClipboardList className="h-5.5 w-5.5" />
          </div>
          <div>
            <span className="mb-1 inline-flex items-center rounded-md border border-red-300 bg-red-100 px-2 py-0.5 text-[10px] font-bold tracking-wider text-red-700 uppercase">
              Work Content • Highlighted
            </span>
            <h2 className="text-base font-extrabold text-red-700 sm:text-lg">
              Work Content
            </h2>
            <p className="mt-0.5 text-xs text-slate-600 sm:text-sm">
              Download the original Work Content DOCX or enter activity hours to auto-fill and calculate total hours.
            </p>
          </div>
        </div>

        <button
          type="button"
          onClick={handleToggleOpen}
          aria-expanded={isOpen}
          className="inline-flex shrink-0 items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-red-600 to-rose-600 px-5 py-2.5 text-xs font-semibold text-white shadow-sm shadow-red-200/70 transition-all duration-150 hover:-translate-y-0.5 hover:from-red-700 hover:to-rose-700 hover:shadow-md active:translate-y-0 sm:text-sm"
        >
          <span>{isOpen ? 'Close Work Content' : 'Open Work Content'}</span>
          {isOpen ? <ChevronUp className="h-4 w-4" /> : <ChevronDown className="h-4 w-4" />}
        </button>
      </div>

      {/* Opened Feature Interface */}
      {isOpen && (
        <div className="mt-5 space-y-5 border-t border-red-200/80 pt-5 animate-fade-in">
          {/* Two Separate Option Buttons */}
          <div className="flex flex-col gap-3 sm:flex-row">
            <button
              type="button"
              disabled={isDownloadingOriginal}
              onClick={() => void handleDownloadOriginal()}
              className="inline-flex flex-1 items-center justify-center gap-2 rounded-xl border border-red-300 bg-white px-5 py-3 text-sm font-semibold text-red-700 shadow-2xs transition-all hover:bg-red-50 active:scale-[0.99] disabled:cursor-not-allowed disabled:opacity-50"
            >
              {isDownloadingOriginal ? (
                <Loader2 className="h-4 w-4 animate-spin" />
              ) : (
                <Download className="h-4 w-4" />
              )}
              <span>Download Work Content</span>
            </button>

            <button
              type="button"
              onClick={() => {
                setIsEntryOpen(true);
                setErrorMessage(null);
              }}
              className={`inline-flex flex-1 items-center justify-center gap-2 rounded-xl px-5 py-3 text-sm font-semibold shadow-sm transition-all active:scale-[0.99] ${
                isEntryOpen
                  ? 'bg-red-700 text-white ring-2 ring-red-300 ring-offset-1'
                  : 'bg-gradient-to-r from-red-600 to-rose-600 text-white hover:from-red-700 hover:to-rose-700'
              }`}
            >
              <FileSpreadsheet className="h-4 w-4" />
              <span>Inbuilt Data Entry</span>
            </button>
          </div>

          {/* Alerts */}
          {errorMessage && (
            <div
              role="alert"
              className="flex items-start gap-2.5 rounded-xl border border-red-300 bg-red-50 px-4 py-3 text-xs font-medium text-red-800 sm:text-sm"
            >
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" />
              <span>{errorMessage}</span>
            </div>
          )}

          {statusMessage && (
            <div
              role="status"
              className="flex items-start gap-2.5 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-xs font-medium text-emerald-800 sm:text-sm"
            >
              <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" />
              <span>{statusMessage}</span>
            </div>
          )}

          {/* Inbuilt Data Entry Form */}
          {isEntryOpen && (
            <div className="rounded-2xl border border-red-200/90 bg-white p-4 shadow-2xs sm:p-5 space-y-4 animate-fade-in">
              <div className="flex flex-col justify-between gap-2 sm:flex-row sm:items-center">
                <div>
                  <h3 className="text-sm font-bold text-slate-900 sm:text-base">
                    Inbuilt Data Entry — Activity Hours
                  </h3>
                  <p className="text-xs text-slate-500">
                    Enter numerical hours for all five activities to automatically fill the reference DOCX.
                  </p>
                </div>
                {liveValidation.valid && liveValidation.total !== null && (
                  <span className="inline-flex w-fit items-center gap-1.5 rounded-full border border-red-200 bg-red-50 px-3 py-1 text-xs font-bold text-red-700">
                    Total: {formatHoursValue(liveValidation.total)} Hours
                  </span>
                )}
              </div>

              <div className="overflow-hidden rounded-xl border border-slate-200">
                <table className="w-full text-left text-sm">
                  <thead className="bg-red-50/70 text-xs font-bold uppercase tracking-wider text-red-800">
                    <tr>
                      <th className="w-16 px-3.5 py-2.5">Sl. No.</th>
                      <th className="px-3.5 py-2.5">Activity Name</th>
                      <th className="w-44 px-3.5 py-2.5">Hours</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 bg-white">
                    {WORK_CONTENT_ACTIVITIES.map((activity) => {
                      const err = fieldErrors[activity.id];
                      return (
                        <tr key={activity.id} className="hover:bg-slate-50/60">
                          <td className="px-3.5 py-3 text-xs font-semibold text-slate-500">
                            {activity.slNo}
                          </td>
                          <td className="px-3.5 py-3">
                            <label
                              htmlFor={`work-content-${activity.id}`}
                              className="block text-xs font-semibold text-slate-800 sm:text-sm"
                            >
                              {activity.label}
                            </label>
                            {err && (
                              <p className="mt-1 text-xs font-medium text-red-600">{err}</p>
                            )}
                          </td>
                          <td className="px-3.5 py-2.5">
                            <input
                              id={`work-content-${activity.id}`}
                              type="number"
                              inputMode="decimal"
                              min="0"
                              step="any"
                              placeholder="e.g. 5"
                              value={rawInputs[activity.id]}
                              onKeyDown={handleKeyDownNumeric}
                              onChange={(e) => handleInputChange(activity.id, e.target.value)}
                              aria-invalid={Boolean(err)}
                              className={`w-full rounded-lg border px-3 py-2 text-sm font-medium text-slate-900 outline-none transition-colors ${
                                err
                                  ? 'border-red-400 bg-red-50/40 focus:border-red-500 focus:ring-2 focus:ring-red-200'
                                  : 'border-slate-200 bg-slate-50/60 focus:border-red-400 focus:bg-white focus:ring-2 focus:ring-red-100'
                              }`}
                            />
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              {/* Action Buttons */}
              <div className="flex flex-col gap-3 pt-1 sm:flex-row sm:items-center sm:justify-between">
                <div className="flex flex-wrap items-center gap-2.5">
                  <button
                    type="button"
                    disabled={isGenerating}
                    onClick={() => void handleGenerateDocx()}
                    className="inline-flex items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-red-600 to-rose-600 px-5 py-2.5 text-sm font-semibold text-white shadow-sm shadow-red-200/70 transition-all hover:from-red-700 hover:to-rose-700 hover:shadow-md active:scale-[0.99] disabled:cursor-not-allowed disabled:opacity-50"
                  >
                    {isGenerating ? (
                      <Loader2 className="h-4 w-4 animate-spin" />
                    ) : (
                      <Sparkles className="h-4 w-4" />
                    )}
                    <span>Generate Work Content DOCX</span>
                  </button>

                  {generatedResult && (
                    <button
                      type="button"
                      onClick={handleDownloadCompleted}
                      className="inline-flex items-center justify-center gap-2 rounded-xl bg-emerald-600 px-5 py-2.5 text-sm font-semibold text-white shadow-sm shadow-emerald-200/70 transition-all hover:bg-emerald-700 hover:shadow-md active:scale-[0.99]"
                    >
                      <Download className="h-4 w-4" />
                      <span>Download Completed Work Content</span>
                    </button>
                  )}
                </div>

                <button
                  type="button"
                  onClick={handleResetForm}
                  disabled={isGenerating}
                  className="inline-flex items-center justify-center gap-1.5 rounded-xl border border-slate-200 bg-white px-4 py-2.5 text-xs font-semibold text-slate-600 transition-colors hover:bg-slate-50 disabled:opacity-50 sm:text-sm"
                >
                  <RotateCcw className="h-3.5 w-3.5" />
                  <span>Reset</span>
                </button>
              </div>
            </div>
          )}
        </div>
      )}
    </section>
  );
}

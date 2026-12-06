import { useEffect, useMemo, useRef, useState, type ChangeEvent, type DragEvent } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileCheck2,
  FileUp,
  FolderOpen,
  ImagePlus,
  Loader2,
  RotateCcw,
  Sparkles,
  Trash2,
  UploadCloud,
  UserCheck,
  X,
} from 'lucide-react';
import {
  REPORT_ACTIVITIES,
  analyzeDocxTemplate,
  downloadDocxBytes,
  generateCustomizedDocx,
  validateDocxTemplate,
  type ActivityPhotoInputs,
  type DocxTemplateAnalysis,
} from '../lib/docxActivityReport';
import {
  DEFAULT_MASTER_TEMPLATE_LABEL,
  REFERENCE_TEMPLATE_FILENAME,
  buildReferenceAicteTemplateBytes,
  buildReferenceAicteTemplateFile,
  migrateDocxForReportBuilder,
} from '../lib/referenceTemplate';
import { formatFileSize } from '../lib/pdfSeparator';

function createEmptyPhotos(): ActivityPhotoInputs {
  const initial: ActivityPhotoInputs = {};
  for (const act of REPORT_ACTIVITIES) {
    initial[act.id] = [null, null];
  }
  return initial;
}

const ACCEPTED_IMAGE_TYPES = ['image/jpeg', 'image/jpg', 'image/png'];

function isValidImageFile(file: File): boolean {
  const extOk = /\.(jpe?g|png)$/i.test(file.name);
  const mimeOk = ACCEPTED_IMAGE_TYPES.includes(file.type);
  return extOk || mimeOk;
}

interface PhotoSlotBoxProps {
  label: string;
  file: File | null;
  onSelect: (file: File) => void;
  onClear: () => void;
}

function PhotoSlotBox({ label, file, onSelect, onClear }: PhotoSlotBoxProps) {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [previewUrl, setPreviewUrl] = useState<string | null>(null);

  useEffect(() => {
    if (!file) {
      setPreviewUrl(null);
      return;
    }
    const url = URL.createObjectURL(file);
    setPreviewUrl(url);
    return () => URL.revokeObjectURL(url);
  }, [file]);

  const handleChange = (e: ChangeEvent<HTMLInputElement>) => {
    const selected = e.target.files?.[0];
    if (selected) {
      onSelect(selected);
    }
    e.target.value = '';
  };

  return (
    <div className="relative flex flex-col">
      <input
        ref={inputRef}
        type="file"
        accept=".jpg,.jpeg,.png,image/jpeg,image/png"
        onChange={handleChange}
        className="hidden"
      />

      {!file || !previewUrl ? (
        <button
          type="button"
          onClick={() => inputRef.current?.click()}
          className="group flex h-36 w-full flex-col items-center justify-center gap-2 rounded-xl border-2 border-dashed border-slate-200 bg-slate-50/70 p-3 text-center transition-all duration-200 hover:border-indigo-400 hover:bg-indigo-50/40 hover:shadow-xs"
        >
          <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-white text-indigo-500 shadow-xs ring-1 ring-slate-200/80 transition-transform duration-200 group-hover:scale-105 group-hover:text-indigo-600">
            <ImagePlus className="h-4.5 w-4.5" />
          </div>
          <span className="text-xs font-semibold text-slate-700">{label}</span>
          <span className="text-[11px] text-slate-400">JPG, JPEG or PNG</span>
        </button>
      ) : (
        <div className="group relative h-36 w-full overflow-hidden rounded-xl border border-indigo-200/90 bg-slate-100 shadow-xs">
          <img
            src={previewUrl}
            alt={label}
            className="h-full w-full object-cover transition-transform duration-300 group-hover:scale-105"
          />
          <div className="absolute inset-x-0 bottom-0 flex items-center justify-between bg-slate-900/75 px-2.5 py-1.5 text-[11px] text-white backdrop-blur-xs">
            <span className="truncate font-medium">{file.name}</span>
            <button
              type="button"
              onClick={onClear}
              className="ml-2 rounded-md p-0.5 text-slate-200 transition-colors hover:bg-white/20 hover:text-white"
              aria-label={`Remove ${label}`}
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

export function DocxActivityReportSection() {
  const [sourceFile, setSourceFile] = useState<File | null>(null);
  const [analysis, setAnalysis] = useState<DocxTemplateAnalysis | null>(null);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [isDragging, setIsDragging] = useState(false);

  const [studentName, setStudentName] = useState('');
  const [usn, setUsn] = useState('');
  const [photos, setPhotos] = useState<ActivityPhotoInputs>(() => createEmptyPhotos());

  const [isGenerating, setIsGenerating] = useState(false);
  const [isMigrating, setIsMigrating] = useState(false);
  const [migratingFileName, setMigratingFileName] = useState<string | null>(null);
  const [isDownloadingTemplate, setIsDownloadingTemplate] = useState(false);
  const [customMasterFile, setCustomMasterFile] = useState<File | null>(null);
  const [masterTemplateName, setMasterTemplateName] = useState<string>(
    DEFAULT_MASTER_TEMPLATE_LABEL,
  );
  const [error, setError] = useState<string | null>(null);
  const [successMsg, setSuccessMsg] = useState<string | null>(null);

  const docxInputRef = useRef<HTMLInputElement | null>(null);
  const masterDocxInputRef = useRef<HTMLInputElement | null>(null);

  const uploadedPhotoCount = useMemo(() => {
    let count = 0;
    for (const act of REPORT_ACTIVITIES) {
      const pair = photos[act.id];
      if (pair?.[0]) count += 1;
      if (pair?.[1]) count += 1;
    }
    return count;
  }, [photos]);

  const handleDocxSelected = async (file: File) => {
    setError(null);
    setSuccessMsg(null);
    setIsAnalyzing(true);
    try {
      const { analysis: result } = await analyzeDocxTemplate(file);
      setSourceFile(file);
      setAnalysis(result);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : 'Could not read the .docx template.',
      );
    } finally {
      setIsAnalyzing(false);
    }
  };

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) void handleDocxSelected(file);
  };

  const handlePhotoChange = (activityId: string, slotIdx: 0 | 1, file: File) => {
    setError(null);
    if (!isValidImageFile(file)) {
      setError('Please upload photographs in JPG, JPEG, or PNG format only.');
      return;
    }
    setPhotos((prev) => {
      const current = prev[activityId] ?? [null, null];
      const updated: [File | null, File | null] = [current[0], current[1]];
      updated[slotIdx] = file;
      return { ...prev, [activityId]: updated };
    });
  };

  const handlePhotoClear = (activityId: string, slotIdx: 0 | 1) => {
    setPhotos((prev) => {
      const current = prev[activityId] ?? [null, null];
      const updated: [File | null, File | null] = [current[0], current[1]];
      updated[slotIdx] = null;
      return { ...prev, [activityId]: updated };
    });
  };

  const handleReset = () => {
    setSourceFile(null);
    setAnalysis(null);
    setStudentName('');
    setUsn('');
    setPhotos(createEmptyPhotos());
    setCustomMasterFile(null);
    setMasterTemplateName(DEFAULT_MASTER_TEMPLATE_LABEL);
    setError(null);
    setSuccessMsg(null);
  };

  const handleInbuiltCreateReport = async () => {
    setError(null);
    setSuccessMsg(null);
    setIsMigrating(true);
    setMigratingFileName(REFERENCE_TEMPLATE_FILENAME);
    try {
      const inbuiltFile = await buildReferenceAicteTemplateFile();
      const result = await migrateDocxForReportBuilder(inbuiltFile, customMasterFile);
      setSourceFile(result.migratedFile);
      setAnalysis(result.analysis);
      setMasterTemplateName(result.masterTemplateName);
      setSuccessMsg(
        `Loaded inbuilt "${result.migratedFile.name}" into Report Builder (${result.preservedStats.pages} pages, ${result.preservedStats.tables} tables, ${result.preservedStats.images} images preserved) using ${result.masterTemplateName}.`,
      );
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : 'Failed to load the inbuilt reference .docx into Report Builder.',
      );
    } finally {
      setIsMigrating(false);
      setMigratingFileName(null);
    }
  };

  const handleSelectMasterDocx = async (file: File) => {
    setError(null);
    setSuccessMsg(null);
    setIsMigrating(true);
    setMigratingFileName(file.name);
    try {
      await validateDocxTemplate(file);
      setCustomMasterFile(file);
      setMasterTemplateName(file.name);
      setSuccessMsg(
        `Master DOCX updated to "${file.name}". Your uploaded report remains preserved in the Report Builder.`,
      );
    } catch (err) {
      setError(
        err instanceof Error ? err.message : 'Invalid Master .docx file selected.',
      );
    } finally {
      setIsMigrating(false);
      setMigratingFileName(null);
    }
  };

  const handleDownloadReferenceTemplate = async () => {
    setError(null);
    setSuccessMsg(null);
    setIsDownloadingTemplate(true);
    try {
      const bytes = await buildReferenceAicteTemplateBytes();
      downloadDocxBytes(bytes, REFERENCE_TEMPLATE_FILENAME);
      setSuccessMsg(
        `Downloaded "${REFERENCE_TEMPLATE_FILENAME}" (editable Microsoft Word AICTE Activity template).`,
      );
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : 'Failed to generate the Reference AICTE Activity Template.',
      );
    } finally {
      setIsDownloadingTemplate(false);
    }
  };

  const handleGenerate = async () => {
    if (!sourceFile || !analysis) return;
    setError(null);
    setSuccessMsg(null);

    if (!studentName.trim() || !usn.trim()) {
      setError('Please enter both Student Name and USN before generating the DOCX.');
      return;
    }

    if (uploadedPhotoCount < 10) {
      setError(
        `Please upload all 10 activity photographs (currently ${uploadedPhotoCount}/10 uploaded).`,
      );
      return;
    }

    setIsGenerating(true);
    try {
      const { docxBytes, outputFileName } = await generateCustomizedDocx({
        sourceFile,
        studentName,
        usn,
        photos,
        analysis,
      });
      downloadDocxBytes(docxBytes, outputFileName);
      setSuccessMsg(
        `Generated and downloaded "${outputFileName}" with Student Name, USN, and all 10 activity photographs inserted.`,
      );
    } catch (err) {
      setError(
        err instanceof Error ? err.message : 'Failed to generate customized DOCX.',
      );
    } finally {
      setIsGenerating(false);
    }
  };

  return (
    <section
      id="step-docx"
      aria-label="DOCX Activity Report Customization"
      className="saas-card scroll-mt-24 p-5 sm:p-7"
    >
      <input
        ref={docxInputRef}
        type="file"
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void handleDocxSelected(f);
          e.target.value = '';
        }}
        className="hidden"
        data-testid="activity-docx-input"
      />
      <input
        ref={masterDocxInputRef}
        type="file"
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void handleSelectMasterDocx(f);
          e.target.value = '';
        }}
        className="hidden"
        data-testid="master-docx-input"
      />

      {/* Header */}
      <div className="mb-6 flex flex-col justify-between gap-4 border-b border-slate-100 pb-5 lg:flex-row lg:items-center">
        <div className="flex items-start gap-3.5 sm:items-center">
          <div className="flex h-12 w-12 shrink-0 items-center justify-center rounded-2xl bg-gradient-to-br from-purple-600 to-indigo-600 text-white shadow-md shadow-indigo-200/70">
            <FileCheck2 className="h-6 w-6" />
          </div>
          <div>
            <div className="mb-1 flex flex-wrap items-center gap-2">
              <span className="inline-flex items-center rounded-md border border-purple-200/80 bg-purple-50 px-2 py-0.5 text-[10px] font-bold tracking-wider text-purple-700 uppercase">
                Step 1 • Report Builder
              </span>
              {analysis && (
                <span className="inline-flex items-center gap-1 rounded-md border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-[10px] font-semibold text-emerald-700">
                  <CheckCircle2 className="h-3 w-3" />
                  Template Ready
                </span>
              )}
            </div>
            <h2 className="text-lg font-bold text-slate-900 sm:text-xl">
              DOCX Activity Report Customizer &amp; Photo Inserter
            </h2>
            <p className="mt-0.5 text-xs text-slate-500 sm:text-sm">
              Upload your master <span className="font-mono text-slate-700">.docx</span> report, fill
              Student Name &amp; USN (initial 4 pages), and insert 10 activity photos while
              preserving original formatting.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            disabled={isMigrating || isAnalyzing}
            onClick={() => void handleInbuiltCreateReport()}
            className="inline-flex items-center justify-center gap-1.5 rounded-xl bg-gradient-to-r from-indigo-600 to-purple-600 px-4 py-2.5 text-xs font-semibold text-white shadow-sm shadow-indigo-200/60 transition-all duration-150 hover:-translate-y-0.5 hover:from-indigo-700 hover:to-purple-700 hover:shadow-md active:translate-y-0 disabled:cursor-not-allowed disabled:opacity-50"
          >
            {isMigrating ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <FileUp className="h-3.5 w-3.5" />
            )}
            Inbuilt DOC – Create Report
          </button>

          <button
            type="button"
            disabled={isDownloadingTemplate}
            onClick={() => void handleDownloadReferenceTemplate()}
            className="inline-flex items-center justify-center gap-1.5 rounded-xl border border-indigo-200/90 bg-indigo-50/70 px-3.5 py-2.5 text-xs font-semibold text-indigo-700 transition-all duration-150 hover:bg-indigo-100/80 disabled:cursor-not-allowed disabled:opacity-50"
          >
            {isDownloadingTemplate ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <Download className="h-3.5 w-3.5" />
            )}
            Download Reference AICTE Template
          </button>

          {analysis && (
            <button
              type="button"
              onClick={handleReset}
              className="inline-flex w-fit items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2.5 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              Reset Report
            </button>
          )}
        </div>
      </div>

      {error && (
        <div
          role="alert"
          className="mb-4 flex items-start gap-2.5 rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-sm text-rose-800"
        >
          <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-rose-600" />
          <span>{error}</span>
        </div>
      )}

      {successMsg && (
        <div
          role="status"
          className="mb-4 flex items-center gap-2.5 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm font-medium text-emerald-800"
        >
          <Sparkles className="h-4 w-4 shrink-0 text-emerald-600" />
          <span>{successMsg}</span>
        </div>
      )}

      {/* Upload Template Zone */}
      {isAnalyzing || isMigrating ? (
        <div className="flex items-center justify-center gap-3 rounded-xl border border-indigo-100 bg-indigo-50/40 py-10">
          <Loader2 className="h-5 w-5 animate-spin text-indigo-600" />
          <span className="text-sm font-medium text-slate-700">
            {isMigrating
              ? `Migrating "${migratingFileName ?? 'document.docx'}" into Report Builder (preserving layout & formatting)...`
              : 'Analyzing .docx template placeholders and reserved image slots...'}
          </span>
        </div>
      ) : !analysis || !sourceFile ? (
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={(e) => {
            e.preventDefault();
            setIsDragging(false);
          }}
          onDrop={handleDrop}
          onClick={() => docxInputRef.current?.click()}
          role="button"
          tabIndex={0}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') {
              e.preventDefault();
              docxInputRef.current?.click();
            }
          }}
          className={`flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed px-6 py-10 text-center transition-all ${
            isDragging
              ? 'border-purple-500 bg-purple-50/70'
              : 'border-slate-300 bg-slate-50/60 hover:border-purple-400 hover:bg-purple-50/30'
          }`}
        >
          <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-2xl bg-gradient-to-br from-purple-600 to-indigo-600 text-white shadow-sm">
            <UploadCloud className="h-6 w-6" />
          </div>
          <p className="text-sm font-semibold text-slate-900">
            Upload Master Activity Report (.docx)
          </p>
          <p className="mt-1 max-w-md text-xs text-slate-500">
            Supports ~31-page Word templates. Preserves all fonts, borders, tables, page breaks,
            headers, and footers.
          </p>
          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation();
              docxInputRef.current?.click();
            }}
            className="mt-4 rounded-xl bg-gradient-to-r from-purple-600 to-indigo-600 px-5 py-2 text-xs font-semibold text-white shadow-xs hover:from-purple-700 hover:to-indigo-700"
          >
            Browse Master DOCX
          </button>
        </div>
      ) : (
        <div className="space-y-6 animate-fade-in">
          {/* Template Summary Bar */}
          <div className="flex flex-col justify-between gap-3 rounded-xl border border-purple-100 bg-purple-50/50 p-4 sm:flex-row sm:items-center">
            <div className="flex items-center gap-3 min-w-0">
              <CheckCircle2 className="h-5 w-5 shrink-0 text-emerald-600" />
              <div className="min-w-0">
                <p className="truncate text-sm font-semibold text-slate-900">
                  {analysis.fileName}
                </p>
                <p className="text-xs text-slate-600">
                  {formatFileSize(analysis.fileSize)} • ~{analysis.estimatedPages} pages detected •{' '}
                  {analysis.namePlaceholderCount} NAME &amp; {analysis.usnPlaceholderCount} USN
                  placeholders found in initial 4 pages
                </p>
              </div>
            </div>
            <div className="flex shrink-0 items-center gap-2">
              <button
                type="button"
                onClick={() => docxInputRef.current?.click()}
                className="rounded-xl border border-slate-200 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                Replace DOCX
              </button>
              <button
                type="button"
                onClick={handleReset}
                className="inline-flex items-center gap-1 rounded-xl border border-rose-200 bg-white px-3 py-1.5 text-xs font-semibold text-rose-600 hover:bg-rose-50"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Remove
              </button>
            </div>
          </div>

          {/* Master Template Selection Bar */}
          <div className="flex flex-col justify-between gap-2.5 rounded-xl border border-indigo-100 bg-indigo-50/40 px-4 py-3 sm:flex-row sm:items-center">
            <div className="min-w-0 text-xs text-slate-700">
              <span className="font-semibold text-indigo-900">Master Template: </span>
              <span className="font-medium text-slate-800">{masterTemplateName}</span>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => masterDocxInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-white px-3 py-1.5 text-xs font-semibold text-indigo-700 hover:bg-indigo-50"
              >
                <FolderOpen className="h-3.5 w-3.5" />
                Select Another Master DOCX
              </button>
              {customMasterFile && (
                <button
                  type="button"
                  onClick={() => {
                    setCustomMasterFile(null);
                    setMasterTemplateName(DEFAULT_MASTER_TEMPLATE_LABEL);
                    setSuccessMsg(
                      `Switched Master Template back to ${DEFAULT_MASTER_TEMPLATE_LABEL}.`,
                    );
                  }}
                  className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-50"
                >
                  Use Default
                </button>
              )}
            </div>
          </div>

          {/* Personal Info Inputs (Initial 4 Pages) */}
          <div className="rounded-xl border border-slate-200 bg-slate-50/50 p-5">
            <div className="mb-3 flex items-center gap-2">
              <UserCheck className="h-4 w-4 text-indigo-600" />
              <h3 className="text-sm font-bold text-slate-900">
                Personal Information (Initial 4 Pages)
              </h3>
            </div>
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
              <div>
                <label
                  htmlFor="student-name-input"
                  className="mb-1.5 block text-xs font-semibold text-slate-700"
                >
                  Student Name
                </label>
                <input
                  id="student-name-input"
                  type="text"
                  value={studentName}
                  onChange={(e) => setStudentName(e.target.value)}
                  placeholder="Enter full student name"
                  className="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-2.5 text-sm text-slate-900 outline-none focus:border-indigo-500 focus:ring-2 focus:ring-indigo-100"
                />
              </div>

              <div>
                <label
                  htmlFor="student-usn-input"
                  className="mb-1.5 block text-xs font-semibold text-slate-700"
                >
                  USN (University Seat Number)
                </label>
                <input
                  id="student-usn-input"
                  type="text"
                  value={usn}
                  onChange={(e) => setUsn(e.target.value)}
                  placeholder="e.g. 1RV22CS001"
                  className="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-2.5 text-sm uppercase text-slate-900 outline-none focus:border-indigo-500 focus:ring-2 focus:ring-indigo-100"
                />
              </div>
            </div>
          </div>

          {/* Activity Photographs Upload (10 Photos Total) */}
          <div className="space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 className="text-sm font-bold text-slate-900">
                  Activity Photographs (2 Photos per Activity • 10 Total)
                </h3>
                <p className="text-xs text-slate-500">
                  Original uploaded photos are inserted as-is (no cropping, resizing, or
                  recompression) and scaled proportionally to fit each reserved image frame.
                </p>
              </div>
              <span
                className={`rounded-full px-3 py-1 text-xs font-bold ${
                  uploadedPhotoCount === 10
                    ? 'bg-emerald-100 text-emerald-700'
                    : 'bg-indigo-100 text-indigo-700'
                }`}
              >
                {uploadedPhotoCount} / 10 Photos Uploaded
              </span>
            </div>

            <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
              {REPORT_ACTIVITIES.map((act) => {
                const pair = photos[act.id] ?? [null, null];
                const detectedCount = analysis.activitySlots[act.id]?.length ?? 0;
                const uploadedForActivity = (pair[0] ? 1 : 0) + (pair[1] ? 1 : 0);

                return (
                  <div
                    key={act.id}
                    className={`rounded-2xl border p-4 shadow-2xs transition-all duration-200 ${
                      uploadedForActivity === 2
                        ? 'border-emerald-200/90 bg-emerald-50/20'
                        : 'border-slate-200/90 bg-white hover:border-indigo-200/80'
                    }`}
                  >
                    <div className="mb-3 flex items-start justify-between gap-2">
                      <div>
                        <span className="inline-block rounded-md bg-indigo-50 px-2 py-0.5 text-[11px] font-bold text-indigo-700">
                          {act.pageLabel}
                        </span>
                        <h4 className="mt-1 text-sm font-bold text-slate-900">{act.name}</h4>
                      </div>
                      <div className="flex shrink-0 items-center gap-1.5">
                        <span
                          className={`rounded-full px-2 py-0.5 text-[10px] font-semibold ${
                            uploadedForActivity === 2
                              ? 'bg-emerald-100 text-emerald-700'
                              : 'bg-slate-100 text-slate-600'
                          }`}
                        >
                          {uploadedForActivity}/2 added
                        </span>
                        <span
                          className={`rounded-full px-2 py-0.5 text-[10px] font-semibold ${
                            detectedCount >= 2
                              ? 'bg-emerald-50 text-emerald-700'
                              : 'bg-amber-50 text-amber-700'
                          }`}
                        >
                          {detectedCount}/2 slots
                        </span>
                      </div>
                    </div>

                    <div className="grid grid-cols-2 gap-3">
                      <PhotoSlotBox
                        label="Photo 1"
                        file={pair[0]}
                        onSelect={(f) => handlePhotoChange(act.id, 0, f)}
                        onClear={() => handlePhotoClear(act.id, 0)}
                      />
                      <PhotoSlotBox
                        label="Photo 2"
                        file={pair[1]}
                        onSelect={(f) => handlePhotoChange(act.id, 1, f)}
                        onClear={() => handlePhotoClear(act.id, 1)}
                      />
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          {/* Generate & Download Action */}
          <div className="flex flex-col items-stretch justify-between gap-3 border-t border-slate-200 pt-5 sm:flex-row sm:items-center">
            <p className="text-xs text-slate-500">
              Output preserves original margins, page breaks, tables, headers, and footers.
            </p>
            <button
              type="button"
              disabled={isGenerating}
              onClick={() => void handleGenerate()}
              className="inline-flex items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-purple-600 to-indigo-600 px-6 py-3 text-sm font-semibold text-white shadow-md shadow-indigo-200/70 transition-all hover:from-purple-700 hover:to-indigo-700 disabled:opacity-50"
            >
              {isGenerating ? (
                <Loader2 className="h-4 w-4 animate-spin" />
              ) : (
                <Download className="h-4 w-4" />
              )}
              {isGenerating ? 'Generating DOCX...' : 'Generate & Download Customized DOCX'}
            </button>
          </div>
        </div>
      )}
    </section>
  );
}

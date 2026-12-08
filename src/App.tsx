import { useCallback, useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  BookOpen,
  Download,
  Eye,
  FileText,
  Loader2,
  Palette,
  RotateCcw,
  ShieldCheck,
  Sparkles,
} from 'lucide-react';
import {
  BW_OUTPUT_FILENAME,
  COLOR_OUTPUT_FILENAME,
  DEFAULT_ADDITIONAL_COLOR_PAGES,
  DEFAULT_MANDATORY_FIRST_PAGES,
  computePageSeparation,
  downloadPdfBytes,
  generateSeparatedPdfs,
  parsePageSelectionInput,
  validatePdfBytes,
} from './lib/pdfSeparator';
import { loadPdfForPreview, type PdfDocumentProxy } from './lib/pdfPreview';
import { UploadZone } from './components/UploadZone';
import { PdfPageThumbnail } from './components/PdfPageThumbnail';
import { PreviewModal } from './components/PreviewModal';
import { GuidePreviewModal } from './components/GuidePreviewModal';
import { DocToPdfCard } from './components/DocToPdfCard';
import { DocxActivityReportSection } from './components/DocxActivityReportSection';
import { WorkContentSection } from './components/WorkContentSection';
import { EditCoverPageSection } from './components/EditCoverPageSection';
import logoImg from './assets/logo.jpg';

const DEFAULT_SELECTION_STRING = DEFAULT_ADDITIONAL_COLOR_PAGES.join(', ');

export function App() {
  const [fileName, setFileName] = useState<string | null>(null);
  const [fileSize, setFileSize] = useState<number | null>(null);
  const [pdfBytes, setPdfBytes] = useState<Uint8Array | null>(null);
  const [totalPages, setTotalPages] = useState<number | null>(null);
  const [pdfDoc, setPdfDoc] = useState<PdfDocumentProxy | null>(null);

  const [selectedAdditionalPages, setSelectedAdditionalPages] = useState<number[]>([
    ...DEFAULT_ADDITIONAL_COLOR_PAGES,
  ]);
  const [pageInputText, setPageInputText] = useState<string>(DEFAULT_SELECTION_STRING);
  const [inputError, setInputError] = useState<string | null>(null);

  const [isLoadingFile, setIsLoadingFile] = useState(false);
  const [isGenerating, setIsGenerating] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [successMessage, setSuccessMessage] = useState<string | null>(null);

  const [previewModal, setPreviewModal] = useState<'color' | 'bw' | null>(null);
  const [isGuideOpen, setIsGuideOpen] = useState(false);

  // Clean up PDF.js document proxy on unmount or replacement
  useEffect(() => {
    return () => {
      if (pdfDoc) {
        void pdfDoc.cleanup();
      }
    };
  }, [pdfDoc]);

  const separation = useMemo(() => {
    if (!totalPages) return null;
    return computePageSeparation(
      totalPages,
      selectedAdditionalPages,
      DEFAULT_MANDATORY_FIRST_PAGES,
    );
  }, [totalPages, selectedAdditionalPages]);

  const handleReset = useCallback(() => {
    setFileName(null);
    setFileSize(null);
    setPdfBytes(null);
    setTotalPages(null);
    if (pdfDoc) {
      void pdfDoc.cleanup();
    }
    setPdfDoc(null);
    setSelectedAdditionalPages([...DEFAULT_ADDITIONAL_COLOR_PAGES]);
    setPageInputText(DEFAULT_SELECTION_STRING);
    setInputError(null);
    setErrorMessage(null);
    setSuccessMessage(null);
    setPreviewModal(null);
  }, [pdfDoc]);

  const handleFileSelected = useCallback(
    async (file: File) => {
      setErrorMessage(null);
      setSuccessMessage(null);

      const isPdfExtension = file.name.toLowerCase().endsWith('.pdf');
      const isPdfMime = file.type === 'application/pdf' || file.type === '';
      if (!isPdfExtension && !isPdfMime) {
        setErrorMessage('Invalid file type. Please select a valid .pdf file.');
        return;
      }

      setIsLoadingFile(true);
      try {
        const buffer = await file.arrayBuffer();
        const bytes = new Uint8Array(buffer);
        const { pageCount } = await validatePdfBytes(bytes);

        const previewProxy = await loadPdfForPreview(bytes);

        if (pdfDoc) {
          void pdfDoc.cleanup();
        }

        setFileName(file.name);
        setFileSize(file.size);
        setPdfBytes(bytes);
        setTotalPages(pageCount);
        setPdfDoc(previewProxy);
        setSelectedAdditionalPages([...DEFAULT_ADDITIONAL_COLOR_PAGES]);
        setPageInputText(DEFAULT_SELECTION_STRING);
        setInputError(null);
      } catch (err) {
        setErrorMessage(
          err instanceof Error ? err.message : 'Failed to load the PDF file.',
        );
      } finally {
        setIsLoadingFile(false);
      }
    },
    [pdfDoc],
  );

  const handleTogglePage = useCallback(
    (pageNumber: number) => {
      if (pageNumber <= DEFAULT_MANDATORY_FIRST_PAGES) return;

      setSelectedAdditionalPages((prev) => {
        const exists = prev.includes(pageNumber);
        const next = exists
          ? prev.filter((p) => p !== pageNumber)
          : [...prev, pageNumber].sort((a, b) => a - b);
        setPageInputText(next.join(', '));
        setInputError(null);
        return next;
      });
    },
    [],
  );

  const handleApplyPageInput = () => {
    const parsed = parsePageSelectionInput(pageInputText);
    if (parsed.invalidTokens.length > 0) {
      setInputError(
        `Invalid page entries: ${parsed.invalidTokens.join(', ')}. Use numbers or ranges like "6, 9-11, 13".`,
      );
      return;
    }
    setInputError(null);
    setSelectedAdditionalPages(parsed.pages);
    setPageInputText(parsed.pages.join(', '));
  };

  const handleResetDefaultPages = () => {
    setSelectedAdditionalPages([...DEFAULT_ADDITIONAL_COLOR_PAGES]);
    setPageInputText(DEFAULT_SELECTION_STRING);
    setInputError(null);
  };

  const handleDownload = async (target: 'color' | 'bw') => {
    if (!pdfBytes || !separation) return;
    setErrorMessage(null);
    setSuccessMessage(null);
    setIsGenerating(true);

    try {
      const { colorPdfBytes, bwPdfBytes } = await generateSeparatedPdfs(
        pdfBytes,
        separation.colorPages,
        separation.bwPages,
      );

      if (target === 'color') {
        if (!colorPdfBytes) {
          setErrorMessage('No pages are assigned to Color Zerox.');
          return;
        }
        downloadPdfBytes(colorPdfBytes, COLOR_OUTPUT_FILENAME);
        setSuccessMessage(`Downloaded "${COLOR_OUTPUT_FILENAME}" (${separation.colorPages.length} pages).`);
      } else {
        if (!bwPdfBytes) {
          setErrorMessage('No remaining pages are assigned to Black and White Zerox.');
          return;
        }
        downloadPdfBytes(bwPdfBytes, BW_OUTPUT_FILENAME);
        setSuccessMessage(`Downloaded "${BW_OUTPUT_FILENAME}" (${separation.bwPages.length} pages).`);
      }
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'An error occurred while generating the PDF.',
      );
    } finally {
      setIsGenerating(false);
    }
  };

  const colorPageSet = useMemo(
    () => new Set(separation?.colorPages ?? []),
    [separation],
  );

  return (
    <div className="min-h-screen text-slate-900 flex flex-col">
      {/* Sticky Frosted Top Header */}
      <header className="sticky top-0 z-40 border-b border-slate-200/80 bg-white/85 backdrop-blur-xl">
        <div className="mx-auto flex max-w-6xl flex-col gap-3 px-4 py-4 sm:flex-row sm:items-center sm:justify-between sm:px-6">
          <div className="flex items-center gap-3.5">
            <img
              src={logoImg}
              alt="AICTE Activity Xerox Separator Logo"
              className="h-11 w-11 rounded-2xl object-cover shadow-md shadow-indigo-200/70 ring-1 ring-slate-200/80"
            />
            <div>
              <h1 className="text-lg font-extrabold tracking-tight text-slate-900 sm:text-xl">
                AICTE Activity Xerox Separator
              </h1>
              <p className="text-xs font-medium text-slate-500 sm:text-sm">
                Color Xerox Separate &amp; Black &amp; White Separate
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            <button
              type="button"
              onClick={() => setIsGuideOpen(true)}
              className="inline-flex items-center gap-2 rounded-full bg-gradient-to-r from-indigo-600 to-purple-600 px-4 py-2 text-xs font-semibold text-white shadow-sm shadow-indigo-200/70 transition-all duration-150 hover:-translate-y-0.5 hover:from-indigo-700 hover:to-purple-700 hover:shadow-md active:translate-y-0 cursor-pointer"
            >
              <BookOpen className="h-3.5 w-3.5" />
              <span>How to Make Report</span>
            </button>

            <div className="inline-flex w-fit items-center gap-2 rounded-full border border-emerald-200/90 bg-emerald-50/90 px-3.5 py-1.5 text-xs font-medium text-emerald-800">
              <ShieldCheck className="h-4 w-4 text-emerald-600" />
              <span>100% Local Processing • Never Uploaded</span>
            </div>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="mx-auto w-full max-w-6xl flex-1 space-y-6 px-4 py-7 sm:px-6 sm:py-8">
        {/* Compact 3-Step Workflow Navigator */}
        <nav
          aria-label="Workflow steps"
          className="grid grid-cols-1 gap-2.5 sm:grid-cols-3"
        >
          <a
            href="#step-docx"
            className="group flex items-center gap-3 rounded-2xl border border-slate-200/90 bg-white/90 px-4 py-3 shadow-2xs transition-all duration-150 hover:-translate-y-0.5 hover:border-purple-300 hover:shadow-sm"
          >
            <span className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg bg-purple-100 text-xs font-bold text-purple-700 transition-colors group-hover:bg-purple-600 group-hover:text-white">
              1
            </span>
            <div className="min-w-0">
              <p className="truncate text-xs font-bold text-slate-900">Customize DOCX</p>
              <p className="truncate text-[11px] text-slate-500">Details &amp; 10 activity photos</p>
            </div>
          </a>

          <a
            href="#step-convert"
            className="group flex items-center gap-3 rounded-2xl border border-slate-200/90 bg-white/90 px-4 py-3 shadow-2xs transition-all duration-150 hover:-translate-y-0.5 hover:border-indigo-300 hover:shadow-sm"
          >
            <span className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg bg-indigo-100 text-xs font-bold text-indigo-700 transition-colors group-hover:bg-indigo-600 group-hover:text-white">
              2
            </span>
            <div className="min-w-0">
              <p className="truncate text-xs font-bold text-slate-900">Convert to PDF</p>
              <p className="truncate text-[11px] text-slate-500">Word to standard .pdf</p>
            </div>
          </a>

          <a
            href="#step-separate"
            className={`group flex items-center gap-3 rounded-2xl border px-4 py-3 shadow-2xs transition-all duration-150 hover:-translate-y-0.5 hover:shadow-sm ${
              separation
                ? 'border-emerald-200 bg-emerald-50/60 hover:border-emerald-300'
                : 'border-slate-200/90 bg-white/90 hover:border-blue-300'
            }`}
          >
            <span
              className={`flex h-7 w-7 shrink-0 items-center justify-center rounded-lg text-xs font-bold transition-colors ${
                separation
                  ? 'bg-emerald-600 text-white'
                  : 'bg-blue-100 text-blue-700 group-hover:bg-blue-600 group-hover:text-white'
              }`}
            >
              3
            </span>
            <div className="min-w-0">
              <p className="truncate text-xs font-bold text-slate-900">Separate Color &amp; B&amp;W</p>
              <p className="truncate text-[11px] text-slate-500">
                {separation
                  ? `${separation.colorPages.length} Color • ${separation.bwPages.length} B&W ready`
                  : 'Split pages for print'}
              </p>
            </div>
          </a>
        </nav>
        {/* Top Device Suggestion Banner */}
        <div className="flex items-start gap-3 rounded-2xl border border-indigo-200/80 bg-indigo-50/70 px-4 py-3.5 text-sm text-slate-700 shadow-2xs">
          <span className="mt-0.5 text-base leading-none" aria-hidden="true">
            💡
          </span>
          <div className="space-y-1 leading-relaxed">
            <p>
              <strong className="font-semibold text-slate-900">Suggestion:</strong> For better
              results and a smoother experience, I recommend creating your report using a{' '}
              <strong className="font-semibold text-slate-900">Laptop or Desktop</strong> rather
              than a mobile phone. This will make uploading images, editing documents, and
              generating the final report much easier and more convenient.
            </p>
            <p className="text-xs font-semibold text-indigo-800">
              For the best experience, please use a Laptop/Desktop.
            </p>
          </div>
        </div>

        {/* Error Banner */}
        {errorMessage && (
          <div
            role="alert"
            className="flex items-start gap-3 rounded-2xl border border-rose-200 bg-rose-50 px-4 py-3.5 text-sm text-rose-800 animate-fade-in"
          >
            <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0 text-rose-600" />
            <div className="flex-1">{errorMessage}</div>
          </div>
        )}

        {/* Success Banner */}
        {successMessage && (
          <div
            role="status"
            className="flex items-center gap-3 rounded-2xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm font-medium text-emerald-800 animate-fade-in"
          >
            <Sparkles className="h-4 w-4 shrink-0 text-emerald-600" />
            <span>{successMessage}</span>
          </div>
        )}

        {/* DOCX Activity Report Customization & Photo Insertion (Top Feature) */}
        <DocxActivityReportSection />

        {/* DOC to PDF Converter (above Xerox Separator) */}
        <DocToPdfCard
          onSendToSeparator={(file) => void handleFileSelected(file)}
          isProcessing={isLoadingFile}
        />

        {/* Upload Section */}
        <UploadZone
          fileName={fileName}
          fileSize={fileSize}
          totalPages={totalPages}
          isProcessing={isLoadingFile}
          onFileSelected={handleFileSelected}
          onRemoveFile={handleReset}
        />

        {/* Loading indicator while parsing PDF */}
        {isLoadingFile && (
          <div className="flex items-center justify-center gap-3 rounded-2xl border border-indigo-100 bg-white py-10 shadow-xs">
            <Loader2 className="h-6 w-6 animate-spin text-indigo-600" />
            <span className="text-sm font-medium text-slate-700">
              Validating PDF and generating page previews...
            </span>
          </div>
        )}

        {/* Active Separation Dashboard */}
        {separation && pdfDoc && !isLoadingFile && (
          <div className="space-y-6 animate-fade-in">
            {/* Out-of-range Warning */}
            {separation.outOfRangePages.length > 0 && (
              <div
                role="alert"
                className="flex items-start gap-3 rounded-2xl border border-amber-200 bg-amber-50 px-4 py-3.5 text-sm text-amber-900"
              >
                <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0 text-amber-600" />
                <div>
                  <span className="font-semibold">Selected page numbers skipped:</span> Page{' '}
                  {separation.outOfRangePages.join(', ')}{' '}
                  {separation.outOfRangePages.length === 1 ? 'exceeds' : 'exceed'} the uploaded
                  PDF&apos;s total page count ({separation.totalPages}{' '}
                  {separation.totalPages === 1 ? 'page' : 'pages'}) and{' '}
                  {separation.outOfRangePages.length === 1 ? 'was' : 'were'} automatically skipped.
                </div>
              </div>
            )}

            {/* Color Selection Controls */}
            <section className="saas-card p-5 sm:p-6">
              <div className="flex flex-col justify-between gap-4 lg:flex-row lg:items-end">
                <div className="space-y-1">
                  <h2 className="text-base font-bold text-slate-900">
                    Color Xerox Page Selection
                  </h2>
                  <p className="text-xs text-slate-500">
                    Pages 1–{Math.min(DEFAULT_MANDATORY_FIRST_PAGES, separation.totalPages)} are
                    always included in Color Zerox. Edit additional page numbers below or click any
                    page thumbnail.
                  </p>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <input
                    type="text"
                    value={pageInputText}
                    onChange={(e) => setPageInputText(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') handleApplyPageInput();
                    }}
                    placeholder="e.g. 9, 10, 12, 15, 17, 19"
                    aria-label="Additional color page numbers"
                    className="w-56 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-sm text-slate-800 outline-none transition-colors focus:border-indigo-500 focus:bg-white focus:ring-2 focus:ring-indigo-100"
                  />
                  <button
                    type="button"
                    onClick={handleApplyPageInput}
                    className="rounded-xl bg-indigo-600 px-4 py-2 text-sm font-semibold text-white transition-colors hover:bg-indigo-700"
                  >
                    Apply
                  </button>
                  <button
                    type="button"
                    onClick={handleResetDefaultPages}
                    className="rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-50"
                  >
                    Default (1–4, 9, 10, 12, 15, 17, 19)
                  </button>
                </div>
              </div>
              {inputError && (
                <p className="mt-2 text-xs font-medium text-rose-600">{inputError}</p>
              )}
            </section>

            {/* Page Separation Summary Cards */}
            <section className="grid grid-cols-1 gap-5 md:grid-cols-2">
              {/* COLOR ZEROX Card */}
              <div className="flex flex-col justify-between rounded-2xl border border-indigo-200/90 bg-gradient-to-br from-white via-blue-50/30 to-purple-50/50 p-6 shadow-xs">
                <div>
                  <div className="flex items-center justify-between gap-3">
                    <div className="flex items-center gap-2.5">
                      <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-gradient-to-br from-blue-600 to-purple-600 text-white shadow-xs">
                        <Palette className="h-5 w-5" />
                      </div>
                      <div>
                        <h3 className="text-sm font-bold tracking-wider text-indigo-950 uppercase">
                          COLOR ZEROX
                        </h3>
                        <p className="text-xs text-slate-500">{COLOR_OUTPUT_FILENAME}</p>
                      </div>
                    </div>
                    <span className="rounded-full bg-indigo-100 px-3 py-1 text-xs font-bold text-indigo-700">
                      {separation.colorPages.length}{' '}
                      {separation.colorPages.length === 1 ? 'page' : 'pages'}
                    </span>
                  </div>

                  <div className="mt-5">
                    <p className="mb-2 text-xs font-semibold tracking-wide text-slate-500 uppercase">
                      Pages Included
                    </p>
                    <div className="flex flex-wrap gap-1.5">
                      {separation.colorPages.map((p) => (
                        <span
                          key={p}
                          className="inline-flex h-7 min-w-7 items-center justify-center rounded-lg bg-gradient-to-r from-blue-600 to-purple-600 px-2 text-xs font-semibold text-white shadow-2xs"
                        >
                          {p}
                        </span>
                      ))}
                    </div>
                  </div>
                </div>

                <div className="mt-6 pt-4 border-t border-indigo-100/80">
                  <button
                    type="button"
                    onClick={() => setPreviewModal('color')}
                    className="inline-flex w-full items-center justify-center gap-2 rounded-xl border border-indigo-200 bg-white px-4 py-2.5 text-sm font-semibold text-indigo-700 transition-colors hover:bg-indigo-50"
                  >
                    <Eye className="h-4 w-4" />
                    Preview Color Zerox
                  </button>
                </div>
              </div>

              {/* BLACK AND WHITE ZEROX Card */}
              <div className="flex flex-col justify-between rounded-2xl border border-slate-200/90 bg-white p-6 shadow-xs">
                <div>
                  <div className="flex items-center justify-between gap-3">
                    <div className="flex items-center gap-2.5">
                      <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-slate-800 text-white shadow-xs">
                        <FileText className="h-5 w-5" />
                      </div>
                      <div>
                        <h3 className="text-sm font-bold tracking-wider text-slate-900 uppercase">
                          BLACK AND WHITE ZEROX
                        </h3>
                        <p className="text-xs text-slate-500">{BW_OUTPUT_FILENAME}</p>
                      </div>
                    </div>
                    <span className="rounded-full bg-slate-100 px-3 py-1 text-xs font-bold text-slate-700">
                      {separation.bwPages.length}{' '}
                      {separation.bwPages.length === 1 ? 'page' : 'pages'}
                    </span>
                  </div>

                  <div className="mt-5">
                    <p className="mb-2 text-xs font-semibold tracking-wide text-slate-500 uppercase">
                      Pages Included
                    </p>
                    {separation.bwPages.length === 0 ? (
                      <p className="text-sm text-slate-500">
                        No remaining pages (all pages are in Color Zerox).
                      </p>
                    ) : (
                      <div className="flex flex-wrap gap-1.5">
                        {separation.bwPages.map((p) => (
                          <span
                            key={p}
                            className="inline-flex h-7 min-w-7 items-center justify-center rounded-lg border border-slate-200 bg-slate-100 px-2 text-xs font-semibold text-slate-700"
                          >
                            {p}
                          </span>
                        ))}
                      </div>
                    )}
                  </div>
                </div>

                <div className="mt-6 pt-4 border-t border-slate-100">
                  <button
                    type="button"
                    disabled={separation.bwPages.length === 0}
                    onClick={() => setPreviewModal('bw')}
                    className="inline-flex w-full items-center justify-center gap-2 rounded-xl border border-slate-200 bg-slate-50 px-4 py-2.5 text-sm font-semibold text-slate-700 transition-colors hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-50"
                  >
                    <Eye className="h-4 w-4" />
                    Preview Black &amp; White Zerox
                  </button>
                </div>
              </div>
            </section>

            {/* Download & Reset Section */}
            <section className="saas-card p-6">
              <div className="flex flex-col items-stretch justify-between gap-4 sm:flex-row sm:items-center">
                <div className="flex flex-1 flex-col gap-3 sm:flex-row">
                  <button
                    type="button"
                    disabled={isGenerating || separation.colorPages.length === 0}
                    onClick={() => void handleDownload('color')}
                    className="inline-flex flex-1 items-center justify-center gap-2.5 rounded-xl bg-gradient-to-r from-blue-600 to-purple-600 px-6 py-3.5 text-sm font-semibold text-white shadow-md shadow-indigo-200/70 transition-all hover:from-blue-700 hover:to-purple-700 hover:shadow-lg active:scale-[0.99] disabled:cursor-not-allowed disabled:opacity-50"
                  >
                    {isGenerating ? (
                      <Loader2 className="h-4 w-4 animate-spin" />
                    ) : (
                      <Download className="h-4 w-4" />
                    )}
                    Download Color Zerox PDF
                  </button>

                  <button
                    type="button"
                    disabled={isGenerating || separation.bwPages.length === 0}
                    onClick={() => void handleDownload('bw')}
                    className="inline-flex flex-1 items-center justify-center gap-2.5 rounded-xl bg-slate-900 px-6 py-3.5 text-sm font-semibold text-white shadow-md shadow-slate-200 transition-all hover:bg-slate-800 hover:shadow-lg active:scale-[0.99] disabled:cursor-not-allowed disabled:opacity-50"
                  >
                    {isGenerating ? (
                      <Loader2 className="h-4 w-4 animate-spin" />
                    ) : (
                      <Download className="h-4 w-4" />
                    )}
                    Download Black and White Zerox PDF
                  </button>
                </div>

                <button
                  type="button"
                  onClick={handleReset}
                  disabled={isGenerating}
                  className="inline-flex items-center justify-center gap-2 rounded-xl border border-slate-200 bg-white px-5 py-3.5 text-sm font-semibold text-slate-700 transition-colors hover:bg-slate-50 disabled:opacity-50"
                >
                  <RotateCcw className="h-4 w-4" />
                  Reset
                </button>
              </div>
            </section>

            {/* Uploaded PDF Page Preview Grid */}
            <section className="saas-card p-6">
              <div className="mb-4 flex flex-col justify-between gap-2 sm:flex-row sm:items-center">
                <div>
                  <h2 className="text-base font-bold text-slate-900">
                    Uploaded PDF Preview ({separation.totalPages}{' '}
                    {separation.totalPages === 1 ? 'page' : 'pages'})
                  </h2>
                  <p className="text-xs text-slate-500">
                    Click any page from page 5 onward to toggle between Color Zerox and Black &amp;
                    White Zerox.
                  </p>
                </div>
                <div className="flex items-center gap-3 text-xs font-medium">
                  <span className="inline-flex items-center gap-1.5 text-indigo-700">
                    <span className="h-2.5 w-2.5 rounded-full bg-gradient-to-r from-blue-600 to-purple-600" />
                    Color ({separation.colorPages.length})
                  </span>
                  <span className="inline-flex items-center gap-1.5 text-slate-600">
                    <span className="h-2.5 w-2.5 rounded-full bg-slate-400" />
                    B&amp;W ({separation.bwPages.length})
                  </span>
                </div>
              </div>

              <div className="grid grid-cols-2 gap-4 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-5">
                {Array.from({ length: separation.totalPages }, (_, i) => i + 1).map(
                  (pageNum) => (
                    <PdfPageThumbnail
                      key={pageNum}
                      pdfDoc={pdfDoc}
                      pageNumber={pageNum}
                      isColor={colorPageSet.has(pageNum)}
                      isMandatory={pageNum <= DEFAULT_MANDATORY_FIRST_PAGES}
                      onToggle={handleTogglePage}
                    />
                  ),
                )}
              </div>
            </section>
          </div>
        )}

        {/* Work Content Feature (Highlighted in Red at Bottom) */}
        <WorkContentSection />

        {/* Edit Cover Page Feature */}
        <EditCoverPageSection />
      </main>

      {/* Website Footer: Disclaimer & Credit */}
      <footer className="border-t border-slate-200/80 bg-white/80 py-6">
        <div className="mx-auto flex max-w-6xl flex-col items-center justify-between gap-3 px-4 text-center sm:flex-row sm:px-6 sm:text-left">
          <div className="inline-flex items-center gap-2 rounded-xl border border-amber-200 bg-amber-50/80 px-3.5 py-2 text-xs font-medium text-amber-900">
            <AlertTriangle className="h-4 w-4 shrink-0 text-amber-600" />
            <span>
              <strong className="font-semibold">Disclaimer:</strong> First show generated PDF to
              faculty then go for print.
            </span>
          </div>
          <p className="text-xs font-medium text-slate-500">
            Credit: <span className="font-semibold text-slate-700">Gemini Hydrogen * other AI</span>
          </p>
        </div>
      </footer>

      {/* Group Preview Modal */}
      <PreviewModal
        isOpen={previewModal !== null}
        onClose={() => setPreviewModal(null)}
        title={previewModal === 'color' ? 'COLOR ZEROX' : 'BLACK AND WHITE ZEROX'}
        filename={
          previewModal === 'color' ? COLOR_OUTPUT_FILENAME : BW_OUTPUT_FILENAME
        }
        variant={previewModal === 'color' ? 'color' : 'bw'}
        pages={
          previewModal === 'color'
            ? (separation?.colorPages ?? [])
            : (separation?.bwPages ?? [])
        }
        pdfDoc={pdfDoc}
        onDownload={() => {
          if (previewModal) void handleDownload(previewModal);
        }}
        isGenerating={isGenerating}
      />

      {/* How to Make Report Guide PDF Preview Modal */}
      <GuidePreviewModal
        isOpen={isGuideOpen}
        onClose={() => setIsGuideOpen(false)}
      />
    </div>
  );
}

export default App;

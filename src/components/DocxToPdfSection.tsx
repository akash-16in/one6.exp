import { useRef, useState, type ChangeEvent, type DragEvent } from 'react';
import {
  FileType2,
  UploadCloud,
  Download,
  ArrowDownCircle,
  Loader2,
  RotateCcw,
  AlertTriangle,
  CheckCircle2,
} from 'lucide-react';
import {
  convertDocxToPdf,
  type DocxConversionResult,
  type PdfPageFormat,
} from '../lib/docxToPdf';
import { downloadPdfBytes, formatFileSize } from '../lib/pdfSeparator';

interface DocxToPdfSectionProps {
  onSendToSeparator: (pdfFile: File) => void;
}

export function DocxToPdfSection({ onSendToSeparator }: DocxToPdfSectionProps) {
  const [isDragging, setIsDragging] = useState(false);
  const [pageFormat, setPageFormat] = useState<PdfPageFormat>('a4');
  const [isConverting, setIsConverting] = useState(false);
  const [sourceFileName, setSourceFileName] = useState<string | null>(null);
  const [result, setResult] = useState<DocxConversionResult | null>(null);
  const [error, setError] = useState<string | null>(null);

  const inputRef = useRef<HTMLInputElement | null>(null);

  const processDocxFile = async (file: File) => {
    setError(null);
    setResult(null);
    setSourceFileName(file.name);
    setIsConverting(true);

    try {
      const converted = await convertDocxToPdf(file, pageFormat);
      setResult(converted);
    } catch (err) {
      setSourceFileName(null);
      setError(
        err instanceof Error ? err.message : 'Failed to convert the .docx file to PDF.',
      );
    } finally {
      setIsConverting(false);
    }
  };

  const handleDragOver = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    if (!isDragging) setIsDragging(true);
  };

  const handleDragLeave = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
  };

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      void processDocxFile(file);
    }
  };

  const handleFileChange = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      void processDocxFile(file);
    }
    e.target.value = '';
  };

  const handleReset = () => {
    setSourceFileName(null);
    setResult(null);
    setError(null);
  };

  const handleSendToSeparator = () => {
    if (!result) return;
    const copy = new Uint8Array(result.pdfBytes);
    const pdfFile = new File([copy], result.pdfFileName, {
      type: 'application/pdf',
    });
    onSendToSeparator(pdfFile);
  };

  return (
    <section
      aria-label="DOCX to PDF Generator"
      className="rounded-2xl border border-indigo-200/80 bg-white p-6 shadow-xs"
    >
      <input
        ref={inputRef}
        type="file"
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        onChange={handleFileChange}
        className="hidden"
        data-testid="docx-file-input"
      />

      {/* Section Header */}
      <div className="mb-4 flex flex-col justify-between gap-3 sm:flex-row sm:items-center">
        <div className="flex items-center gap-3">
          <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-gradient-to-br from-blue-600 to-indigo-600 text-white shadow-xs">
            <FileType2 className="h-5 w-5" />
          </div>
          <div>
            <h2 className="text-base font-bold text-slate-900 sm:text-lg">
              DOCX to PDF Generator
            </h2>
            <p className="text-xs text-slate-500">
              Convert Word (.docx) documents to PDF locally, then download or separate pages below.
            </p>
          </div>
        </div>

        <div className="flex items-center gap-2 self-start sm:self-auto">
          <label
            htmlFor="docx-page-format"
            className="text-xs font-medium text-slate-500"
          >
            Page Size:
          </label>
          <select
            id="docx-page-format"
            value={pageFormat}
            disabled={isConverting}
            onChange={(e) => setPageFormat(e.target.value as PdfPageFormat)}
            className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-semibold text-slate-700 outline-none focus:border-indigo-500"
          >
            <option value="a4">A4</option>
            <option value="letter">Letter</option>
          </select>
        </div>
      </div>

      {/* Error */}
      {error && (
        <div
          role="alert"
          className="mb-4 flex items-start gap-2.5 rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-3 text-xs text-rose-800"
        >
          <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-rose-600" />
          <span>{error}</span>
        </div>
      )}

      {/* Upload / Loading / Result */}
      {isConverting ? (
        <div className="flex items-center justify-center gap-3 rounded-xl border border-indigo-100 bg-indigo-50/40 py-8">
          <Loader2 className="h-5 w-5 animate-spin text-indigo-600" />
          <span className="text-sm font-medium text-slate-700">
            Converting <span className="font-semibold">{sourceFileName}</span> to PDF...
          </span>
        </div>
      ) : !result ? (
        <div
          onDragOver={handleDragOver}
          onDragLeave={handleDragLeave}
          onDrop={handleDrop}
          onClick={() => inputRef.current?.click()}
          role="button"
          tabIndex={0}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') {
              e.preventDefault();
              inputRef.current?.click();
            }
          }}
          className={`flex cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed px-4 py-7 text-center transition-all duration-200 sm:flex-row sm:justify-between sm:text-left ${
            isDragging
              ? 'border-indigo-500 bg-indigo-50/70'
              : 'border-slate-300 bg-slate-50/60 hover:border-indigo-400 hover:bg-indigo-50/30'
          }`}
        >
          <div className="flex flex-col items-center gap-3 sm:flex-row">
            <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-indigo-100 text-indigo-600">
              <UploadCloud className="h-6 w-6" />
            </div>
            <div>
              <p className="text-sm font-semibold text-slate-900">
                Drop a <span className="text-indigo-600">.docx</span> file here or browse
              </p>
              <p className="mt-0.5 text-xs text-slate-500">
                Preserves headings, paragraphs, tables, lists, and embedded images.
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation();
              inputRef.current?.click();
            }}
            className="mt-4 inline-flex shrink-0 items-center gap-2 rounded-xl bg-gradient-to-r from-blue-600 to-indigo-600 px-4 py-2 text-xs font-semibold text-white shadow-xs transition-all hover:from-blue-700 hover:to-indigo-700 sm:mt-0"
          >
            Browse DOCX
          </button>
        </div>
      ) : (
        <div className="space-y-3 rounded-xl border border-emerald-200 bg-emerald-50/50 p-4 animate-fade-in">
          <div className="flex flex-col justify-between gap-4 lg:flex-row lg:items-center">
            <div className="flex items-center gap-3 min-w-0">
              <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-emerald-600 text-white">
                <CheckCircle2 className="h-5 w-5" />
              </div>
              <div className="min-w-0">
                <p className="truncate text-sm font-semibold text-slate-900">
                  {result.pdfFileName}
                </p>
                <p className="text-xs text-slate-600">
                  Converted from <span className="font-medium">{sourceFileName}</span> •{' '}
                  {result.pageCount} {result.pageCount === 1 ? 'page' : 'pages'} •{' '}
                  {formatFileSize(result.pdfBytes.byteLength)}
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => downloadPdfBytes(result.pdfBytes, result.pdfFileName)}
                className="inline-flex items-center gap-1.5 rounded-xl bg-gradient-to-r from-blue-600 to-purple-600 px-4 py-2 text-xs font-semibold text-white shadow-xs transition-all hover:from-blue-700 hover:to-purple-700"
              >
                <Download className="h-3.5 w-3.5" />
                Download PDF
              </button>

              <button
                type="button"
                onClick={handleSendToSeparator}
                className="inline-flex items-center gap-1.5 rounded-xl bg-slate-900 px-4 py-2 text-xs font-semibold text-white shadow-xs transition-colors hover:bg-slate-800"
              >
                <ArrowDownCircle className="h-3.5 w-3.5" />
                Send to Xerox Separator
              </button>

              <button
                type="button"
                onClick={handleReset}
                className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50"
              >
                <RotateCcw className="h-3.5 w-3.5" />
                New DOCX
              </button>
            </div>
          </div>

          {result.warnings.length > 0 && (
            <p className="text-[11px] text-amber-800">
              Note: {result.warnings.length} minor formatting{' '}
              {result.warnings.length === 1 ? 'warning' : 'warnings'} during Word conversion.
            </p>
          )}
        </div>
      )}
    </section>
  );
}

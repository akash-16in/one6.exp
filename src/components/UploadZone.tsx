import { useRef, useState, type DragEvent, type ChangeEvent } from 'react';
import { UploadCloud, FileText, RefreshCw, Trash2, CheckCircle2 } from 'lucide-react';
import { formatFileSize } from '../lib/pdfSeparator';

interface UploadZoneProps {
  fileName: string | null;
  fileSize: number | null;
  totalPages: number | null;
  isProcessing: boolean;
  onFileSelected: (file: File) => void;
  onRemoveFile: () => void;
}

export function UploadZone({
  fileName,
  fileSize,
  totalPages,
  isProcessing,
  onFileSelected,
  onRemoveFile,
}: UploadZoneProps) {
  const [isDragging, setIsDragging] = useState(false);
  const inputRef = useRef<HTMLInputElement | null>(null);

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
      onFileSelected(file);
    }
  };

  const handleFileChange = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      onFileSelected(file);
    }
    e.target.value = '';
  };

  const triggerBrowse = () => {
    inputRef.current?.click();
  };

  return (
    <section className="rounded-2xl border border-slate-200/90 bg-white p-6 shadow-xs">
      <input
        ref={inputRef}
        type="file"
        accept="application/pdf,.pdf"
        onChange={handleFileChange}
        className="hidden"
        data-testid="pdf-file-input"
      />

      {!fileName ? (
        <div
          onDragOver={handleDragOver}
          onDragLeave={handleDragLeave}
          onDrop={handleDrop}
          onClick={triggerBrowse}
          role="button"
          tabIndex={0}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') {
              e.preventDefault();
              triggerBrowse();
            }
          }}
          className={`flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed px-6 py-12 text-center transition-all duration-200 ${
            isDragging
              ? 'border-indigo-500 bg-indigo-50/70 scale-[1.005]'
              : 'border-slate-300 bg-slate-50/60 hover:border-indigo-400 hover:bg-indigo-50/30'
          }`}
        >
          <div className="mb-4 flex h-16 w-16 items-center justify-center rounded-2xl bg-gradient-to-br from-blue-600 to-purple-600 text-white shadow-md shadow-indigo-200">
            <UploadCloud className="h-8 w-8" />
          </div>
          <h2 className="text-lg font-semibold text-slate-900">
            Drag &amp; drop your PDF file here
          </h2>
          <p className="mt-1.5 max-w-md text-sm text-slate-500">
            Supports standard PDF documents. Processing happens 100% locally in your browser with
            zero quality loss.
          </p>
          <button
            type="button"
            disabled={isProcessing}
            onClick={(e) => {
              e.stopPropagation();
              triggerBrowse();
            }}
            className="mt-5 inline-flex items-center gap-2 rounded-xl bg-gradient-to-r from-blue-600 to-purple-600 px-6 py-2.5 text-sm font-semibold text-white shadow-sm transition-all hover:from-blue-700 hover:to-purple-700 hover:shadow-md active:scale-[0.99] disabled:opacity-60"
          >
            {isProcessing ? 'Reading PDF...' : 'Browse PDF'}
          </button>
          <p className="mt-3 text-xs text-slate-400">Accepted format: .pdf only</p>
        </div>
      ) : (
        <div className="flex flex-col justify-between gap-4 rounded-xl border border-indigo-100 bg-gradient-to-r from-blue-50/60 via-indigo-50/50 to-purple-50/60 p-4 sm:flex-row sm:items-center">
          <div className="flex items-center gap-4">
            <div className="flex h-12 w-12 shrink-0 items-center justify-center rounded-xl bg-gradient-to-br from-blue-600 to-purple-600 text-white shadow-sm">
              <FileText className="h-6 w-6" />
            </div>
            <div className="min-w-0">
              <div className="flex items-center gap-2">
                <h3 className="truncate text-base font-semibold text-slate-900">{fileName}</h3>
                <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-600" />
              </div>
              <div className="mt-0.5 flex flex-wrap items-center gap-x-3 gap-y-1 text-xs font-medium text-slate-600">
                <span>{totalPages} {totalPages === 1 ? 'page' : 'pages'} total</span>
                {fileSize !== null && (
                  <>
                    <span className="text-slate-300">•</span>
                    <span>{formatFileSize(fileSize)}</span>
                  </>
                )}
              </div>
            </div>
          </div>

          <div className="flex shrink-0 items-center gap-2.5">
            <button
              type="button"
              onClick={triggerBrowse}
              disabled={isProcessing}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 shadow-2xs transition-colors hover:bg-slate-50 disabled:opacity-50"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              Replace PDF
            </button>
            <button
              type="button"
              onClick={onRemoveFile}
              disabled={isProcessing}
              className="inline-flex items-center gap-1.5 rounded-xl border border-rose-200 bg-white px-3.5 py-2 text-xs font-semibold text-rose-600 shadow-2xs transition-colors hover:bg-rose-50 disabled:opacity-50"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Remove
            </button>
          </div>
        </div>
      )}
    </section>
  );
}

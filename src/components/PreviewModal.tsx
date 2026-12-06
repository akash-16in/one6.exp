import { useEffect } from 'react';
import { X, Download, Palette, FileText } from 'lucide-react';
import type { PdfDocumentProxy } from '../lib/pdfPreview';
import { PdfPageThumbnail } from './PdfPageThumbnail';

interface PreviewModalProps {
  isOpen: boolean;
  onClose: () => void;
  title: string;
  filename: string;
  variant: 'color' | 'bw';
  pages: number[];
  pdfDoc: PdfDocumentProxy | null;
  onDownload: () => void;
  isGenerating: boolean;
}

export function PreviewModal({
  isOpen,
  onClose,
  title,
  filename,
  variant,
  pages,
  pdfDoc,
  onDownload,
  isGenerating,
}: PreviewModalProps) {
  useEffect(() => {
    if (!isOpen) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isOpen, onClose]);

  if (!isOpen || !pdfDoc) return null;

  const isColor = variant === 'color';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs animate-fade-in"
      onClick={onClose}
      role="dialog"
      aria-modal="true"
      aria-label={`${title} Preview`}
    >
      <div
        className="flex max-h-[90vh] w-full max-w-5xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl animate-modal-pop"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Modal Header */}
        <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50/80 px-6 py-4">
          <div className="flex items-center gap-3">
            <div
              className={`flex h-10 w-10 items-center justify-center rounded-xl ${
                isColor
                  ? 'bg-gradient-to-br from-blue-600 to-purple-600 text-white'
                  : 'bg-slate-800 text-white'
              }`}
            >
              {isColor ? <Palette className="h-5 w-5" /> : <FileText className="h-5 w-5" />}
            </div>
            <div>
              <h3 className="text-lg font-bold text-slate-900">{title} Preview</h3>
              <p className="text-xs text-slate-500">
                Output file: <span className="font-medium text-slate-700">{filename}</span> •{' '}
                {pages.length} {pages.length === 1 ? 'page' : 'pages'}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-2 text-slate-500 transition-colors hover:bg-slate-200/70 hover:text-slate-800"
            aria-label="Close preview"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Modal Body */}
        <div className="flex-1 overflow-y-auto bg-slate-50/60 p-6">
          {pages.length === 0 ? (
            <div className="flex flex-col items-center justify-center py-16 text-center">
              <FileText className="mb-3 h-12 w-12 text-slate-300" />
              <p className="text-base font-medium text-slate-700">No pages in this group</p>
              <p className="mt-1 text-sm text-slate-500">
                All pages from the uploaded PDF are currently assigned to the other group.
              </p>
            </div>
          ) : (
            <div className="grid grid-cols-1 gap-5 sm:grid-cols-2 md:grid-cols-3 lg:grid-cols-4">
              {pages.map((pageNum, idx) => (
                <div key={pageNum} className="flex flex-col items-center">
                  <PdfPageThumbnail
                    pdfDoc={pdfDoc}
                    pageNumber={pageNum}
                    isColor={isColor}
                    isMandatory={false}
                    interactive={false}
                    width={190}
                  />
                  <span className="mt-1.5 text-[11px] font-medium text-slate-400">
                    Output position #{idx + 1}
                  </span>
                </div>
              ))}
            </div>
          )}
        </div>

        {/* Modal Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 bg-white px-6 py-4">
          <p className="text-xs text-slate-500">
            Original quality, dimensions, images, and searchable text are preserved.
          </p>
          <div className="flex items-center gap-3">
            <button
              type="button"
              onClick={onClose}
              className="rounded-xl border border-slate-200 px-4 py-2 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-100"
            >
              Close
            </button>
            <button
              type="button"
              disabled={pages.length === 0 || isGenerating}
              onClick={onDownload}
              className={`inline-flex items-center gap-2 rounded-xl px-5 py-2 text-sm font-semibold text-white shadow-sm transition-all disabled:cursor-not-allowed disabled:opacity-50 ${
                isColor
                  ? 'bg-gradient-to-r from-blue-600 to-purple-600 hover:from-blue-700 hover:to-purple-700'
                  : 'bg-slate-800 hover:bg-slate-900'
              }`}
            >
              <Download className="h-4 w-4" />
              Download {filename}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

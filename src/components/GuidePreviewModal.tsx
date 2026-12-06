import { useEffect, useRef, useState } from 'react';
import { BookOpen, Download, ExternalLink, Loader2, X } from 'lucide-react';
import {
  loadPdfForPreview,
  renderPdfPageToCanvas,
  type PdfDocumentProxy,
} from '../lib/pdfPreview';

const GUIDE_PDF_FILENAME = 'aicte xerox website guide.pdf';

function getGuidePdfUrl(): string {
  const baseUrl = import.meta.env?.BASE_URL ?? '/';
  const normalizedBase = baseUrl.endsWith('/') ? baseUrl : `${baseUrl}/`;
  return `${normalizedBase}${encodeURIComponent(GUIDE_PDF_FILENAME)}`;
}

interface GuidePageCanvasProps {
  pdfDoc: PdfDocumentProxy;
  pageNumber: number;
}

function GuidePageCanvas({ pdfDoc, pageNumber }: GuidePageCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const [rendered, setRendered] = useState(false);

  useEffect(() => {
    let cancelled = false;
    setRendered(false);

    async function render() {
      if (!canvasRef.current) return;
      try {
        await renderPdfPageToCanvas(pdfDoc, pageNumber, canvasRef.current, 760);
        if (!cancelled) {
          setRendered(true);
        }
      } catch {
        // Ignore render cancellation errors
      }
    }

    void render();
    return () => {
      cancelled = true;
    };
  }, [pdfDoc, pageNumber]);

  return (
    <div className="overflow-hidden rounded-xl border border-slate-200 bg-white shadow-sm">
      <div className="flex items-center justify-between border-b border-slate-100 bg-slate-50/70 px-4 py-2">
        <span className="text-xs font-semibold text-slate-600">
          Page {pageNumber} of {pdfDoc.numPages}
        </span>
      </div>
      <div className="relative flex min-h-[240px] items-center justify-center bg-white p-2 sm:p-4">
        {!rendered && (
          <div className="absolute inset-0 flex items-center justify-center bg-slate-50/80">
            <Loader2 className="h-6 w-6 animate-spin text-indigo-600" />
          </div>
        )}
        <canvas
          ref={canvasRef}
          className={`h-auto! w-full! rounded-lg transition-opacity duration-200 ${
            rendered ? 'opacity-100' : 'opacity-0'
          }`}
        />
      </div>
    </div>
  );
}

interface GuidePreviewModalProps {
  isOpen: boolean;
  onClose: () => void;
}

export function GuidePreviewModal({ isOpen, onClose }: GuidePreviewModalProps) {
  const [pdfDoc, setPdfDoc] = useState<PdfDocumentProxy | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const guidePdfUrl = getGuidePdfUrl();

  useEffect(() => {
    if (!isOpen) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isOpen, onClose]);

  useEffect(() => {
    if (!isOpen) return;

    let cancelled = false;
    let loadedDoc: PdfDocumentProxy | null = null;

    async function loadGuide() {
      setIsLoading(true);
      setError(null);
      try {
        const response = await fetch(guidePdfUrl);
        if (!response.ok) {
          throw new Error(`Failed to load guide PDF (HTTP ${response.status}).`);
        }
        const buffer = await response.arrayBuffer();
        const bytes = new Uint8Array(buffer);
        const doc = await loadPdfForPreview(bytes);
        if (cancelled) {
          void doc.cleanup();
          return;
        }
        loadedDoc = doc;
        setPdfDoc(doc);
      } catch (err) {
        if (!cancelled) {
          setError(
            err instanceof Error ? err.message : 'Unable to load the guide PDF.',
          );
        }
      } finally {
        if (!cancelled) {
          setIsLoading(false);
        }
      }
    }

    void loadGuide();

    return () => {
      cancelled = true;
      if (loadedDoc) {
        void loadedDoc.cleanup();
      }
      setPdfDoc(null);
    };
  }, [isOpen, guidePdfUrl]);

  if (!isOpen) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs animate-fade-in"
      onClick={onClose}
      role="dialog"
      aria-modal="true"
      aria-label="How to Make Report Guide Preview"
    >
      <div
        className="flex max-h-[90vh] w-full max-w-4xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl animate-modal-pop"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Modal Header */}
        <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50/80 px-5 py-4 sm:px-6">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-gradient-to-br from-indigo-600 to-purple-600 text-white shadow-xs">
              <BookOpen className="h-5 w-5" />
            </div>
            <div>
              <h3 className="text-base font-bold text-slate-900 sm:text-lg">
                How to Make Report — User Guidebook
              </h3>
              <p className="text-xs text-slate-500">{GUIDE_PDF_FILENAME}</p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-2 text-slate-500 transition-colors hover:bg-slate-200/70 hover:text-slate-800"
            aria-label="Close guide preview"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Modal Body */}
        <div className="flex-1 overflow-y-auto bg-slate-100/80 p-4 sm:p-6">
          {isLoading && (
            <div className="flex flex-col items-center justify-center gap-3 py-20">
              <Loader2 className="h-7 w-7 animate-spin text-indigo-600" />
              <p className="text-sm font-medium text-slate-600">
                Loading User Guidebook PDF...
              </p>
            </div>
          )}

          {error && !isLoading && (
            <div className="mx-auto max-w-md rounded-2xl border border-rose-200 bg-rose-50 p-6 text-center">
              <p className="text-sm font-semibold text-rose-800">{error}</p>
              <p className="mt-1 text-xs text-rose-600">
                You can still open or download the guide directly below.
              </p>
            </div>
          )}

          {pdfDoc && !isLoading && !error && (
            <div className="mx-auto flex max-w-3xl flex-col gap-5">
              {Array.from({ length: pdfDoc.numPages }, (_, i) => i + 1).map((pageNum) => (
                <GuidePageCanvas key={pageNum} pdfDoc={pdfDoc} pageNumber={pageNum} />
              ))}
            </div>
          )}
        </div>

        {/* Modal Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 bg-white px-5 py-4 sm:px-6">
          <p className="text-xs text-slate-500">
            Step-by-step workflow for report customization, PDF conversion, and separation.
          </p>
          <div className="flex flex-wrap items-center gap-2.5">
            <a
              href={guidePdfUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 sm:text-sm"
            >
              <ExternalLink className="h-4 w-4" />
              Open in New Tab
            </a>
            <a
              href={guidePdfUrl}
              download={GUIDE_PDF_FILENAME}
              className="inline-flex items-center gap-1.5 rounded-xl bg-gradient-to-r from-indigo-600 to-purple-600 px-4 py-2 text-xs font-semibold text-white shadow-sm transition-all hover:from-indigo-700 hover:to-purple-700 sm:text-sm"
            >
              <Download className="h-4 w-4" />
              Download Guide PDF
            </a>
            <button
              type="button"
              onClick={onClose}
              className="rounded-xl border border-slate-200 px-4 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-100 sm:text-sm"
            >
              Close
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

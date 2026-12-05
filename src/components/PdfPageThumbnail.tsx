import { useEffect, useRef, useState } from 'react';
import { Lock, Check } from 'lucide-react';
import { renderPdfPageToCanvas, type PdfDocumentProxy } from '../lib/pdfPreview';

interface PdfPageThumbnailProps {
  pdfDoc: PdfDocumentProxy;
  pageNumber: number;
  isColor: boolean;
  isMandatory: boolean;
  onToggle?: (pageNumber: number) => void;
  width?: number;
  interactive?: boolean;
}

export function PdfPageThumbnail({
  pdfDoc,
  pageNumber,
  isColor,
  isMandatory,
  onToggle,
  width = 156,
  interactive = true,
}: PdfPageThumbnailProps) {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const [rendered, setRendered] = useState(false);

  useEffect(() => {
    let cancelled = false;
    setRendered(false);

    async function render() {
      if (!canvasRef.current) return;
      try {
        await renderPdfPageToCanvas(pdfDoc, pageNumber, canvasRef.current, width);
        if (!cancelled) {
          setRendered(true);
        }
      } catch {
        // Ignore render cancellation errors when switching documents
      }
    }

    void render();
    return () => {
      cancelled = true;
    };
  }, [pdfDoc, pageNumber, width]);

  const canClick = interactive && !isMandatory && Boolean(onToggle);

  return (
    <button
      type="button"
      disabled={!canClick}
      onClick={() => canClick && onToggle?.(pageNumber)}
      title={
        isMandatory
          ? `Page ${pageNumber} (Always included in Color Zerox)`
          : canClick
            ? `Click to move Page ${pageNumber} to ${isColor ? 'Black & White' : 'Color'} Zerox`
            : `Page ${pageNumber}`
      }
      className={`group relative flex flex-col items-center rounded-xl border p-2.5 text-left transition-all duration-200 ${
        isColor
          ? 'border-indigo-300 bg-gradient-to-b from-indigo-50/80 to-purple-50/60 shadow-sm ring-1 ring-indigo-200/70'
          : 'border-slate-200 bg-white hover:border-slate-300'
      } ${canClick ? 'cursor-pointer hover:-translate-y-0.5 hover:shadow-md' : 'cursor-default'}`}
    >
      {/* Top status badge */}
      <div className="mb-2 flex w-full items-center justify-between gap-1">
        <span className="text-xs font-semibold text-slate-700">Page {pageNumber}</span>
        {isColor ? (
          <span className="inline-flex items-center gap-1 rounded-full bg-gradient-to-r from-blue-600 to-purple-600 px-2 py-0.5 text-[10px] font-semibold tracking-wide text-white shadow-xs">
            {isMandatory ? <Lock className="h-2.5 w-2.5" /> : <Check className="h-2.5 w-2.5" />}
            COLOR
          </span>
        ) : (
          <span className="inline-flex items-center rounded-full bg-slate-200 px-2 py-0.5 text-[10px] font-semibold tracking-wide text-slate-700">
            B&amp;W
          </span>
        )}
      </div>

      {/* Canvas container */}
      <div className="relative flex min-h-[180px] w-full items-center justify-center overflow-hidden rounded-lg border border-slate-200/80 bg-white shadow-inner">
        {!rendered && (
          <div className="absolute inset-0 flex items-center justify-center bg-slate-50">
            <div className="h-5 w-5 animate-spin rounded-full border-2 border-indigo-200 border-t-indigo-600" />
          </div>
        )}
        <canvas
          ref={canvasRef}
          className={`block max-w-full rounded transition-opacity duration-200 ${
            rendered ? 'opacity-100' : 'opacity-0'
          }`}
        />
      </div>

      {canClick && (
        <span className="mt-2 text-[11px] font-medium text-slate-500 opacity-0 transition-opacity group-hover:opacity-100">
          {isColor ? 'Click to set B&W' : 'Click to set Color'}
        </span>
      )}
      {isMandatory && interactive && (
        <span className="mt-2 text-[11px] font-medium text-indigo-600/80">
          First 4 locked
        </span>
      )}
    </button>
  );
}

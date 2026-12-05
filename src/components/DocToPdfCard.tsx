import { useRef, type ChangeEvent } from 'react';
import { FileText, ExternalLink, ArrowDownCircle } from 'lucide-react';

const ILOVEPDF_WORD_TO_PDF_URL = 'https://www.ilovepdf.com/word_to_pdf';

interface DocToPdfCardProps {
  onSendToSeparator: (pdfFile: File) => void;
  isProcessing?: boolean;
}

export function DocToPdfCard({
  onSendToSeparator,
  isProcessing = false,
}: DocToPdfCardProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const handleFileChange = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      onSendToSeparator(file);
    }
    e.target.value = '';
  };

  return (
    <section
      aria-label="DOC to PDF Converter"
      className="rounded-2xl border border-indigo-200/80 bg-gradient-to-r from-white via-blue-50/40 to-purple-50/50 p-5 shadow-xs sm:p-6"
    >
      <input
        ref={fileInputRef}
        type="file"
        accept="application/pdf,.pdf"
        onChange={handleFileChange}
        className="hidden"
        data-testid="doc-to-pdf-separator-input"
      />

      <div className="flex flex-col justify-between gap-4 lg:flex-row lg:items-center">
        <div className="flex items-start gap-3.5 sm:items-center">
          <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-gradient-to-br from-blue-600 to-purple-600 text-white shadow-sm">
            <FileText className="h-5 w-5" />
          </div>
          <div>
            <h2 className="text-base font-bold text-slate-900 sm:text-lg">
              DOC to PDF Converter
            </h2>
            <p className="mt-0.5 text-xs text-slate-600 sm:text-sm">
              Convert Word (<span className="font-medium">.doc / .docx</span>) files using{' '}
              <a
                href={ILOVEPDF_WORD_TO_PDF_URL}
                target="_blank"
                rel="noopener noreferrer"
                className="font-semibold text-indigo-600 underline decoration-indigo-300 underline-offset-2 hover:text-indigo-700"
              >
                iLovePDF Word to PDF
              </a>
              , then send the converted PDF to the Xerox Separator.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <a
            href={ILOVEPDF_WORD_TO_PDF_URL}
            target="_blank"
            rel="noopener noreferrer"
            className="inline-flex items-center gap-2 rounded-xl bg-gradient-to-r from-blue-600 to-purple-600 px-4 py-2.5 text-xs font-semibold text-white shadow-xs transition-all hover:from-blue-700 hover:to-purple-700 hover:shadow-sm sm:text-sm"
          >
            <ExternalLink className="h-4 w-4" />
            Open DOC to PDF Converter
          </a>

          <button
            type="button"
            disabled={isProcessing}
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-2 rounded-xl bg-slate-900 px-4 py-2.5 text-xs font-semibold text-white shadow-xs transition-colors hover:bg-slate-800 disabled:opacity-50 sm:text-sm"
          >
            <ArrowDownCircle className="h-4 w-4" />
            Send to Xerox Separator
          </button>
        </div>
      </div>
    </section>
  );
}

import mammoth from 'mammoth';
import { jsPDF } from 'jspdf';
import html2canvas from 'html2canvas-pro';

export type PdfPageFormat = 'a4' | 'letter';

export interface DocxConversionResult {
  pdfBytes: Uint8Array;
  pdfFileName: string;
  pageCount: number;
  htmlPreview: string;
  warnings: string[];
}

const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/**
 * Derives a clean .pdf filename from a .docx filename.
 */
export function getPdfFilenameFromDocx(docxFilename: string): string {
  const trimmed = docxFilename.trim() || 'document.docx';
  if (/\.docx$/i.test(trimmed)) {
    return trimmed.replace(/\.docx$/i, '.pdf');
  }
  return `${trimmed}.pdf`;
}

/**
 * Validates that a File is a .docx document (by extension/MIME and ZIP header).
 */
export async function validateDocxFile(file: File): Promise<ArrayBuffer> {
  const hasDocxExt = /\.docx$/i.test(file.name);
  const hasDocxMime = file.type === DOCX_MIME || file.type === '';

  if (!hasDocxExt && !hasDocxMime) {
    if (/\.doc$/i.test(file.name)) {
      throw new Error(
        'Legacy .doc files are not supported. Please save the document as .docx and try again.',
      );
    }
    throw new Error('Invalid file format. Please upload a .docx Word document.');
  }

  const buffer = await file.arrayBuffer();
  validateDocxBuffer(buffer);
  return buffer;
}

/**
 * Validates raw ArrayBuffer bytes for a .docx (ZIP/OOXML) signature.
 */
export function validateDocxBuffer(buffer: ArrayBuffer): void {
  if (buffer.byteLength < 4) {
    throw new Error('The selected .docx file is empty or corrupted.');
  }
  const view = new Uint8Array(buffer, 0, 4);
  // .docx is a ZIP archive starting with PK\x03\x04
  if (view[0] !== 0x50 || view[1] !== 0x4b || view[2] !== 0x03 || view[3] !== 0x04) {
    throw new Error('The file does not appear to be a valid .docx document.');
  }
}

const DOCUMENT_STYLE_CSS = `
  .docx-render-root {
    font-family: 'Segoe UI', Arial, Helvetica, sans-serif;
    font-size: 14px;
    line-height: 1.6;
    color: #1e293b;
    background: #ffffff;
    word-wrap: break-word;
  }
  .docx-render-root h1 { font-size: 24px; font-weight: 700; margin: 0 0 12px; color: #0f172a; }
  .docx-render-root h2 { font-size: 20px; font-weight: 700; margin: 18px 0 10px; color: #0f172a; }
  .docx-render-root h3 { font-size: 16px; font-weight: 600; margin: 14px 0 8px; color: #1e293b; }
  .docx-render-root p { margin: 0 0 10px; }
  .docx-render-root ul, .docx-render-root ol { margin: 0 0 12px 24px; padding: 0; }
  .docx-render-root li { margin-bottom: 4px; }
  .docx-render-root table {
    width: 100%;
    border-collapse: collapse;
    margin: 12px 0;
    font-size: 13px;
  }
  .docx-render-root th, .docx-render-root td {
    border: 1px solid #cbd5e1;
    padding: 6px 10px;
    text-align: left;
    vertical-align: top;
  }
  .docx-render-root th {
    background-color: #f1f5f9;
    font-weight: 600;
  }
  .docx-render-root img {
    max-width: 100%;
    height: auto;
    margin: 8px 0;
  }
  .docx-render-root blockquote {
    border-left: 3px solid #6366f1;
    margin: 10px 0;
    padding: 4px 12px;
    color: #475569;
    background: #f8fafc;
  }
`;

/**
 * Converts a .docx ArrayBuffer to clean HTML using Mammoth.
 */
export async function convertDocxBufferToHtml(
  buffer: ArrayBuffer,
): Promise<{ html: string; warnings: string[] }> {
  validateDocxBuffer(buffer);
  const result = await mammoth.convertToHtml({ arrayBuffer: buffer });
  const warnings = result.messages
    .filter((m) => m.type === 'warning')
    .map((m) => m.message);
  return {
    html: result.value || '<p>(Empty document)</p>',
    warnings,
  };
}

/**
 * Converts a .docx File into a downloadable multi-page PDF Uint8Array
 * completely locally in the browser.
 */
export async function convertDocxToPdf(
  file: File,
  pageFormat: PdfPageFormat = 'a4',
): Promise<DocxConversionResult> {
  const buffer = await validateDocxFile(file);
  const { html, warnings } = await convertDocxBufferToHtml(buffer);

  // Create an isolated offscreen container for rendering
  const wrapper = document.createElement('div');
  wrapper.style.position = 'fixed';
  wrapper.style.left = '-99999px';
  wrapper.style.top = '0';
  wrapper.style.width = '720px';
  wrapper.style.backgroundColor = '#ffffff';
  wrapper.style.padding = '32px';
  wrapper.style.boxSizing = 'border-box';

  const styleEl = document.createElement('style');
  styleEl.textContent = DOCUMENT_STYLE_CSS;
  wrapper.appendChild(styleEl);

  const contentEl = document.createElement('div');
  contentEl.className = 'docx-render-root';
  contentEl.innerHTML = html;
  wrapper.appendChild(contentEl);

  document.body.appendChild(wrapper);

  try {
    const canvas = await html2canvas(wrapper, {
      scale: 2,
      useCORS: true,
      backgroundColor: '#ffffff',
      logging: false,
    });

    const doc = new jsPDF({
      unit: 'pt',
      format: pageFormat,
      orientation: 'portrait',
    });

    const pageWidthPt = doc.internal.pageSize.getWidth();
    const pageHeightPt = doc.internal.pageSize.getHeight();
    const marginPt = 28;
    const printableWidthPt = pageWidthPt - marginPt * 2;
    const printableHeightPt = pageHeightPt - marginPt * 2;

    // Height of one PDF page in source canvas pixels
    const pxPerPt = canvas.width / printableWidthPt;
    const sliceHeightPx = Math.floor(printableHeightPt * pxPerPt);

    let offsetPx = 0;
    let pageCount = 0;

    while (offsetPx < canvas.height) {
      const currentSlicePx = Math.min(sliceHeightPx, canvas.height - offsetPx);
      const pageCanvas = document.createElement('canvas');
      pageCanvas.width = canvas.width;
      pageCanvas.height = currentSlicePx;

      const ctx = pageCanvas.getContext('2d');
      if (ctx) {
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, pageCanvas.width, pageCanvas.height);
        ctx.drawImage(
          canvas,
          0,
          offsetPx,
          canvas.width,
          currentSlicePx,
          0,
          0,
          canvas.width,
          currentSlicePx,
        );
      }

      if (pageCount > 0) {
        doc.addPage(pageFormat, 'portrait');
      }

      const sliceHeightPt = currentSlicePx / pxPerPt;
      const imgData = pageCanvas.toDataURL('image/png');
      doc.addImage(
        imgData,
        'PNG',
        marginPt,
        marginPt,
        printableWidthPt,
        sliceHeightPt,
        undefined,
        'FAST',
      );

      offsetPx += currentSlicePx;
      pageCount += 1;
    }

    const arrayBuffer = doc.output('arraybuffer');
    return {
      pdfBytes: new Uint8Array(arrayBuffer),
      pdfFileName: getPdfFilenameFromDocx(file.name),
      pageCount: Math.max(1, pageCount),
      htmlPreview: html,
      warnings,
    };
  } finally {
    wrapper.remove();
  }
}

import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker;

export type PdfDocumentProxy = pdfjsLib.PDFDocumentProxy;

/**
 * Loads a PDF document with PDF.js from raw bytes.
 * Clones the buffer so the caller's Uint8Array is never detached by worker transfer.
 */
export async function loadPdfForPreview(bytes: Uint8Array): Promise<PdfDocumentProxy> {
  const loadingTask = pdfjsLib.getDocument({
    data: bytes.slice(),
  });
  return loadingTask.promise;
}

/**
 * Renders a 1-based page from a PDFDocumentProxy into a target HTMLCanvasElement.
 */
export async function renderPdfPageToCanvas(
  pdfDoc: PdfDocumentProxy,
  pageNumber: number,
  canvas: HTMLCanvasElement,
  targetWidth: number = 220,
): Promise<void> {
  const page = await pdfDoc.getPage(pageNumber);
  const unscaledViewport = page.getViewport({ scale: 1 });
  const devicePixelRatio = Math.min(window.devicePixelRatio || 1, 2);
  const scale = (targetWidth / unscaledViewport.width) * devicePixelRatio;
  const viewport = page.getViewport({ scale });

  canvas.width = Math.floor(viewport.width);
  canvas.height = Math.floor(viewport.height);
  canvas.style.width = `${targetWidth}px`;
  canvas.style.height = `${Math.floor((unscaledViewport.height / unscaledViewport.width) * targetWidth)}px`;

  const context = canvas.getContext('2d');
  if (!context) {
    return;
  }

  await page.render({
    canvasContext: context,
    viewport,
    canvas,
  }).promise;
}

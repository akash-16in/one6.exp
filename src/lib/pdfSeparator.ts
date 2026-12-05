import { PDFDocument } from 'pdf-lib';

export const DEFAULT_MANDATORY_FIRST_PAGES = 4;
export const DEFAULT_ADDITIONAL_COLOR_PAGES = [9, 10, 12, 15, 17, 19] as const;

export const COLOR_OUTPUT_FILENAME = 'Color Zerox.pdf';
export const BW_OUTPUT_FILENAME = 'Black and White Zerox.pdf';

export interface PageSeparationResult {
  totalPages: number;
  colorPages: number[];
  bwPages: number[];
  outOfRangePages: number[];
}

export interface ParsedPageInput {
  pages: number[];
  invalidTokens: string[];
}

export interface SeparatedPdfOutputs {
  colorPdfBytes: Uint8Array | null;
  bwPdfBytes: Uint8Array | null;
}

/**
 * Computes the Color Zerox and Black & White Zerox page lists.
 * Always includes the first `mandatoryFirstCount` pages (up to `totalPages`),
 * merges `selectedAdditionalPages` without duplicates, preserves ascending
 * original page order, and reports any selected pages exceeding `totalPages`.
 */
export function computePageSeparation(
  totalPages: number,
  selectedAdditionalPages: readonly number[] = DEFAULT_ADDITIONAL_COLOR_PAGES,
  mandatoryFirstCount: number = DEFAULT_MANDATORY_FIRST_PAGES,
): PageSeparationResult {
  if (!Number.isInteger(totalPages) || totalPages < 1) {
    throw new Error('PDF must contain at least 1 page.');
  }

  const colorSet = new Set<number>();
  const outOfRangeSet = new Set<number>();

  const mandatoryLimit = Math.min(Math.max(0, mandatoryFirstCount), totalPages);
  for (let p = 1; p <= mandatoryLimit; p += 1) {
    colorSet.add(p);
  }

  for (const page of selectedAdditionalPages) {
    if (!Number.isInteger(page) || page < 1) {
      continue;
    }
    if (page > totalPages) {
      outOfRangeSet.add(page);
    } else {
      colorSet.add(page);
    }
  }

  const colorPages = Array.from(colorSet).sort((a, b) => a - b);
  const bwPages: number[] = [];
  for (let p = 1; p <= totalPages; p += 1) {
    if (!colorSet.has(p)) {
      bwPages.push(p);
    }
  }

  const outOfRangePages = Array.from(outOfRangeSet).sort((a, b) => a - b);

  return {
    totalPages,
    colorPages,
    bwPages,
    outOfRangePages,
  };
}

/**
 * Parses a comma-separated list of page numbers or ranges (e.g. "3, 4, 6, 9-11, 13").
 */
export function parsePageSelectionInput(input: string): ParsedPageInput {
  const pagesSet = new Set<number>();
  const invalidTokens: string[] = [];

  const tokens = input
    .split(',')
    .map((t) => t.trim())
    .filter(Boolean);

  for (const token of tokens) {
    const rangeMatch = /^(\d+)\s*-\s*(\d+)$/.exec(token);
    if (rangeMatch) {
      const start = Number(rangeMatch[1]);
      const end = Number(rangeMatch[2]);
      if (start >= 1 && end >= start && end - start <= 2000) {
        for (let p = start; p <= end; p += 1) {
          pagesSet.add(p);
        }
      } else {
        invalidTokens.push(token);
      }
      continue;
    }

    if (/^\d+$/.test(token)) {
      const num = Number(token);
      if (num >= 1) {
        pagesSet.add(num);
      } else {
        invalidTokens.push(token);
      }
      continue;
    }

    invalidTokens.push(token);
  }

  return {
    pages: Array.from(pagesSet).sort((a, b) => a - b),
    invalidTokens,
  };
}

/**
 * Validates raw PDF bytes by checking the PDF header signature and loading with pdf-lib.
 */
export async function validatePdfBytes(bytes: Uint8Array): Promise<{ pageCount: number }> {
  if (bytes.byteLength < 5) {
    throw new Error('The selected file is empty or too small to be a valid PDF.');
  }

  const header = new TextDecoder('ascii').decode(bytes.subarray(0, 5));
  if (header !== '%PDF-') {
    throw new Error('Invalid file format. Please upload a valid PDF document.');
  }

  try {
    const doc = await PDFDocument.load(bytes, { ignoreEncryption: false });
    const pageCount = doc.getPageCount();
    if (pageCount < 1) {
      throw new Error('The uploaded PDF has no pages.');
    }
    return { pageCount };
  } catch (err) {
    const message = err instanceof Error ? err.message : '';
    if (message.toLowerCase().includes('encrypt')) {
      throw new Error('Password-protected or encrypted PDFs are not supported. Please unlock the PDF first.');
    }
    if (message.includes('no pages')) {
      throw err;
    }
    throw new Error('Could not read the PDF file. It may be corrupted or unsupported.');
  }
}

async function copySelectedPages(srcDoc: PDFDocument, oneBasedPages: number[]): Promise<Uint8Array | null> {
  if (oneBasedPages.length === 0) {
    return null;
  }

  const outDoc = await PDFDocument.create();
  const zeroBasedIndices = oneBasedPages.map((p) => p - 1);
  const copiedPages = await outDoc.copyPages(srcDoc, zeroBasedIndices);
  for (const page of copiedPages) {
    outDoc.addPage(page);
  }

  return outDoc.save();
}

/**
 * Generates lossless Color Zerox and Black & White Zerox PDF documents
 * in the browser without altering resolution, fonts, vectors, or text.
 */
export async function generateSeparatedPdfs(
  sourceBytes: Uint8Array,
  colorPages: number[],
  bwPages: number[],
): Promise<SeparatedPdfOutputs> {
  const srcDoc = await PDFDocument.load(sourceBytes, { ignoreEncryption: false });

  const [colorPdfBytes, bwPdfBytes] = await Promise.all([
    copySelectedPages(srcDoc, colorPages),
    copySelectedPages(srcDoc, bwPages),
  ]);

  return {
    colorPdfBytes,
    bwPdfBytes,
  };
}

/**
 * Formats byte count into a human-readable string (KB / MB).
 */
export function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

/**
 * Triggers a browser file download for a Uint8Array PDF buffer.
 */
export function downloadPdfBytes(bytes: Uint8Array, filename: string): void {
  const copy = new Uint8Array(bytes);
  const blob = new Blob([copy], { type: 'application/pdf' });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

import { describe, expect, it } from 'vitest';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import {
  computePageSeparation,
  generateSeparatedPdfs,
  parsePageSelectionInput,
  validatePdfBytes,
} from './pdfSeparator';

async function createSamplePdf(pageCount: number): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);

  for (let i = 1; i <= pageCount; i += 1) {
    const page = doc.addPage([595, 842]);
    page.drawText(`Sample Page ${i}`, {
      x: 50,
      y: 750,
      size: 24,
      font,
    });
  }

  return doc.save();
}

describe('computePageSeparation', () => {
  it('separates a 20-page PDF into exact Color and Black & White Zerox pages', () => {
    const result = computePageSeparation(20);

    expect(result.colorPages).toEqual([1, 2, 3, 4, 9, 10, 12, 15, 17, 19]);
    expect(result.bwPages).toEqual([5, 6, 7, 8, 11, 13, 14, 16, 18, 20]);
    expect(result.outOfRangePages).toEqual([]);

    const combined = [...result.colorPages, ...result.bwPages].sort((a, b) => a - b);
    expect(combined).toEqual(Array.from({ length: 20 }, (_, i) => i + 1));
    expect(new Set(combined).size).toBe(20);
  });

  it('skips out-of-range pages and reports them for a 15-page PDF', () => {
    const result = computePageSeparation(15);

    expect(result.colorPages).toEqual([1, 2, 3, 4, 9, 10, 12, 15]);
    expect(result.bwPages).toEqual([5, 6, 7, 8, 11, 13, 14]);
    expect(result.outOfRangePages).toEqual([17, 19]);
  });

  it('handles PDFs with fewer than 4 pages gracefully', () => {
    const result = computePageSeparation(3);

    expect(result.colorPages).toEqual([1, 2, 3]);
    expect(result.bwPages).toEqual([]);
    expect(result.outOfRangePages).toEqual([9, 10, 12, 15, 17, 19]);
  });
});

describe('parsePageSelectionInput', () => {
  it('parses comma-separated numbers and ranges without duplicates', () => {
    const parsed = parsePageSelectionInput('3, 4, 6, 9-11, 13, 6');
    expect(parsed.pages).toEqual([3, 4, 6, 9, 10, 11, 13]);
    expect(parsed.invalidTokens).toEqual([]);
  });

  it('reports invalid tokens', () => {
    const parsed = parsePageSelectionInput('3, abc, 0, 12-10');
    expect(parsed.pages).toEqual([3]);
    expect(parsed.invalidTokens).toEqual(['abc', '0', '12-10']);
  });
});

describe('validatePdfBytes & generateSeparatedPdfs', () => {
  it('rejects non-PDF bytes', async () => {
    const fakeBytes = new TextEncoder().encode('Hello world');
    await expect(validatePdfBytes(fakeBytes)).rejects.toThrow(/Invalid file format/i);
  });

  it('generates valid Color Zerox and Black & White Zerox PDFs for a 15-page PDF', async () => {
    const sourceBytes = await createSamplePdf(15);
    const { pageCount } = await validatePdfBytes(sourceBytes);
    expect(pageCount).toBe(15);

    const separation = computePageSeparation(pageCount);
    const { colorPdfBytes, bwPdfBytes } = await generateSeparatedPdfs(
      sourceBytes,
      separation.colorPages,
      separation.bwPages,
    );

    expect(colorPdfBytes).not.toBeNull();
    expect(bwPdfBytes).not.toBeNull();

    const colorDoc = await PDFDocument.load(colorPdfBytes!);
    const bwDoc = await PDFDocument.load(bwPdfBytes!);

    expect(colorDoc.getPageCount()).toBe(8);
    expect(bwDoc.getPageCount()).toBe(7);

    // Verify original dimensions are preserved
    expect(colorDoc.getPage(0).getSize()).toEqual({ width: 595, height: 842 });
    expect(bwDoc.getPage(0).getSize()).toEqual({ width: 595, height: 842 });
  });
});

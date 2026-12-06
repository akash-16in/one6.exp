// @vitest-environment jsdom
// @ts-expect-error Node built-in used in Vitest test without @types/node
import { readFile } from 'node:fs/promises';
// @ts-expect-error Node built-in used in Vitest test without @types/node
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  fillWorkContentDocx,
  validateWorkContentInputs,
} from './workContentDocx';

declare const process: { cwd: () => string };

describe('workContentDocx (public/2.docx)', () => {
  it('validates numerical inputs and rejects negative, empty, or invalid entries', () => {
    const emptyResult = validateWorkContentInputs({
      swachh_bharat: '',
      appropriate_technology: '10',
      helping_students: '8',
      digital_transaction: '7',
      food_preservation: '5',
    });
    expect(emptyResult.valid).toBe(false);
    expect(emptyResult.errors.swachh_bharat).toBeTruthy();

    const negativeResult = validateWorkContentInputs({
      swachh_bharat: '-5',
      appropriate_technology: '10',
      helping_students: '8',
      digital_transaction: '7',
      food_preservation: '5',
    });
    expect(negativeResult.valid).toBe(false);
    expect(negativeResult.errors.swachh_bharat).toBeTruthy();

    const invalidTextResult = validateWorkContentInputs({
      swachh_bharat: '5',
      appropriate_technology: 'abc',
      helping_students: '8',
      digital_transaction: '7',
      food_preservation: '5',
    });
    expect(invalidTextResult.valid).toBe(false);
    expect(invalidTextResult.errors.appropriate_technology).toBeTruthy();

    const validResult = validateWorkContentInputs({
      swachh_bharat: '5',
      appropriate_technology: '10',
      helping_students: '8',
      digital_transaction: '7',
      food_preservation: '5',
    });
    expect(validResult.valid).toBe(true);
    expect(validResult.total).toBe(35);
    expect(validResult.values).toEqual({
      swachh_bharat: 5,
      appropriate_technology: 10,
      helping_students: 8,
      digital_transaction: 7,
      food_preservation: 5,
    });
  });

  it('fills public/2.docx accurately while preserving original structure and placing total beside 45', async () => {
    const docPath = resolve(process.cwd(), 'public/2.docx');
    const originalBytes = new Uint8Array(await readFile(docPath));
    const originalZip = await JSZip.loadAsync(originalBytes);

    const result = await fillWorkContentDocx(originalBytes, {
      swachh_bharat: 5,
      appropriate_technology: 10,
      helping_students: 8,
      digital_transaction: 7,
      food_preservation: 5,
    });

    expect(result.total).toBe(35);
    expect(result.filledRows).toHaveLength(5);

    const outZip = await JSZip.loadAsync(result.bytes);
    const getFileNames = (z: JSZip) =>
      Object.values(z.files)
        .filter((entry) => !entry.dir)
        .map((entry) => entry.name)
        .sort();
    expect(getFileNames(outZip)).toEqual(getFileNames(originalZip));

    const outXml = await outZip.file('word/document.xml')!.async('string');
    const parsed = new DOMParser().parseFromString(outXml, 'application/xml');

    const tbl = parsed.getElementsByTagName('w:tbl')[0];
    expect(tbl).toBeTruthy();

    const rows = Array.from(tbl.childNodes).filter(
      (n): n is Element => n.nodeType === 1 && (n as Element).tagName === 'w:tr',
    );
    expect(rows).toHaveLength(7);

    const getRowTexts = (row: Element) => {
      const cells = Array.from(row.childNodes).filter(
        (n): n is Element => n.nodeType === 1 && (n as Element).tagName === 'w:tc',
      );
      return cells.map((cell) =>
        Array.from(cell.getElementsByTagName('w:t'))
          .map((t) => t.textContent ?? '')
          .join('')
          .trim(),
      );
    };

    // Row 1: Swachh Bharat Abhiyan -> 5
    expect(getRowTexts(rows[1])[1]).toBe('Swachh Bharat Abhiyan');
    expect(getRowTexts(rows[1])[4]).toBe('5');

    // Row 2: Digital Transactions -> 7
    expect(getRowTexts(rows[2])[1]).toBe('Digital Transactions');
    expect(getRowTexts(rows[2])[4]).toBe('7');

    // Row 3: Helping Local Students -> 8
    expect(getRowTexts(rows[3])[1]).toBe('Helping Local Students');
    expect(getRowTexts(rows[3])[4]).toBe('8');

    // Row 4: Food Preservation and Packaging -> 5
    expect(getRowTexts(rows[4])[1]).toBe('Food Preservation and Packaging');
    expect(getRowTexts(rows[4])[4]).toBe('5');

    // Row 5: Promotion of New Technologies -> 10
    expect(getRowTexts(rows[5])[1]).toBe('Promotion of New Technologies');
    expect(getRowTexts(rows[5])[4]).toBe('10');

    // Row 6: TOTAL ACTIVITY POINTS EARNED | 45 | 35
    const totalRowTexts = getRowTexts(rows[6]);
    expect(totalRowTexts[0]).toBe('TOTAL ACTIVITY POINTS EARNED');
    expect(totalRowTexts[1]).toBe('45');
    expect(totalRowTexts[2]).toBe('35');
  });
});

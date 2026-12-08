import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  buildCoverPageFilename,
  fillCoverPageDocx,
  validateCoverPageInputs,
} from './coverPageDocx';

const REFERENCE_DOCX_PATH = path.resolve(process.cwd(), 'public', '99.docx');

describe('coverPageDocx (public/99.docx)', () => {
  it('validates missing and valid Student Name and USN inputs', () => {
    const emptyResult = validateCoverPageInputs({ studentName: '   ', usn: '' });
    expect(emptyResult.valid).toBe(false);
    expect(emptyResult.errors.studentName).toBeDefined();
    expect(emptyResult.errors.usn).toBeDefined();
    expect(emptyResult.values).toBeNull();

    const missingUsn = validateCoverPageInputs({ studentName: 'Aarav Sharma', usn: ' ' });
    expect(missingUsn.valid).toBe(false);
    expect(missingUsn.errors.studentName).toBeUndefined();
    expect(missingUsn.errors.usn).toBeDefined();

    const valid = validateCoverPageInputs({
      studentName: '  Aarav Sharma  ',
      usn: '  3BK23CD001  ',
    });
    expect(valid.valid).toBe(true);
    expect(valid.values).toEqual({
      studentName: 'Aarav Sharma',
      usn: '3BK23CD001',
    });
  });

  it('builds a clean Cover_Page_[USN].docx filename', () => {
    expect(buildCoverPageFilename('3BK23CD001')).toBe('Cover_Page_3BK23CD001.docx');
    expect(buildCoverPageFilename(' 3BK/23:CD 001 ')).toBe('Cover_Page_3BK_23_CD_001.docx');
  });

  it('replaces only NAME and USN in public/99.docx while preserving formatting and structure', async () => {
    const originalBytes = new Uint8Array(fs.readFileSync(REFERENCE_DOCX_PATH));
    const originalZip = await JSZip.loadAsync(originalBytes);
    const originalEntries = Object.keys(originalZip.files)
      .filter((k) => !originalZip.files[k].dir)
      .sort();
    const originalDocXml = await originalZip.file('word/document.xml')!.async('string');

    const result = await fillCoverPageDocx(originalBytes, {
      studentName: 'Rohan & Priya <Test>',
      usn: '3BK23CD042',
    });

    expect(result.filename).toBe('Cover_Page_3BK23CD042.docx');

    const updatedZip = await JSZip.loadAsync(result.bytes);
    const updatedEntries = Object.keys(updatedZip.files)
      .filter((k) => !updatedZip.files[k].dir)
      .sort();
    expect(updatedEntries).toEqual(originalEntries);

    const updatedDocXml = await updatedZip.file('word/document.xml')!.async('string');

    // Original placeholders are replaced
    expect(updatedDocXml).not.toContain('>NAME</w:t>');
    expect(updatedDocXml).not.toContain('>USN</w:t>');

    // Escaped XML text is present inside the original formatted runs
    expect(updatedDocXml).toContain('Rohan &amp; Priya &lt;Test&gt;</w:t>');
    expect(updatedDocXml).toContain('3BK23CD042</w:t>');

    // Surrounding run formatting (bold, purple color 6E2F9E, 12pt sz=24) is preserved
    expect(updatedDocXml).toContain(
      '<w:rPr><w:b/><w:color w:val="6E2F9E"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">Rohan &amp; Priya &lt;Test&gt;</w:t>',
    );
    expect(updatedDocXml).toContain(
      '<w:rPr><w:b/><w:color w:val="6E2F9E"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">3BK23CD042</w:t>',
    );

    // Rest of document.xml is untouched (e.g. college name, certificate text, faculty names)
    expect(updatedDocXml).toContain('Bheemanna');
    expect(updatedDocXml).toContain('CERTIFICATE');
    expect(updatedDocXml.length).toBeGreaterThan(originalDocXml.length);
  });

  it('works repeatedly for different students without mutating the original template', async () => {
    const originalBytes = new Uint8Array(fs.readFileSync(REFERENCE_DOCX_PATH));

    const first = await fillCoverPageDocx(originalBytes, {
      studentName: 'Student One',
      usn: '3BK23CD001',
    });
    const second = await fillCoverPageDocx(originalBytes, {
      studentName: 'Student Two',
      usn: '3BK23CD002',
    });

    const firstXml = await (await JSZip.loadAsync(first.bytes))
      .file('word/document.xml')!
      .async('string');
    const secondXml = await (await JSZip.loadAsync(second.bytes))
      .file('word/document.xml')!
      .async('string');

    expect(firstXml).toContain('Student One');
    expect(firstXml).toContain('3BK23CD001');
    expect(firstXml).not.toContain('Student Two');

    expect(secondXml).toContain('Student Two');
    expect(secondXml).toContain('3BK23CD002');
    expect(secondXml).not.toContain('Student One');
  });
});

import { describe, expect, it } from 'vitest';
import {
  getPdfFilenameFromDocx,
  validateDocxBuffer,
  validateDocxFile,
} from './docxToPdf';

describe('getPdfFilenameFromDocx', () => {
  it('replaces .docx extension case-insensitively with .pdf', () => {
    expect(getPdfFilenameFromDocx('report.docx')).toBe('report.pdf');
    expect(getPdfFilenameFromDocx('Assignment.DOCX')).toBe('Assignment.pdf');
    expect(getPdfFilenameFromDocx('notes')).toBe('notes.pdf');
  });
});

describe('validateDocxBuffer', () => {
  it('accepts valid ZIP/OOXML magic bytes', () => {
    const valid = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00]).buffer;
    expect(() => validateDocxBuffer(valid)).not.toThrow();
  });

  it('rejects empty or non-DOCX buffers', () => {
    expect(() => validateDocxBuffer(new ArrayBuffer(2))).toThrow(/empty or corrupted/i);
    const fake = new TextEncoder().encode('%PDF-1.7').buffer;
    expect(() => validateDocxBuffer(fake)).toThrow(/valid \.docx/i);
  });
});

describe('validateDocxFile', () => {
  it('rejects legacy .doc and non-docx files', async () => {
    const legacyDoc = new File([new Uint8Array([0xd0, 0xcf, 0x11, 0xe0])], 'old.doc', {
      type: 'application/msword',
    });
    await expect(validateDocxFile(legacyDoc)).rejects.toThrow(/Legacy \.doc/i);

    const textFile = new File(['hello'], 'notes.txt', { type: 'text/plain' });
    await expect(validateDocxFile(textFile)).rejects.toThrow(/Invalid file format/i);
  });

  it('accepts a valid .docx file with ZIP header', async () => {
    const docxFile = new File(
      [new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00])],
      'sample.docx',
      {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      },
    );
    const buffer = await validateDocxFile(docxFile);
    expect(buffer.byteLength).toBe(6);
  });
});

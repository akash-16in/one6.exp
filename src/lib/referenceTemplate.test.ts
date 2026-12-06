// @vitest-environment jsdom
// @ts-expect-error Node built-in used in Vitest test without @types/node
import { readFileSync } from 'node:fs';
// @ts-expect-error Node built-in used in Vitest test without @types/node
import { resolve } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import {
  REPORT_ACTIVITIES,
  analyzeDocxTemplate,
  generateCustomizedDocx,
  type ActivityPhotoInputs,
} from './docxActivityReport';
import {
  DEFAULT_MASTER_TEMPLATE_LABEL,
  REFERENCE_TEMPLATE_FILENAME,
  buildReferenceAicteTemplateBytes,
  buildReferenceAicteTemplateFile,
  migrateDocxForReportBuilder,
} from './referenceTemplate';

declare const process: { cwd: () => string };

const ONE_DOCX_PATH = resolve(process.cwd(), 'public/1.docx');

function mockFetchWithPublicOneDocx() {
  const bytes = new Uint8Array(readFileSync(ONE_DOCX_PATH));
  vi.stubGlobal(
    'fetch',
    vi.fn(async () => ({
      ok: true,
      status: 200,
      arrayBuffer: async () => bytes.buffer.slice(0),
    })),
  );
  return bytes;
}

describe('referenceTemplate (public/1.docx)', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('loads the exact public/1.docx bytes and works seamlessly with Report Builder', async () => {
    const rawBytes = mockFetchWithPublicOneDocx();
    const fetchedBytes = await buildReferenceAicteTemplateBytes();
    expect(fetchedBytes.byteLength).toBe(rawBytes.byteLength);

    const zip = await JSZip.loadAsync(fetchedBytes);
    expect(zip.file('word/document.xml')).not.toBeNull();
    expect(zip.file('word/_rels/document.xml.rels')).not.toBeNull();

    const templateFile = await buildReferenceAicteTemplateFile();
    expect(templateFile.name).toBe(REFERENCE_TEMPLATE_FILENAME);

    const { analysis } = await analyzeDocxTemplate(templateFile);
    expect(analysis.namePlaceholderCount).toBeGreaterThanOrEqual(4);
    expect(analysis.usnPlaceholderCount).toBeGreaterThanOrEqual(4);

    // Every single one of the 5 activities must detect 2/2 slots (10 total) on public/1.docx
    for (const act of REPORT_ACTIVITIES) {
      expect(analysis.activitySlots[act.id]).toHaveLength(2);
    }

    // Upload 10 distinct images and verify byte-for-byte preservation & unique rId mapping
    const photos: ActivityPhotoInputs = {};
    const expectedBytesByKey = new Map<string, Uint8Array>();
    let seed = 1;
    for (const act of REPORT_ACTIVITIES) {
      const makePhoto = (slotNum: number) => {
        const payload = new Uint8Array([0xff, 0xd8, 0xff, 0xe0, seed++, slotNum, 0xaa, 0xbb]);
        const file = new File([payload], `${act.id}_${slotNum}.jpg`, { type: 'image/jpeg' });
        expectedBytesByKey.set(`${act.id}_${slotNum}`, payload);
        return file;
      };
      photos[act.id] = [makePhoto(1), makePhoto(2)];
    }

    const generated = await generateCustomizedDocx({
      sourceFile: templateFile,
      studentName: 'Priya Nair',
      usn: '1RV22CS042',
      photos,
      analysis,
    });
    expect(generated.outputFileName).toBe('AICTE_Activity_Reference_Template_1RV22CS042.docx');

    const outZip = await JSZip.loadAsync(generated.docxBytes);
    const outXml = await outZip.file('word/document.xml')!.async('string');
    expect(outXml).toContain('Priya Nair');
    expect(outXml).toContain('1RV22CS042');

    // No drawing in Chapter 2 should still point to the old shared placeholder rId14
    const chapter2Xml = outXml.slice(outXml.indexOf('CHAPTER 2'));
    expect(chapter2Xml).not.toContain('r:embed="rId14"');

    // Verify all 10 uploaded images are stored byte-for-byte unmodified
    for (const act of REPORT_ACTIVITIES) {
      const cleanId = act.id.replace(/[^a-zA-Z0-9]/g, '_');
      for (const slotNum of [1, 2]) {
        const stored = await outZip
          .file(`word/media/act_${cleanId}_${slotNum}.jpg`)!
          .async('uint8array');
        expect(Array.from(stored)).toEqual(
          Array.from(expectedBytesByKey.get(`${act.id}_${slotNum}`)!),
        );
      }
    }
  });

  it('migrates public/1.docx into Report Builder using default master and supports custom master DOCX', async () => {
    mockFetchWithPublicOneDocx();
    const inbuiltFile = await buildReferenceAicteTemplateFile();

    const defaultResult = await migrateDocxForReportBuilder(inbuiltFile);
    expect(defaultResult.migratedFile).toBe(inbuiltFile);
    expect(defaultResult.isDefaultMaster).toBe(true);
    expect(defaultResult.masterTemplateName).toBe(DEFAULT_MASTER_TEMPLATE_LABEL);
    expect(defaultResult.preservedStats.images).toBeGreaterThanOrEqual(10);

    const customMasterFile = new File(
      [new Uint8Array(readFileSync(ONE_DOCX_PATH))],
      'Custom_Master.docx',
      {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      },
    );
    const customResult = await migrateDocxForReportBuilder(inbuiltFile, customMasterFile);
    expect(customResult.isDefaultMaster).toBe(false);
    expect(customResult.masterTemplateName).toBe('Custom_Master.docx');
  });
});

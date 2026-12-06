// @vitest-environment jsdom
// @ts-expect-error Node built-in used in Vitest test without @types/node
import { readFileSync } from 'node:fs';
// @ts-expect-error Node built-in used in Vitest test without @types/node
import { resolve } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { analyzeDocxTemplate, generateCustomizedDocx } from './docxActivityReport';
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
    const totalDetectedSlots = Object.values(analysis.activitySlots).reduce(
      (sum, slots) => sum + slots.length,
      0,
    );
    expect(totalDetectedSlots).toBeGreaterThan(0);

    const generated = await generateCustomizedDocx({
      sourceFile: templateFile,
      studentName: 'Priya Nair',
      usn: '1RV22CS042',
      photos: {},
      analysis,
    });
    expect(generated.outputFileName).toBe('AICTE_Activity_Reference_Template_1RV22CS042.docx');

    const outZip = await JSZip.loadAsync(generated.docxBytes);
    const outXml = await outZip.file('word/document.xml')!.async('string');
    expect(outXml).toContain('Priya Nair');
    expect(outXml).toContain('1RV22CS042');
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

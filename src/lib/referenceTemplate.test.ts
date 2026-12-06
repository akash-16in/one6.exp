// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { analyzeDocxTemplate, generateCustomizedDocx } from './docxActivityReport';
import {
  DEFAULT_MASTER_TEMPLATE_LABEL,
  REFERENCE_TEMPLATE_FILENAME,
  buildReferenceAicteTemplateBytes,
  buildReferenceAicteTemplateFile,
  migrateDocxForReportBuilder,
} from './referenceTemplate';

describe('referenceTemplate & DOCX migration', () => {
  it('builds a valid, editable AICTE_Activity_Reference_Template.docx compatible with the Report Builder', async () => {
    const bytes = await buildReferenceAicteTemplateBytes();
    expect(bytes.byteLength).toBeGreaterThan(500);

    const zip = await JSZip.loadAsync(bytes);
    expect(zip.file('[Content_Types].xml')).not.toBeNull();
    expect(zip.file('_rels/.rels')).not.toBeNull();
    expect(zip.file('word/document.xml')).not.toBeNull();
    expect(zip.file('word/_rels/document.xml.rels')).not.toBeNull();
    expect(zip.file('word/styles.xml')).not.toBeNull();
    for (let i = 1; i <= 10; i += 1) {
      expect(zip.file(`word/media/image${i}.png`)).not.toBeNull();
    }

    const templateFile = new File([new Uint8Array(bytes)], REFERENCE_TEMPLATE_FILENAME, {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const { analysis } = await analyzeDocxTemplate(templateFile);

    expect(analysis.namePlaceholderCount).toBe(5);
    expect(analysis.usnPlaceholderCount).toBe(5);
    expect(analysis.activitySlots['swachh-bharat']).toHaveLength(2);
    expect(analysis.activitySlots['appropriate-tech']).toHaveLength(2);
    expect(analysis.activitySlots['helping-students']).toHaveLength(2);
    expect(analysis.activitySlots['digital-transaction']).toHaveLength(2);
    expect(analysis.activitySlots['food-preservation']).toHaveLength(2);

    const generated = await generateCustomizedDocx({
      sourceFile: templateFile,
      studentName: 'Priya Nair',
      usn: '1RV22CS042',
      photos: {},
      analysis,
    });
    expect(generated.outputFileName).toBe('AICTE_Activity_Reference_Template_1RV22CS042.docx');
  });

  it('migrates the inbuilt reference DOCX into Report Builder using default master and supports custom master DOCX', async () => {
    const inbuiltFile = await buildReferenceAicteTemplateFile();
    expect(inbuiltFile.name).toBe(REFERENCE_TEMPLATE_FILENAME);

    const defaultResult = await migrateDocxForReportBuilder(inbuiltFile);
    expect(defaultResult.migratedFile).toBe(inbuiltFile);
    expect(defaultResult.isDefaultMaster).toBe(true);
    expect(defaultResult.masterTemplateName).toBe(DEFAULT_MASTER_TEMPLATE_LABEL);
    expect(defaultResult.preservedStats.images).toBe(10);
    expect(defaultResult.preservedStats.tables).toBe(2);
    expect(defaultResult.preservedStats.headings).toBeGreaterThan(0);

    const bytes = await buildReferenceAicteTemplateBytes();
    const customMasterFile = new File([new Uint8Array(bytes)], 'Custom_Master.docx', {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const customResult = await migrateDocxForReportBuilder(inbuiltFile, customMasterFile);
    expect(customResult.isDefaultMaster).toBe(false);
    expect(customResult.masterTemplateName).toBe('Custom_Master.docx');
  });
});

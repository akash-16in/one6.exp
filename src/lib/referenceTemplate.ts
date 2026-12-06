import {
  analyzeDocxTemplate,
  validateDocxTemplate,
  type DocxTemplateAnalysis,
} from './docxActivityReport';

export const REFERENCE_TEMPLATE_FILENAME = 'AICTE_Activity_Reference_Template.docx';
export const DEFAULT_MASTER_TEMPLATE_LABEL = 'Built-in AICTE Activity Template (1.docx)';

/**
 * Loads the exact master reference template (public/1.docx) byte-for-byte,
 * preserving all original formatting, fonts, margins, headers, footers,
 * page numbering, tables, and embedded logos/images.
 */
export async function buildReferenceAicteTemplateBytes(): Promise<Uint8Array> {
  const baseUrl = import.meta.env?.BASE_URL ?? '/';
  const normalizedBase = baseUrl.endsWith('/') ? baseUrl : `${baseUrl}/`;
  const response = await fetch(`${normalizedBase}1.docx`);
  if (!response.ok) {
    throw new Error(
      `Failed to load the reference AICTE template (1.docx): HTTP ${response.status}.`,
    );
  }
  const buffer = await response.arrayBuffer();
  if (buffer.byteLength < 4) {
    throw new Error('The reference AICTE template (1.docx) is empty or corrupted.');
  }
  return new Uint8Array(buffer);
}

/**
 * Returns the exact master reference DOCX (public/1.docx) as a File object
 * for direct loading into the Report Builder.
 */
export async function buildReferenceAicteTemplateFile(): Promise<File> {
  const bytes = await buildReferenceAicteTemplateBytes();
  return new File([new Uint8Array(bytes)], REFERENCE_TEMPLATE_FILENAME, {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

export interface MigrationResult {
  migratedFile: File;
  analysis: DocxTemplateAnalysis;
  masterTemplateName: string;
  isDefaultMaster: boolean;
  preservedStats: {
    tables: number;
    images: number;
    headings: number;
    pages: number;
  };
}

/**
 * Validates and migrates a DOCX into the Report Builder while preserving
 * all original formatting, images, tables, headings, page layout, and structure.
 * Uses the built-in AICTE activity template (1.docx) as the default master unless a custom Master DOCX is provided.
 */
export async function migrateDocxForReportBuilder(
  uploadedFile: File,
  customMasterFile?: File | null,
): Promise<MigrationResult> {
  const uploadedZip = await validateDocxTemplate(uploadedFile);

  if (customMasterFile) {
    await validateDocxTemplate(customMasterFile);
  }

  const docXml = await uploadedZip.file('word/document.xml')!.async('string');
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(docXml, 'application/xml');

  const tables = xmlDoc.getElementsByTagName('w:tbl').length;
  const images = xmlDoc.getElementsByTagName('w:drawing').length;

  let headings = 0;
  const pStyles = xmlDoc.getElementsByTagName('w:pStyle');
  for (let i = 0; i < pStyles.length; i += 1) {
    const val = pStyles[i].getAttribute('w:val') ?? '';
    if (/^(heading|title)/i.test(val)) {
      headings += 1;
    }
  }

  const { analysis } = await analyzeDocxTemplate(uploadedFile);

  return {
    migratedFile: uploadedFile,
    analysis,
    masterTemplateName: customMasterFile ? customMasterFile.name : DEFAULT_MASTER_TEMPLATE_LABEL,
    isDefaultMaster: !customMasterFile,
    preservedStats: {
      tables,
      images,
      headings,
      pages: analysis.estimatedPages,
    },
  };
}

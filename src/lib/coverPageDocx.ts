import JSZip from 'jszip';

export const ORIGINAL_COVER_PAGE_FILENAME = '99.docx';

export interface CoverPageRawInputs {
  studentName: string;
  usn: string;
}

export interface CoverPageValues {
  studentName: string;
  usn: string;
}

export interface CoverPageFieldErrors {
  studentName?: string;
  usn?: string;
}

export interface CoverPageValidationResult {
  valid: boolean;
  errors: CoverPageFieldErrors;
  values: CoverPageValues | null;
}

export interface FilledCoverPageResult {
  bytes: Uint8Array;
  filename: string;
  studentName: string;
  usn: string;
}

function escapeXmlText(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Validates Student Name and USN inputs for the Edit Cover Page form.
 */
export function validateCoverPageInputs(
  rawInputs: CoverPageRawInputs,
): CoverPageValidationResult {
  const errors: CoverPageFieldErrors = {};
  const studentName = rawInputs.studentName.trim();
  const usn = rawInputs.usn.trim();

  if (!studentName) {
    errors.studentName = 'Please enter your full name.';
  }

  if (!usn) {
    errors.usn = 'Please enter your USN.';
  }

  if (Object.keys(errors).length > 0) {
    return { valid: false, errors, values: null };
  }

  return {
    valid: true,
    errors: {},
    values: { studentName, usn },
  };
}

/**
 * Builds a filesystem-safe filename such as `Cover_Page_3BK23CD001.docx`.
 */
export function buildCoverPageFilename(usn: string): string {
  const cleaned = usn
    .trim()
    .replace(/[\\/:*?"<>|]+/g, '_')
    .replace(/\s+/g, '_')
    .replace(/^_+|_+$/g, '');
  return `Cover_Page_${cleaned || 'Student'}.docx`;
}

/**
 * Fetches the exact unmodified reference DOCX (public/99.docx) bytes.
 */
export async function loadOriginalCoverPageBytes(): Promise<Uint8Array> {
  const baseUrl = import.meta.env?.BASE_URL ?? '/';
  const normalizedBase = baseUrl.endsWith('/') ? baseUrl : `${baseUrl}/`;
  const response = await fetch(`${normalizedBase}${ORIGINAL_COVER_PAGE_FILENAME}`);
  if (!response.ok) {
    throw new Error(
      `Failed to load the reference cover page document (${ORIGINAL_COVER_PAGE_FILENAME}): HTTP ${response.status}.`,
    );
  }
  const buffer = await response.arrayBuffer();
  if (buffer.byteLength < 4) {
    throw new Error(
      `The reference cover page document (${ORIGINAL_COVER_PAGE_FILENAME}) is empty or corrupted.`,
    );
  }
  return new Uint8Array(buffer);
}

/**
 * Replaces the exact `NAME` and `USN` text runs in `word/document.xml` of `99.docx`
 * while preserving all original formatting, fonts, spacing, margins, headers/footers,
 * borders, tables, images, and page layout.
 */
export async function fillCoverPageDocx(
  originalDocxBytes: Uint8Array,
  values: CoverPageValues,
): Promise<FilledCoverPageResult> {
  const zip = await JSZip.loadAsync(originalDocxBytes);
  const documentEntry = zip.file('word/document.xml');
  if (!documentEntry) {
    throw new Error('Invalid cover page DOCX: missing word/document.xml.');
  }

  const documentXml = await documentEntry.async('string');

  const nameTokenRegex = /<w:t(?:\s+[^>]*)?>NAME<\/w:t>/g;
  const usnTokenRegex = /<w:t(?:\s+[^>]*)?>USN<\/w:t>/g;

  let nameReplacedCount = 0;
  let usnReplacedCount = 0;

  const escapedName = escapeXmlText(values.studentName);
  const escapedUsn = escapeXmlText(values.usn);

  let updatedXml = documentXml.replace(nameTokenRegex, () => {
    nameReplacedCount += 1;
    return `<w:t xml:space="preserve">${escapedName}</w:t>`;
  });

  updatedXml = updatedXml.replace(usnTokenRegex, () => {
    usnReplacedCount += 1;
    return `<w:t xml:space="preserve">${escapedUsn}</w:t>`;
  });

  if (nameReplacedCount === 0 || usnReplacedCount === 0) {
    throw new Error(
      'Could not locate the NAME and USN placeholders in the reference cover page (99.docx).',
    );
  }

  zip.file('word/document.xml', updatedXml);

  const bytes = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  return {
    bytes,
    filename: buildCoverPageFilename(values.usn),
    studentName: values.studentName,
    usn: values.usn,
  };
}

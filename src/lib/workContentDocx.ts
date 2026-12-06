import JSZip from 'jszip';

export const ORIGINAL_WORK_CONTENT_FILENAME = '2.docx';
export const COMPLETED_WORK_CONTENT_FILENAME = 'Completed_Work_Content.docx';

const WORD_ML_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export type WorkContentActivityId =
  | 'swachh_bharat'
  | 'appropriate_technology'
  | 'helping_students'
  | 'digital_transaction'
  | 'food_preservation';

export interface WorkContentActivityDef {
  id: WorkContentActivityId;
  slNo: number;
  label: string;
  /** Keywords used to locate the matching row in the reference 2.docx table */
  docMatchKeywords: string[];
}

export const WORK_CONTENT_ACTIVITIES: readonly WorkContentActivityDef[] = [
  {
    id: 'swachh_bharat',
    slNo: 1,
    label: 'Swachh Bharat',
    docMatchKeywords: ['swachh bharat'],
  },
  {
    id: 'appropriate_technology',
    slNo: 2,
    label: 'Promotion of Appropriate Technology',
    docMatchKeywords: ['promotion of new technologies', 'promotion of appropriate technology', 'technologies'],
  },
  {
    id: 'helping_students',
    slNo: 3,
    label: 'Helping Local Students',
    docMatchKeywords: ['helping local students'],
  },
  {
    id: 'digital_transaction',
    slNo: 4,
    label: '100% Digital Transaction',
    docMatchKeywords: ['digital transactions', 'digital transaction'],
  },
  {
    id: 'food_preservation',
    slNo: 5,
    label: 'Food Preservation',
    docMatchKeywords: ['food preservation'],
  },
] as const;

export type WorkContentHours = Record<WorkContentActivityId, number>;
export type WorkContentRawInputs = Record<WorkContentActivityId, string>;
export type WorkContentErrors = Partial<Record<WorkContentActivityId, string>>;

export interface WorkContentValidationResult {
  valid: boolean;
  errors: WorkContentErrors;
  values: WorkContentHours | null;
  total: number | null;
}

export interface FilledWorkContentResult {
  bytes: Uint8Array;
  total: number;
  filledRows: Array<{
    id: WorkContentActivityId;
    label: string;
    docRowLabel: string;
    hours: number;
  }>;
}

/**
 * Formats a numeric hours value cleanly without floating-point noise.
 */
export function formatHoursValue(value: number): string {
  const rounded = Math.round(value * 100) / 100;
  return Number.isInteger(rounded) ? String(rounded) : String(rounded);
}

/**
 * Validates all five activity hour inputs. Rejects empty, non-numeric, or negative values.
 */
export function validateWorkContentInputs(
  rawInputs: WorkContentRawInputs,
): WorkContentValidationResult {
  const errors: WorkContentErrors = {};
  const parsed: Partial<WorkContentHours> = {};

  for (const activity of WORK_CONTENT_ACTIVITIES) {
    const raw = (rawInputs[activity.id] ?? '').trim();
    if (!raw) {
      errors[activity.id] = `Enter hours for ${activity.label}.`;
      continue;
    }

    if (!/^\d+(\.\d+)?$/.test(raw)) {
      errors[activity.id] = 'Enter a valid non-negative number (e.g., 5 or 10).';
      continue;
    }

    const num = Number(raw);
    if (!Number.isFinite(num) || num < 0) {
      errors[activity.id] = 'Hours cannot be negative.';
      continue;
    }

    parsed[activity.id] = Math.round(num * 100) / 100;
  }

  if (Object.keys(errors).length > 0) {
    return { valid: false, errors, values: null, total: null };
  }

  const values = parsed as WorkContentHours;
  const sum = WORK_CONTENT_ACTIVITIES.reduce((acc, act) => acc + values[act.id], 0);
  const total = Math.round(sum * 100) / 100;

  return { valid: true, errors: {}, values, total };
}

/**
 * Fetches the exact unmodified reference DOCX (public/2.docx) bytes.
 */
export async function loadOriginalWorkContentBytes(): Promise<Uint8Array> {
  const baseUrl = import.meta.env?.BASE_URL ?? '/';
  const normalizedBase = baseUrl.endsWith('/') ? baseUrl : `${baseUrl}/`;
  const response = await fetch(`${normalizedBase}${ORIGINAL_WORK_CONTENT_FILENAME}`);
  if (!response.ok) {
    throw new Error(
      `Failed to load the reference Work Content document (${ORIGINAL_WORK_CONTENT_FILENAME}): HTTP ${response.status}.`,
    );
  }
  const buffer = await response.arrayBuffer();
  if (buffer.byteLength < 4) {
    throw new Error(
      `The reference Work Content document (${ORIGINAL_WORK_CONTENT_FILENAME}) is empty or corrupted.`,
    );
  }
  return new Uint8Array(buffer);
}

function getDirectChildrenByTagName(parent: Element, tagName: string): Element[] {
  const result: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1 && (node as Element).tagName === tagName) {
      result.push(node as Element);
    }
  }
  return result;
}

function getElementText(el: Element): string {
  const textNodes = el.getElementsByTagName('w:t');
  let text = '';
  for (let i = 0; i < textNodes.length; i += 1) {
    text += textNodes[i].textContent ?? '';
  }
  return text.replace(/\s+/g, ' ').trim();
}

function setCellNumericText(
  xmlDoc: Document,
  cell: Element,
  text: string,
  bold: boolean,
): void {
  let paragraph = getDirectChildrenByTagName(cell, 'w:p')[0];
  if (!paragraph) {
    paragraph = xmlDoc.createElementNS(WORD_ML_NS, 'w:p');
    const pPr = xmlDoc.createElementNS(WORD_ML_NS, 'w:pPr');
    const jc = xmlDoc.createElementNS(WORD_ML_NS, 'w:jc');
    jc.setAttribute('w:val', 'center');
    pPr.appendChild(jc);
    paragraph.appendChild(pPr);
    cell.appendChild(paragraph);
  }

  // Remove any existing runs in this paragraph while keeping w:pPr intact
  const existingRuns = getDirectChildrenByTagName(paragraph, 'w:r');
  for (const run of existingRuns) {
    paragraph.removeChild(run);
  }

  const run = xmlDoc.createElementNS(WORD_ML_NS, 'w:r');
  const rPr = xmlDoc.createElementNS(WORD_ML_NS, 'w:rPr');
  if (bold) {
    rPr.appendChild(xmlDoc.createElementNS(WORD_ML_NS, 'w:b'));
    rPr.appendChild(xmlDoc.createElementNS(WORD_ML_NS, 'w:bCs'));
  }
  const sz = xmlDoc.createElementNS(WORD_ML_NS, 'w:sz');
  sz.setAttribute('w:val', '20');
  const szCs = xmlDoc.createElementNS(WORD_ML_NS, 'w:szCs');
  szCs.setAttribute('w:val', '20');
  rPr.appendChild(sz);
  rPr.appendChild(szCs);

  const t = xmlDoc.createElementNS(WORD_ML_NS, 'w:t');
  t.textContent = text;

  run.appendChild(rPr);
  run.appendChild(t);
  paragraph.appendChild(run);
}

/**
 * Opens the reference DOCX (2.docx), inserts the 5 activity hour values into their
 * corresponding "Total No of Hours" cells, and inserts the calculated sum into the
 * "TOTAL ACTIVITY POINTS EARNED" row beside 45, preserving all original formatting.
 */
export async function fillWorkContentDocx(
  originalBytes: Uint8Array,
  hours: WorkContentHours,
): Promise<FilledWorkContentResult> {
  const zip = await JSZip.loadAsync(originalBytes);
  const docEntry = zip.file('word/document.xml');
  if (!docEntry) {
    throw new Error('Invalid DOCX: word/document.xml is missing.');
  }

  const docXmlString = await docEntry.async('string');
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(docXmlString, 'application/xml');
  const parserErrors = xmlDoc.getElementsByTagName('parsererror');
  if (parserErrors.length > 0) {
    throw new Error('Failed to parse word/document.xml from the reference DOCX.');
  }

  const tables = xmlDoc.getElementsByTagName('w:tbl');
  if (tables.length === 0) {
    throw new Error('No table found in the reference Work Content DOCX.');
  }

  // Locate the Work Content table containing Activity Heads & Total No of Hours
  let targetTable: Element | null = null;
  let activityColIndex = 1;
  let hoursColIndex = 4;

  for (let t = 0; t < tables.length; t += 1) {
    const tbl = tables[t];
    const rows = getDirectChildrenByTagName(tbl, 'w:tr');
    if (rows.length === 0) continue;

    const headerCells = getDirectChildrenByTagName(rows[0], 'w:tc');
    const headers = headerCells.map((c) => getElementText(c).toLowerCase());
    const actIdx = headers.findIndex((h) => h.includes('activity head'));
    const hrsIdx = headers.findIndex((h) => h.includes('total no') && h.includes('hour'));

    if (actIdx !== -1 && hrsIdx !== -1) {
      targetTable = tbl;
      activityColIndex = actIdx;
      hoursColIndex = hrsIdx;
      break;
    }
  }

  if (!targetTable) {
    throw new Error('Could not locate the Work Content table in the reference DOCX.');
  }

  const rows = getDirectChildrenByTagName(targetTable, 'w:tr');
  const filledRows: FilledWorkContentResult['filledRows'] = [];
  const matchedIds = new Set<WorkContentActivityId>();
  let totalRow: Element | null = null;

  for (let r = 1; r < rows.length; r += 1) {
    const row = rows[r];
    const cells = getDirectChildrenByTagName(row, 'w:tc');
    const firstCellText = cells[0] ? getElementText(cells[0]).toLowerCase() : '';

    if (firstCellText.includes('total activity points earned')) {
      totalRow = row;
      continue;
    }

    const activityCell = cells[activityColIndex];
    const hoursCell = cells[hoursColIndex];
    if (!activityCell || !hoursCell) continue;

    const rowActivityText = getElementText(activityCell);
    const normalizedRowActivity = rowActivityText.toLowerCase();

    for (const def of WORK_CONTENT_ACTIVITIES) {
      if (matchedIds.has(def.id)) continue;
      const matches = def.docMatchKeywords.some((kw) =>
        normalizedRowActivity.includes(kw),
      );
      if (matches) {
        const value = hours[def.id];
        setCellNumericText(xmlDoc, hoursCell, formatHoursValue(value), false);
        matchedIds.add(def.id);
        filledRows.push({
          id: def.id,
          label: def.label,
          docRowLabel: rowActivityText,
          hours: value,
        });
        break;
      }
    }
  }

  if (matchedIds.size !== WORK_CONTENT_ACTIVITIES.length) {
    const missing = WORK_CONTENT_ACTIVITIES.filter((a) => !matchedIds.has(a.id))
      .map((a) => a.label)
      .join(', ');
    throw new Error(
      `Could not match all 5 activity rows in the reference DOCX. Missing: ${missing}.`,
    );
  }

  if (!totalRow) {
    throw new Error(
      'Could not locate the "TOTAL ACTIVITY POINTS EARNED" row in the reference DOCX.',
    );
  }

  // Locate the cell beside "45" in the TOTAL ACTIVITY POINTS EARNED row
  const totalCells = getDirectChildrenByTagName(totalRow, 'w:tc');
  let targetTotalHoursCell: Element | null = null;

  for (let c = 0; c < totalCells.length - 1; c += 1) {
    if (getElementText(totalCells[c]) === '45') {
      targetTotalHoursCell = totalCells[c + 1];
      break;
    }
  }

  // Fallback: compute grid column offset to find the cell aligned with hoursColIndex
  if (!targetTotalHoursCell) {
    let gridCol = 0;
    for (const cell of totalCells) {
      if (gridCol === hoursColIndex) {
        targetTotalHoursCell = cell;
        break;
      }
      const gs = cell.getElementsByTagName('w:gridSpan')[0];
      const span = gs ? Number(gs.getAttribute('w:val') ?? '1') : 1;
      gridCol += Number.isFinite(span) && span > 0 ? span : 1;
    }
  }

  if (!targetTotalHoursCell) {
    throw new Error(
      'Could not locate the Total Hours cell beside 45 in the TOTAL ACTIVITY POINTS EARNED row.',
    );
  }

  const totalSum = Math.round(
    WORK_CONTENT_ACTIVITIES.reduce((sum, act) => sum + hours[act.id], 0) * 100,
  ) / 100;

  setCellNumericText(xmlDoc, targetTotalHoursCell, formatHoursValue(totalSum), true);

  const serializer = new XMLSerializer();
  const updatedXml = serializer.serializeToString(xmlDoc);
  zip.file('word/document.xml', updatedXml);

  const outputBytes = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  return {
    bytes: outputBytes,
    total: totalSum,
    filledRows,
  };
}

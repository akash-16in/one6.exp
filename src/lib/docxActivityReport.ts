import JSZip from 'jszip';

export interface ActivityConfig {
  id: string;
  pageLabel: string;
  targetPages: number[];
  name: string;
  keywords: string[];
  requiredPhotos: number;
}

export const REPORT_ACTIVITIES: readonly ActivityConfig[] = [
  {
    id: 'swachh-bharat',
    pageLabel: 'Pages 9 & 10',
    targetPages: [9, 10],
    name: 'Swachh Bharat Activity',
    keywords: ['contribution to swachh bharat', 'swachh bharat mission', 'swachh bharat'],
    requiredPhotos: 2,
  },
  {
    id: 'appropriate-tech',
    pageLabel: 'Page 12',
    targetPages: [12],
    name: 'Promotion of Appropriate Technology',
    keywords: [
      'promotion to appropriate technology',
      'promotion of appropriate technology',
      'appropriate technology',
    ],
    requiredPhotos: 2,
  },
  {
    id: 'helping-students',
    pageLabel: 'Page 15',
    targetPages: [15],
    name: 'Helping Local Students',
    keywords: [
      'helping local schools',
      'helping local students',
      'local schools achieve',
    ],
    requiredPhotos: 2,
  },
  {
    id: 'digital-transaction',
    pageLabel: 'Page 17',
    targetPages: [17],
    name: '100% Digital Transaction',
    keywords: [
      '100% digitized money transactions',
      '100% digital transaction',
      'digitized money transactions',
    ],
    requiredPhotos: 2,
  },
  {
    id: 'food-preservation',
    pageLabel: 'Page 19',
    targetPages: [19],
    name: 'Food Preservation',
    keywords: ['food preservation / packaging', 'food preservation'],
    requiredPhotos: 2,
  },
] as const;

export interface DetectedImageSlot {
  /** Unique 0-based index of the <w:drawing> element in word/document.xml */
  drawingIndex: number;
  rId: string;
  mediaPath: string;
  pageNumber: number;
  cx: number;
  cy: number;
}

export interface DocxTemplateAnalysis {
  fileName: string;
  fileSize: number;
  estimatedPages: number;
  namePlaceholderCount: number;
  usnPlaceholderCount: number;
  activitySlots: Record<string, DetectedImageSlot[]>;
}

export interface ActivityPhotoInputs {
  [activityId: string]: [File | null, File | null];
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/**
 * Validates that a File is a valid .docx archive (PK\x03\x04).
 */
export async function validateDocxTemplate(file: File): Promise<JSZip> {
  if (!/\.docx$/i.test(file.name)) {
    throw new Error('Please upload a valid .docx Word document.');
  }
  const buffer = await file.arrayBuffer();
  if (buffer.byteLength < 4) {
    throw new Error('The selected .docx file is empty or corrupted.');
  }
  const header = new Uint8Array(buffer, 0, 4);
  if (header[0] !== 0x50 || header[1] !== 0x4b || header[2] !== 0x03 || header[3] !== 0x04) {
    throw new Error('Invalid .docx file format.');
  }
  const zip = await JSZip.loadAsync(buffer);
  if (!zip.file('word/document.xml')) {
    throw new Error('The uploaded .docx file is missing word/document.xml.');
  }
  return zip;
}

function parseXml(xmlText: string): Document {
  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlText, 'application/xml');
  const parserError = doc.getElementsByTagName('parsererror')[0];
  if (parserError) {
    throw new Error('Failed to parse Word XML document.');
  }
  return doc;
}

function serializeXml(doc: Document): string {
  return new XMLSerializer().serializeToString(doc);
}

function getParagraphText(p: Element): string {
  const tNodes = p.getElementsByTagNameNS(W_NS, 't');
  let text = '';
  for (let i = 0; i < tNodes.length; i += 1) {
    text += tNodes[i].textContent ?? '';
  }
  return text;
}

function normalizeText(text: string): string {
  return text.replace(/\s+/g, ' ').trim().toLowerCase();
}

function countPageBreaksInElement(el: Element): number {
  let breaks = 0;

  const lastRendered = el.getElementsByTagNameNS(W_NS, 'lastRenderedPageBreak');
  breaks += lastRendered.length;

  const brNodes = el.getElementsByTagNameNS(W_NS, 'br');
  for (let i = 0; i < brNodes.length; i += 1) {
    const type =
      brNodes[i].getAttributeNS(W_NS, 'type') ?? brNodes[i].getAttribute('w:type');
    if (type === 'page') {
      breaks += 1;
    }
  }

  const pageBreakBefore = el.getElementsByTagNameNS(W_NS, 'pageBreakBefore');
  for (let i = 0; i < pageBreakBefore.length; i += 1) {
    const val =
      pageBreakBefore[i].getAttributeNS(W_NS, 'val') ??
      pageBreakBefore[i].getAttribute('w:val');
    if (val !== '0' && val !== 'false') {
      breaks += 1;
    }
  }

  return breaks;
}

function parseRelsMap(relsXml: string | null): Map<string, string> {
  const map = new Map<string, string>();
  if (!relsXml) return map;
  const doc = parseXml(relsXml);
  const rels = doc.getElementsByTagName('Relationship');
  for (let i = 0; i < rels.length; i += 1) {
    const id = rels[i].getAttribute('Id');
    const target = rels[i].getAttribute('Target');
    if (id && target) {
      const normalized = target.startsWith('word/')
        ? target
        : target.startsWith('/')
          ? target.slice(1)
          : `word/${target}`;
      map.set(id, normalized);
    }
  }
  return map;
}

function findPlaceholderMatches(
  text: string,
  key: 'NAME' | 'USN',
): Array<{ start: number; end: number }> {
  const matches: Array<{ start: number; end: number }> = [];

  const bracketedRegex = new RegExp(
    `(\\{\\{\\s*${key}\\s*\\}\\}|\\[\\s*${key}\\s*\\]|<\\s*${key}\\s*>)`,
    'gi',
  );
  let m: RegExpExecArray | null;
  while ((m = bracketedRegex.exec(text)) !== null) {
    matches.push({ start: m.index, end: m.index + m[0].length });
  }

  if (matches.length > 0) {
    return matches;
  }

  const tokenRegex = new RegExp(`\\b${key}\\b`, 'g');
  while ((m = tokenRegex.exec(text)) !== null) {
    const before = text.slice(0, m.index).toUpperCase();
    const after = text.slice(m.index + m[0].length);
    if (
      key === 'NAME' &&
      /(STUDENT|ACTIVITY|COLLEGE|DEPARTMENT|FACULTY|GUIDE|PROJECT)\s+$/.test(before)
    ) {
      continue;
    }
    if (/^\s*:/.test(after) && after.replace(/^\s*:\s*/, '').length > 0) {
      continue;
    }
    matches.push({ start: m.index, end: m.index + m[0].length });
  }

  return matches;
}

function replaceMatchesInParagraph(
  p: Element,
  key: 'NAME' | 'USN',
  replacement: string,
): number {
  const tNodes = Array.from(p.getElementsByTagNameNS(W_NS, 't'));
  if (tNodes.length === 0) return 0;

  let fullText = '';
  const segments: Array<{ node: Element; start: number; end: number }> = [];
  for (const node of tNodes) {
    const content = node.textContent ?? '';
    segments.push({
      node,
      start: fullText.length,
      end: fullText.length + content.length,
    });
    fullText += content;
  }

  const matches = findPlaceholderMatches(fullText, key);
  if (matches.length === 0) return 0;

  for (let i = matches.length - 1; i >= 0; i -= 1) {
    const { start, end } = matches[i];
    let inserted = false;

    for (const seg of segments) {
      if (seg.end <= start || seg.start >= end) {
        continue;
      }
      const text = seg.node.textContent ?? '';
      const localStart = Math.max(0, start - seg.start);
      const localEnd = Math.min(text.length, end - seg.start);

      const prefix = text.slice(0, localStart);
      const suffix = text.slice(localEnd);
      const nextText = inserted ? `${prefix}${suffix}` : `${prefix}${replacement}${suffix}`;

      seg.node.textContent = nextText;
      if (nextText.startsWith(' ') || nextText.endsWith(' ')) {
        seg.node.setAttribute('xml:space', 'preserve');
      }
      inserted = true;
    }
  }

  return matches.length;
}

/**
 * Analyzes a .docx template to locate NAME/USN placeholders in the initial 4 pages
 * and all reserved image slots (tracked by unique drawingIndex, even when rId is shared).
 */
export async function analyzeDocxTemplate(
  file: File,
): Promise<{ zip: JSZip; analysis: DocxTemplateAnalysis }> {
  const zip = await validateDocxTemplate(file);
  const docXmlText = await zip.file('word/document.xml')!.async('string');
  const relsFile = zip.file('word/_rels/document.xml.rels');
  const relsXmlText = relsFile ? await relsFile.async('string') : null;

  const doc = parseXml(docXmlText);
  const relsMap = parseRelsMap(relsXmlText);
  const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];

  const allDocDrawings = Array.from(doc.getElementsByTagNameNS(W_NS, 'drawing'));
  const drawingToIndex = new Map<Element, number>();
  allDocDrawings.forEach((d, idx) => drawingToIndex.set(d, idx));

  let currentPage = 1;
  let namePlaceholderCount = 0;
  let usnPlaceholderCount = 0;
  const allSlots: Array<DetectedImageSlot & { activeHeadingId: string | null }> = [];
  let inChapter2 = false;
  let activeHeadingId: string | null = null;

  if (body) {
    const children = Array.from(body.children);
    for (const child of children) {
      const text = normalizeText(getParagraphText(child));

      if (
        text.includes('chapter 2') ||
        text.includes('chapter-2') ||
        text.includes('activity head 1')
      ) {
        inChapter2 = true;
      } else if (text.includes('chapter 3') || text.includes('overall learnings')) {
        inChapter2 = false;
        activeHeadingId = null;
      }

      if (inChapter2 && currentPage >= 5) {
        for (const act of REPORT_ACTIVITIES) {
          if (act.keywords.some((kw) => text.includes(kw))) {
            activeHeadingId = act.id;
            break;
          }
        }
      }

      if (currentPage <= 4) {
        const paragraphs =
          child.localName === 'p'
            ? [child]
            : Array.from(child.getElementsByTagNameNS(W_NS, 'p'));
        for (const p of paragraphs) {
          const pText = getParagraphText(p);
          namePlaceholderCount += findPlaceholderMatches(pText, 'NAME').length;
          usnPlaceholderCount += findPlaceholderMatches(pText, 'USN').length;
        }
      }

      if (currentPage >= 5) {
        const drawings = Array.from(child.getElementsByTagNameNS(W_NS, 'drawing'));
        for (const drawing of drawings) {
          const blip = drawing.getElementsByTagNameNS(A_NS, 'blip')[0];
          if (!blip) continue;
          const rId =
            blip.getAttributeNS(R_NS, 'embed') ?? blip.getAttribute('r:embed');
          if (!rId) continue;
          const mediaPath = relsMap.get(rId);
          if (!mediaPath) continue;

          const extent = drawing.getElementsByTagNameNS(WP_NS, 'extent')[0];
          const cx = Number(extent?.getAttribute('cx') || 2743200);
          const cy = Number(extent?.getAttribute('cy') || 2057400);
          const drawingIndex = drawingToIndex.get(drawing) ?? -1;
          if (drawingIndex < 0) continue;

          allSlots.push({
            drawingIndex,
            rId,
            mediaPath,
            pageNumber: currentPage,
            cx: Number.isFinite(cx) && cx > 0 ? cx : 2743200,
            cy: Number.isFinite(cy) && cy > 0 ? cy : 2057400,
            activeHeadingId,
          });
        }
      }

      currentPage += countPageBreaksInElement(child);
    }
  }

  const activitySlots: Record<string, DetectedImageSlot[]> = {};
  const usedDrawingIndices = new Set<number>();

  for (const act of REPORT_ACTIVITIES) {
    const matched = allSlots.filter(
      (s) => !usedDrawingIndices.has(s.drawingIndex) && s.activeHeadingId === act.id,
    );

    if (matched.length < act.requiredPhotos) {
      const byPage = allSlots.filter(
        (s) =>
          !usedDrawingIndices.has(s.drawingIndex) &&
          act.targetPages.includes(s.pageNumber),
      );
      for (const item of byPage) {
        if (!matched.some((m) => m.drawingIndex === item.drawingIndex)) {
          matched.push(item);
        }
      }
    }

    const finalMatched = matched.slice(0, act.requiredPhotos);
    for (const m of finalMatched) {
      usedDrawingIndices.add(m.drawingIndex);
    }
    activitySlots[act.id] = finalMatched;
  }

  return {
    zip,
    analysis: {
      fileName: file.name,
      fileSize: file.size,
      estimatedPages: currentPage,
      namePlaceholderCount,
      usnPlaceholderCount,
      activitySlots,
    },
  };
}

/**
 * Prepares an uploaded JPG/JPEG/PNG photo to fit proportionally INSIDE (maxCx, maxCy)
 * without cropping or stretching, preserving the full input image as-is.
 */
async function prepareImageForSlot(
  file: File,
  maxCx: number,
  maxCy: number,
): Promise<{
  bytes: Uint8Array;
  ext: 'png' | 'jpg';
  contentType: 'image/png' | 'image/jpeg';
  fitCx: number;
  fitCy: number;
}> {
  const isJpeg = /\.jpe?g$/i.test(file.name) || file.type === 'image/jpeg';
  const ext: 'png' | 'jpg' = isJpeg ? 'jpg' : 'png';
  const contentType: 'image/png' | 'image/jpeg' = isJpeg ? 'image/jpeg' : 'image/png';

  const bitmap = await createImageBitmap(file);
  try {
    const scale = Math.min(maxCx / bitmap.width, maxCy / bitmap.height);
    const fitCx = Math.max(457200, Math.round(bitmap.width * scale));
    const fitCy = Math.max(457200, Math.round(bitmap.height * scale));

    // Preserve original image bytes directly if <= 1800px; otherwise downscale cleanly without cropping
    if (bitmap.width <= 1800 && bitmap.height <= 1800) {
      const rawBytes = new Uint8Array(await file.arrayBuffer());
      return { bytes: rawBytes, ext, contentType, fitCx, fitCy };
    }

    const downScale = Math.min(1800 / bitmap.width, 1800 / bitmap.height);
    const outW = Math.round(bitmap.width * downScale);
    const outH = Math.round(bitmap.height * downScale);

    const canvas = document.createElement('canvas');
    canvas.width = outW;
    canvas.height = outH;
    const ctx = canvas.getContext('2d');
    if (!ctx) {
      const rawBytes = new Uint8Array(await file.arrayBuffer());
      return { bytes: rawBytes, ext, contentType, fitCx, fitCy };
    }
    ctx.drawImage(bitmap, 0, 0, outW, outH);
    const blob = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob(resolve, contentType, 0.92),
    );
    const bytes = blob
      ? new Uint8Array(await blob.arrayBuffer())
      : new Uint8Array(await file.arrayBuffer());

    return { bytes, ext, contentType, fitCx, fitCy };
  } finally {
    bitmap.close();
  }
}

function ensureContentType(
  contentTypesDoc: Document | null,
  ext: 'png' | 'jpg',
  contentType: string,
): boolean {
  if (!contentTypesDoc) return false;
  const defaults = Array.from(contentTypesDoc.getElementsByTagName('Default'));
  const exists = defaults.some(
    (d) => (d.getAttribute('Extension') ?? '').toLowerCase() === ext,
  );
  if (exists) return false;

  const defEl = contentTypesDoc.createElementNS(
    contentTypesDoc.documentElement.namespaceURI,
    'Default',
  );
  defEl.setAttribute('Extension', ext);
  defEl.setAttribute('ContentType', contentType);
  contentTypesDoc.documentElement.appendChild(defEl);
  return true;
}

function updateDrawingDimensionsAndRel(
  drawing: Element,
  newRId: string,
  fitCx: number,
  fitCy: number,
): void {
  const blip = drawing.getElementsByTagNameNS(A_NS, 'blip')[0];
  if (blip) {
    blip.setAttributeNS(R_NS, 'r:embed', newRId);
  }
  const extent = drawing.getElementsByTagNameNS(WP_NS, 'extent')[0];
  if (extent) {
    extent.setAttribute('cx', String(fitCx));
    extent.setAttribute('cy', String(fitCy));
  }
  const aExt = drawing.getElementsByTagNameNS(A_NS, 'ext')[0];
  if (aExt) {
    aExt.setAttribute('cx', String(fitCx));
    aExt.setAttribute('cy', String(fitCy));
  }
}

/**
 * Generates the customized .docx file by replacing NAME and USN in the initial
 * 4 pages and assigning a unique media file + rId to each activity photograph slot
 * (even when the template originally reused the same placeholder rId).
 */
export async function generateCustomizedDocx(params: {
  sourceFile: File;
  studentName: string;
  usn: string;
  photos: ActivityPhotoInputs;
  analysis: DocxTemplateAnalysis;
}): Promise<{ docxBytes: Uint8Array; outputFileName: string }> {
  const { sourceFile, studentName, usn, photos, analysis } = params;
  const zip = await validateDocxTemplate(sourceFile);

  const docXmlText = await zip.file('word/document.xml')!.async('string');
  const doc = parseXml(docXmlText);
  const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];

  if (body) {
    let currentPage = 1;
    const children = Array.from(body.children);
    for (const child of children) {
      if (currentPage <= 4) {
        const paragraphs =
          child.localName === 'p'
            ? [child]
            : Array.from(child.getElementsByTagNameNS(W_NS, 'p'));
        for (const p of paragraphs) {
          if (studentName.trim()) {
            replaceMatchesInParagraph(p, 'NAME', studentName.trim());
          }
          if (usn.trim()) {
            replaceMatchesInParagraph(p, 'USN', usn.trim());
          }
        }
      }
      currentPage += countPageBreaksInElement(child);
    }
  }

  const relsFile = zip.file('word/_rels/document.xml.rels');
  const relsXmlText = relsFile ? await relsFile.async('string') : null;
  const relsDoc = relsXmlText ? parseXml(relsXmlText) : null;
  let relsModified = false;

  const contentTypesFile = zip.file('[Content_Types].xml');
  const contentTypesText = contentTypesFile ? await contentTypesFile.async('string') : null;
  const contentTypesDoc = contentTypesText ? parseXml(contentTypesText) : null;
  let contentTypesModified = false;

  const allDocDrawings = Array.from(doc.getElementsByTagNameNS(W_NS, 'drawing'));

  for (const act of REPORT_ACTIVITIES) {
    const pair = photos[act.id];
    const slots = analysis.activitySlots[act.id] ?? [];
    if (!pair || slots.length === 0 || !relsDoc) continue;

    const cleanActId = act.id.replace(/[^a-zA-Z0-9]/g, '_');

    if (slots.length >= 2) {
      for (let idx = 0; idx < 2; idx += 1) {
        const photoFile = pair[idx];
        const slot = slots[idx];
        const targetDrawing = allDocDrawings[slot?.drawingIndex ?? -1];
        if (!photoFile || !slot || !targetDrawing) continue;

        const prepared = await prepareImageForSlot(photoFile, slot.cx, slot.cy);
        const newRId = `rId_act_${cleanActId}_${idx + 1}`;
        const newMediaRelPath = `media/act_${cleanActId}_${idx + 1}.${prepared.ext}`;
        zip.file(`word/${newMediaRelPath}`, prepared.bytes);

        const relEl = relsDoc.createElementNS(
          relsDoc.documentElement.namespaceURI,
          'Relationship',
        );
        relEl.setAttribute('Id', newRId);
        relEl.setAttribute(
          'Type',
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        );
        relEl.setAttribute('Target', newMediaRelPath);
        relsDoc.documentElement.appendChild(relEl);
        relsModified = true;

        if (ensureContentType(contentTypesDoc, prepared.ext, prepared.contentType)) {
          contentTypesModified = true;
        }

        updateDrawingDimensionsAndRel(
          targetDrawing,
          newRId,
          prepared.fitCx,
          prepared.fitCy,
        );
      }
      continue;
    }

    // Single reserved slot fallback: place Photo 1 & Photo 2 side-by-side without cropping
    const slot = slots[0];
    const targetDrawing = allDocDrawings[slot.drawingIndex];
    if (!targetDrawing) continue;

    const halfCx = Math.min(2650000, Math.max(2000000, Math.round(slot.cx * 0.85)));
    const halfCy = Math.min(slot.cy, Math.round(halfCx * 0.75));

    if (pair[0]) {
      const prepared1 = await prepareImageForSlot(pair[0], halfCx, halfCy);
      const newRId1 = `rId_act_${cleanActId}_1`;
      const newMediaRelPath1 = `media/act_${cleanActId}_1.${prepared1.ext}`;
      zip.file(`word/${newMediaRelPath1}`, prepared1.bytes);

      const relEl1 = relsDoc.createElementNS(
        relsDoc.documentElement.namespaceURI,
        'Relationship',
      );
      relEl1.setAttribute('Id', newRId1);
      relEl1.setAttribute(
        'Type',
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      );
      relEl1.setAttribute('Target', newMediaRelPath1);
      relsDoc.documentElement.appendChild(relEl1);
      relsModified = true;

      if (ensureContentType(contentTypesDoc, prepared1.ext, prepared1.contentType)) {
        contentTypesModified = true;
      }

      updateDrawingDimensionsAndRel(
        targetDrawing,
        newRId1,
        prepared1.fitCx,
        prepared1.fitCy,
      );
    }

    const parentRun = targetDrawing.parentElement;
    const parentPara = parentRun?.parentElement;
    if (pair[1] && parentRun && parentPara) {
      const prepared2 = await prepareImageForSlot(pair[1], halfCx, halfCy);
      const newRId2 = `rId_act_${cleanActId}_2`;
      const newMediaRelPath2 = `media/act_${cleanActId}_2.${prepared2.ext}`;
      zip.file(`word/${newMediaRelPath2}`, prepared2.bytes);

      const relEl2 = relsDoc.createElementNS(
        relsDoc.documentElement.namespaceURI,
        'Relationship',
      );
      relEl2.setAttribute('Id', newRId2);
      relEl2.setAttribute(
        'Type',
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      );
      relEl2.setAttribute('Target', newMediaRelPath2);
      relsDoc.documentElement.appendChild(relEl2);
      relsModified = true;

      if (ensureContentType(contentTypesDoc, prepared2.ext, prepared2.contentType)) {
        contentTypesModified = true;
      }

      const spaceRun = doc.createElementNS(W_NS, 'w:r');
      const spaceT = doc.createElementNS(W_NS, 'w:t');
      spaceT.setAttribute('xml:space', 'preserve');
      spaceT.textContent = '  ';
      spaceRun.appendChild(spaceT);

      const clonedRun = parentRun.cloneNode(true) as Element;
      const clonedDrawing = clonedRun.getElementsByTagNameNS(W_NS, 'drawing')[0];
      if (clonedDrawing) {
        updateDrawingDimensionsAndRel(
          clonedDrawing,
          newRId2,
          prepared2.fitCx,
          prepared2.fitCy,
        );
      }

      parentPara.insertBefore(clonedRun, parentRun.nextSibling);
      parentPara.insertBefore(spaceRun, clonedRun);
    }
  }

  zip.file('word/document.xml', serializeXml(doc));
  if (relsModified && relsDoc) {
    zip.file('word/_rels/document.xml.rels', serializeXml(relsDoc));
  }
  if (contentTypesModified && contentTypesDoc) {
    zip.file('[Content_Types].xml', serializeXml(contentTypesDoc));
  }

  const outBuffer = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  const baseName = sourceFile.name.replace(/\.docx$/i, '');
  const safeUsn = usn.trim().replace(/[^a-zA-Z0-9_-]+/g, '_');
  const outputFileName = safeUsn
    ? `${baseName}_${safeUsn}.docx`
    : `${baseName}_Customized.docx`;

  return {
    docxBytes: outBuffer,
    outputFileName,
  };
}

/**
 * Triggers a browser download for a generated .docx Uint8Array.
 */
export function downloadDocxBytes(bytes: Uint8Array, filename: string): void {
  const copy = new Uint8Array(bytes);
  const blob = new Blob([copy], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

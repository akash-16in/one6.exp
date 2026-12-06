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
  rId: string;
  mediaPath: string;
  pageNumber: number;
  cx: number;
  cy: number;
  drawingIndex?: number;
}

export interface ActivitySlotSummary {
  activityId: string;
  slots: DetectedImageSlot[];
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

function findPlaceholderMatches(text: string, key: 'NAME' | 'USN'): Array<{ start: number; end: number }> {
  const matches: Array<{ start: number; end: number }> = [];

  // 1. Explicit bracketed placeholders: {{NAME}}, [NAME], <NAME>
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

  // 2. Standalone uppercase NAME or USN token, avoiding descriptive labels like "STUDENT NAME" or "USN:"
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

/**
 * Replaces placeholder matches across potentially split <w:t> runs in a paragraph
 * while preserving the original run's <w:rPr> formatting.
 */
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

  // Apply matches from right to left so earlier offsets remain valid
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

function extractDrawingsFromElement(
  el: Element,
  pageNumber: number,
  relsMap: Map<string, string>,
  allDocDrawings: Element[],
): DetectedImageSlot[] {
  const slots: DetectedImageSlot[] = [];
  const drawings = el.getElementsByTagNameNS(W_NS, 'drawing');

  for (let i = 0; i < drawings.length; i += 1) {
    const drawing = drawings[i];
    const blip = drawing.getElementsByTagNameNS(A_NS, 'blip')[0];
    if (!blip) continue;

    const rId =
      blip.getAttributeNS(R_NS, 'embed') ?? blip.getAttribute('r:embed');
    if (!rId) continue;

    const mediaPath = relsMap.get(rId);
    if (!mediaPath) continue;

    const extent = drawing.getElementsByTagNameNS(WP_NS, 'extent')[0];
    const cx = Number(extent?.getAttribute('cx') || 2743200); // ~3 in default
    const cy = Number(extent?.getAttribute('cy') || 2057400); // ~2.25 in default
    const drawingIndex = allDocDrawings.indexOf(drawing);

    slots.push({
      rId,
      mediaPath,
      pageNumber,
      cx: Number.isFinite(cx) && cx > 0 ? cx : 2743200,
      cy: Number.isFinite(cy) && cy > 0 ? cy : 2057400,
      drawingIndex: drawingIndex >= 0 ? drawingIndex : undefined,
    });
  }

  return slots;
}

/**
 * Analyzes a .docx template to locate NAME/USN placeholders in the initial 4 pages
 * and reserved image slots for the 5 activity sections.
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

  let currentPage = 1;
  let namePlaceholderCount = 0;
  let usnPlaceholderCount = 0;
  const allSlots: Array<DetectedImageSlot & { activeHeadingId: string | null }> = [];
  let inChapter2 = false;
  let activeHeadingId: string | null = null;

  if (body) {
    const children = Array.from(body.children);
    for (const child of children) {
      const text = getParagraphText(child).toLowerCase().replace(/\s+/g, ' ').trim();

      if (text.includes('chapter 2') || text.includes('activity head 1')) {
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

      // Never touch logos on pages 1-4
      if (currentPage >= 5) {
        const slots = extractDrawingsFromElement(child, currentPage, relsMap, allDocDrawings);
        for (const slot of slots) {
          allSlots.push({ ...slot, activeHeadingId });
        }
      }

      currentPage += countPageBreaksInElement(child);
    }
  }

  const activitySlots: Record<string, DetectedImageSlot[]> = {};
  const usedKeys = new Set<string>();
  const getSlotKey = (s: DetectedImageSlot): string =>
    s.drawingIndex !== undefined ? `idx:${s.drawingIndex}` : `rid:${s.rId}`;

  for (const act of REPORT_ACTIVITIES) {
    // 1. Prefer heading-matched slots inside Chapter 2
    const matched = allSlots.filter(
      (s) => !usedKeys.has(getSlotKey(s)) && s.activeHeadingId === act.id,
    );

    // 2. Supplement with target page slots if needed
    if (matched.length < act.requiredPhotos) {
      const byPage = allSlots.filter(
        (s) => !usedKeys.has(getSlotKey(s)) && act.targetPages.includes(s.pageNumber),
      );
      for (const item of byPage) {
        if (!matched.some((m) => getSlotKey(m) === getSlotKey(item))) {
          matched.push(item);
        }
      }
    }

    const finalMatched = matched.slice(0, act.requiredPhotos);
    for (const m of finalMatched) {
      usedKeys.add(getSlotKey(m));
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

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

function getImageExtensionAndMime(file: File): { ext: string; mime: string } {
  const nameMatch = file.name.toLowerCase().match(/\.(jpe?g|png)$/);
  if (nameMatch) {
    const ext = nameMatch[1];
    return {
      ext,
      mime: ext === 'png' ? 'image/png' : 'image/jpeg',
    };
  }
  if (file.type === 'image/png') {
    return { ext: 'png', mime: 'image/png' };
  }
  return { ext: 'jpg', mime: 'image/jpeg' };
}

async function readImageDimensions(
  file: File,
): Promise<{ width: number; height: number } | null> {
  if (typeof createImageBitmap !== 'function') {
    return null;
  }
  try {
    const bitmap = await createImageBitmap(file);
    try {
      if (bitmap.width > 0 && bitmap.height > 0) {
        return { width: bitmap.width, height: bitmap.height };
      }
      return null;
    } finally {
      bitmap.close();
    }
  } catch {
    return null;
  }
}

function computeAspectFitExtent(
  maxCx: number,
  maxCy: number,
  dims: { width: number; height: number } | null,
): { cx: number; cy: number } {
  if (!dims || dims.width <= 0 || dims.height <= 0) {
    return { cx: maxCx, cy: maxCy };
  }
  const srcRatio = dims.width / dims.height;
  const boxRatio = maxCx / maxCy;
  if (srcRatio >= boxRatio) {
    return {
      cx: maxCx,
      cy: Math.max(1, Math.round(maxCx / srcRatio)),
    };
  }
  return {
    cx: Math.max(1, Math.round(maxCy * srcRatio)),
    cy: maxCy,
  };
}

function setDrawingExtent(drawing: Element, cx: number, cy: number): void {
  for (const ext of [
    drawing.getElementsByTagNameNS(WP_NS, 'extent')[0],
    drawing.getElementsByTagNameNS(A_NS, 'ext')[0],
  ]) {
    if (ext) {
      ext.setAttribute('cx', String(cx));
      ext.setAttribute('cy', String(cy));
    }
  }
}

function ensureContentTypeDefault(
  contentTypesDoc: Document | null,
  ext: string,
  mime: string,
): boolean {
  if (!contentTypesDoc) return false;
  const defaults = Array.from(contentTypesDoc.getElementsByTagName('Default'));
  const exists = defaults.some(
    (d) => (d.getAttribute('Extension') ?? '').toLowerCase() === ext.toLowerCase(),
  );
  if (exists) return false;
  const defEl = contentTypesDoc.createElementNS(
    contentTypesDoc.documentElement.namespaceURI,
    'Default',
  );
  defEl.setAttribute('Extension', ext);
  defEl.setAttribute('ContentType', mime);
  contentTypesDoc.documentElement.appendChild(defEl);
  return true;
}

function removeAlternateFallbackIfPresent(drawing: Element): void {
  let curr: Element | null = drawing.parentElement;
  while (curr) {
    if (
      curr.localName === 'AlternateContent' &&
      (curr.namespaceURI === MC_NS || curr.nodeName.endsWith(':AlternateContent'))
    ) {
      const children = Array.from(curr.children);
      for (const child of children) {
        if (child.localName === 'Fallback') {
          curr.removeChild(child);
        }
      }
      break;
    }
    curr = curr.parentElement;
  }
}

/**
 * Generates the customized .docx file by replacing NAME and USN in the initial
 * 4 pages and inserting the 10 activity photographs into their reserved slots.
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

  // 1. Replace NAME & USN in initial 4 pages of word/document.xml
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

  // 2. Replace reserved activity image slots with proportionally cropped/resized photos
  const relsFile = zip.file('word/_rels/document.xml.rels');
  const relsXmlText = relsFile ? await relsFile.async('string') : null;
  const relsDoc = relsXmlText ? parseXml(relsXmlText) : null;
  let relsModified = false;

  const contentTypesFile = zip.file('[Content_Types].xml');
  const contentTypesText = contentTypesFile ? await contentTypesFile.async('string') : null;
  const contentTypesDoc = contentTypesText ? parseXml(contentTypesText) : null;
  let contentTypesModified = false;

  const allDocDrawings = Array.from(doc.getElementsByTagNameNS(W_NS, 'drawing'));
  const existingRIds = new Set<string>();
  if (relsDoc) {
    for (const rel of Array.from(relsDoc.getElementsByTagName('Relationship'))) {
      const id = rel.getAttribute('Id');
      if (id) existingRIds.add(id);
    }
  }

  const createUniqueRId = (base: string): string => {
    let candidate = base;
    let suffix = 1;
    while (existingRIds.has(candidate)) {
      candidate = `${base}_${suffix}`;
      suffix += 1;
    }
    existingRIds.add(candidate);
    return candidate;
  };

  const replaceDrawingWithRawFile = async (
    targetDrawing: Element | undefined,
    slot: DetectedImageSlot,
    photoFile: File,
    actId: string,
    slotNumber: number,
    maxCx: number,
    maxCy: number,
  ): Promise<void> => {
    const rawBytes = new Uint8Array(await photoFile.arrayBuffer());
    const dims = await readImageDimensions(photoFile);
    const { cx: fitCx, cy: fitCy } = computeAspectFitExtent(maxCx, maxCy, dims);
    const { ext, mime } = getImageExtensionAndMime(photoFile);

    if (targetDrawing && relsDoc) {
      const cleanId = actId.replace(/[^a-zA-Z0-9]/g, '_');
      const newRId = createUniqueRId(`rId_act_${cleanId}_${slotNumber}`);
      const newMediaRelPath = `media/act_${cleanId}_${slotNumber}.${ext}`;
      const newMediaFullPath = `word/${newMediaRelPath}`;

      zip.file(newMediaFullPath, rawBytes);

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

      if (ensureContentTypeDefault(contentTypesDoc, ext, mime)) {
        contentTypesModified = true;
      }

      const blip = targetDrawing.getElementsByTagNameNS(A_NS, 'blip')[0];
      if (blip) {
        blip.setAttributeNS(R_NS, 'r:embed', newRId);
      }
      setDrawingExtent(targetDrawing, fitCx, fitCy);
      removeAlternateFallbackIfPresent(targetDrawing);
    } else {
      zip.file(slot.mediaPath, rawBytes);
      if (targetDrawing) {
        setDrawingExtent(targetDrawing, fitCx, fitCy);
      }
    }
  };

  const findSlotDrawing = (slot: DetectedImageSlot): Element | undefined => {
    if (
      slot.drawingIndex !== undefined &&
      slot.drawingIndex >= 0 &&
      slot.drawingIndex < allDocDrawings.length
    ) {
      return allDocDrawings[slot.drawingIndex];
    }
    return allDocDrawings.find((d) => {
      const blip = d.getElementsByTagNameNS(A_NS, 'blip')[0];
      const rId = blip?.getAttributeNS(R_NS, 'embed') ?? blip?.getAttribute('r:embed');
      return rId === slot.rId;
    });
  };

  for (const act of REPORT_ACTIVITIES) {
    const pair = photos[act.id];
    const slots = analysis.activitySlots[act.id] ?? [];
    if (!pair || slots.length === 0) continue;

    if (slots.length >= 2) {
      for (let idx = 0; idx < 2; idx += 1) {
        const photoFile = pair[idx];
        const slot = slots[idx];
        if (!photoFile || !slot) continue;

        const targetDrawing = findSlotDrawing(slot);
        await replaceDrawingWithRawFile(
          targetDrawing,
          slot,
          photoFile,
          act.id,
          idx + 1,
          slot.cx,
          slot.cy,
        );
      }
      continue;
    }

    // Single reserved slot fallback: place Photo 1 & Photo 2 side-by-side preserving aspect ratio
    const slot = slots[0];
    const photo1 = pair[0];
    const photo2 = pair[1];
    const targetDrawing = findSlotDrawing(slot);

    const halfCx = Math.min(2650000, Math.max(2000000, Math.round(slot.cx * 0.85)));
    const halfCy = Math.min(slot.cy, Math.round(halfCx * 0.75));

    if (photo1) {
      await replaceDrawingWithRawFile(
        targetDrawing,
        slot,
        photo1,
        act.id,
        1,
        halfCx,
        halfCy,
      );
    }

    if (photo2 && relsDoc && targetDrawing) {
      const parentRun = targetDrawing.parentElement;
      const parentPara = parentRun?.parentElement;

      if (parentRun && parentPara) {
        const rawBytes2 = new Uint8Array(await photo2.arrayBuffer());
        const dims2 = await readImageDimensions(photo2);
        const { cx: fitCx2, cy: fitCy2 } = computeAspectFitExtent(halfCx, halfCy, dims2);
        const { ext: ext2, mime: mime2 } = getImageExtensionAndMime(photo2);

        const cleanId = act.id.replace(/[^a-zA-Z0-9]/g, '_');
        const newRId = createUniqueRId(`rId_act_${cleanId}_2`);
        const newMediaRelPath = `media/act_${cleanId}_2.${ext2}`;
        const newMediaFullPath = `word/${newMediaRelPath}`;

        zip.file(newMediaFullPath, rawBytes2);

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

        if (ensureContentTypeDefault(contentTypesDoc, ext2, mime2)) {
          contentTypesModified = true;
        }

        const spaceRun = doc.createElementNS(W_NS, 'w:r');
        const spaceT = doc.createElementNS(W_NS, 'w:t');
        spaceT.setAttribute('xml:space', 'preserve');
        spaceT.textContent = '  ';
        spaceRun.appendChild(spaceT);

        const clonedRun = parentRun.cloneNode(true) as Element;
        const clonedDrawing = clonedRun.getElementsByTagNameNS(W_NS, 'drawing')[0];
        const clonedBlip = clonedRun.getElementsByTagNameNS(A_NS, 'blip')[0];
        if (clonedBlip) {
          clonedBlip.setAttributeNS(R_NS, 'r:embed', newRId);
        }
        if (clonedDrawing) {
          setDrawingExtent(clonedDrawing, fitCx2, fitCy2);
          removeAlternateFallbackIfPresent(clonedDrawing);
        }

        parentPara.insertBefore(clonedRun, parentRun.nextSibling);
        parentPara.insertBefore(spaceRun, clonedRun);
      }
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

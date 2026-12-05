// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import {
  REPORT_ACTIVITIES,
  analyzeDocxTemplate,
  generateCustomizedDocx,
} from './docxActivityReport';

function buildDrawingXml(rId: string): string {
  return `
    <w:p>
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="2743200" cy="2057400"/>
            <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:graphicData>
                <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                  <pic:blipFill>
                    <a:blip r:embed="${rId}"/>
                  </pic:blipFill>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
  `;
}

async function createSharedRIdDocx(): Promise<File> {
  const zip = new JSZip();

  // rId1..rId3 are logos on pages 1..3; rId4 is a single shared placeholder icon reused across ALL 10 Chapter 2 slots!
  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
  <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo1.png"/>
    <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo2.png"/>
    <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo3.png"/>
    <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/placeholder.png"/>
  </Relationships>`;

  for (const name of ['logo1.png', 'logo2.png', 'logo3.png', 'placeholder.png']) {
    zip.file(`word/media/${name}`, new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]));
  }

  const pages: string[] = [];
  pages.push(`${buildDrawingXml('rId1')}<w:p><w:r><w:t>Submitted By NAME(USN)</w:t></w:r></w:p>${buildDrawingXml('rId2')}`);
  pages.push(`${buildDrawingXml('rId3')}<w:p><w:r><w:t>carried out by NAME(USN) bonafide student</w:t></w:r></w:p>`);
  pages.push(`<w:p><w:r><w:t>I, NAME (USN) student of 7th semester</w:t></w:r></w:p>`);
  pages.push(`<w:p><w:r><w:t>Cordially NAME  (USN)</w:t></w:r></w:p>`);
  pages.push(`<w:p><w:r><w:t>ABSTRACT</w:t></w:r></w:p>`);
  pages.push(`<w:p><w:r><w:t>CHAPTER 1 INTRODUCTION</w:t></w:r></w:p>`);
  pages.push(`<w:p><w:r><w:t>Intro 7</w:t></w:r></w:p>`);
  pages.push(`<w:p><w:r><w:t>Intro 8</w:t></w:r></w:p>`);
  // Pages 9 & 10: Activity 1 (2 slots reusing rId4)
  pages.push(`<w:p><w:r><w:t>CHAPTER 2</w:t></w:r></w:p><w:p><w:r><w:t>ACTIVITY HEAD 1 CONTRIBUTION TO SWACHH BHARAT MISSION</w:t></w:r></w:p>${buildDrawingXml('rId4')}`);
  pages.push(`${buildDrawingXml('rId4')}`);
  pages.push(`<w:p><w:r><w:t>Page 11</w:t></w:r></w:p>`);
  // Page 12: Activity 2 (2 slots reusing rId4)
  pages.push(`<w:p><w:r><w:t>ACTIVITY HEAD 2: PROMOTION TO APPROPRIATE TECHNOLOGY</w:t></w:r></w:p>${buildDrawingXml('rId4')}${buildDrawingXml('rId4')}`);
  pages.push(`<w:p><w:r><w:t>Page 13</w:t></w:r></w:p>`);
  pages.push(`<w:p><w:r><w:t>Page 14</w:t></w:r></w:p>`);
  // Page 15: Activity 3 (2 slots reusing rId4)
  pages.push(`<w:p><w:r><w:t>ACTIVITY HEAD 3: HELPING LOCAL SCHOOLS ACHIEVE BETTER RESULTS</w:t></w:r></w:p>${buildDrawingXml('rId4')}${buildDrawingXml('rId4')}`);
  pages.push(`<w:p><w:r><w:t>Page 16</w:t></w:r></w:p>`);
  // Page 17: Activity 4 (2 slots reusing rId4)
  pages.push(`<w:p><w:r><w:t>ACTIVITY HEAD 4: FACILITATING 100% DIGITIZED MONEY TRANSACTIONS</w:t></w:r></w:p>${buildDrawingXml('rId4')}${buildDrawingXml('rId4')}`);
  pages.push(`<w:p><w:r><w:t>Page 18</w:t></w:r></w:p>`);
  // Page 19: Activity 5 (2 slots reusing rId4)
  pages.push(`<w:p><w:r><w:t>ACTIVITY HEAD 5</w:t></w:r></w:p><w:p><w:r><w:t>5.1 FOOD PRESERVATION / PACKAGING</w:t></w:r></w:p>${buildDrawingXml('rId4')}${buildDrawingXml('rId4')}`);

  const bodyContent = pages.join('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
  <w:document
    xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
    <w:body>${bodyContent}</w:body>
  </w:document>`;

  zip.file('word/document.xml', docXml);
  zip.file('word/_rels/document.xml.rels', relsXml);

  const bytes = await zip.generateAsync({ type: 'uint8array' });
  const copy = new Uint8Array(bytes);
  return new File([copy], 'Shared_RId_Report.docx', {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

describe('docxActivityReport shared-rId and placeholder handling', () => {
  it('detects all 2/2 slots for all 5 activities even when Word reuses the same rId', async () => {
    const file = await createSharedRIdDocx();
    const { analysis } = await analyzeDocxTemplate(file);

    expect(analysis.namePlaceholderCount).toBe(4);
    expect(analysis.usnPlaceholderCount).toBe(4);

    const allIndices = new Set<number>();
    for (const act of REPORT_ACTIVITIES) {
      const slots = analysis.activitySlots[act.id];
      expect(slots).toHaveLength(2);
      for (const s of slots) {
        allIndices.add(s.drawingIndex);
      }
    }
    // 10 distinct <w:drawing> indices (indices 3..12, skipping logos 0..2)
    expect(allIndices.size).toBe(10);
  });

  it('replaces NAME and USN on pages 1-4 cleanly', async () => {
    const file = await createSharedRIdDocx();
    const { analysis } = await analyzeDocxTemplate(file);

    const { docxBytes } = await generateCustomizedDocx({
      sourceFile: file,
      studentName: 'Akash',
      usn: '3BK22CD001',
      photos: {},
      analysis,
    });

    const outZip = await JSZip.loadAsync(docxBytes);
    const outXml = await outZip.file('word/document.xml')!.async('string');

    expect(outXml).toContain('Submitted By Akash(3BK22CD001)');
    expect(outXml).toContain('carried out by Akash(3BK22CD001) bonafide student');
    expect(outXml).toContain('I, Akash (3BK22CD001) student of 7th semester');
    expect(outXml).toContain('Cordially Akash  (3BK22CD001)');
  });
});

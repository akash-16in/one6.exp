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

async function createBkitReferenceMockDocx(): Promise<File> {
  const zip = new JSZip();

  const relsEntries: string[] = [];
  // rId1..rId3 are logos on pages 1..3; rId4..rId9 are Chapter 2 activity placeholders
  for (let i = 1; i <= 9; i += 1) {
    relsEntries.push(
      `<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image${i}.png"/>`,
    );
    zip.file(`word/media/image${i}.png`, new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]));
  }

  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
  <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    ${relsEntries.join('\n')}
  </Relationships>`;

  const pages: string[] = [];
  // Page 1: Cover page with VTU + BKIT logos and NAME(USN)
  pages.push(`${buildDrawingXml('rId1')}<w:p><w:r><w:t>Submitted By NAME(USN)</w:t></w:r></w:p>${buildDrawingXml('rId2')}`);
  // Page 2: Certificate with BKIT logo and NAME(USN)
  pages.push(`${buildDrawingXml('rId3')}<w:p><w:r><w:t>carried out by NAME(USN) bonafide student</w:t></w:r></w:p>`);
  // Page 3: Declaration with NAME (USN)
  pages.push(`<w:p><w:r><w:t>I, NAME (USN) student of 7th semester</w:t></w:r></w:p>`);
  // Page 4: Acknowledgments with NAME  (USN)
  pages.push(`<w:p><w:r><w:t>Cordially NAME  (USN)</w:t></w:r></w:p>`);
  // Page 5: Abstract + Index
  pages.push(`<w:p><w:r><w:t>ABSTRACT</w:t></w:r></w:p><w:p><w:r><w:t>Contribution to Swachh Bharat Mission, Promotion to Appropriate Technology</w:t></w:r></w:p>`);
  // Page 6..8: Chapter 1 Introduction (mentions all 5 activities, must NOT capture slots)
  pages.push(`<w:p><w:r><w:t>CHAPTER 1 INTRODUCTION</w:t></w:r></w:p><w:p><w:r><w:t>Food preservation</w:t></w:r></w:p>`);
  pages.push(`<w:p><w:r><w:t>Intro page 7</w:t></w:r></w:p>`);
  pages.push(`<w:p><w:r><w:t>Intro page 8</w:t></w:r></w:p>`);
  // Page 9 & 10: Chapter 2 Activity Head 1 (2 placeholder images)
  pages.push(`<w:p><w:r><w:t>CHAPTER 2</w:t></w:r></w:p><w:p><w:r><w:t>ACTIVITY HEAD 1</w:t></w:r></w:p><w:p><w:r><w:t>CONTRIBUTION TO SWACHH BHARAT MISSION</w:t></w:r></w:p>${buildDrawingXml('rId4')}`);
  pages.push(`${buildDrawingXml('rId5')}`);
  // Page 11
  pages.push(`<w:p><w:r><w:t>Page 11</w:t></w:r></w:p>`);
  // Page 12: Activity Head 2 (1 placeholder image)
  pages.push(`<w:p><w:r><w:t>ACTIVITY HEAD 2: PROMOTION TO APPROPRIATE TECHNOLOGY</w:t></w:r></w:p>${buildDrawingXml('rId6')}`);
  // Pages 13..14
  pages.push(`<w:p><w:r><w:t>Page 13</w:t></w:r></w:p>`);
  pages.push(`<w:p><w:r><w:t>Page 14</w:t></w:r></w:p>`);
  // Page 15: Activity Head 3 (1 placeholder image)
  pages.push(`<w:p><w:r><w:t>ACTIVITY HEAD 3: HELPING LOCAL SCHOOLS ACHIEVE BETTER RESULTS</w:t></w:r></w:p>${buildDrawingXml('rId7')}`);
  // Page 16
  pages.push(`<w:p><w:r><w:t>Page 16</w:t></w:r></w:p>`);
  // Page 17: Activity Head 4 (1 placeholder image)
  pages.push(`<w:p><w:r><w:t>ACTIVITY HEAD 4: FACILITATING 100% DIGITIZED MONEY TRANSACTIONS</w:t></w:r></w:p>${buildDrawingXml('rId8')}`);
  // Page 18
  pages.push(`<w:p><w:r><w:t>Page 18</w:t></w:r></w:p>`);
  // Page 19: Activity Head 5 (1 placeholder image)
  pages.push(`<w:p><w:r><w:t>ACTIVITY HEAD 5</w:t></w:r></w:p><w:p><w:r><w:t>5.1 FOOD PRESERVATION / PACKAGING</w:t></w:r></w:p>${buildDrawingXml('rId9')}`);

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
  return new File([copy], 'AICTE_Activity_Report.docx', {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

describe('docxActivityReport (BKIT AICTE reference template)', () => {
  it('defines all 5 activities requiring 10 total photographs', () => {
    expect(REPORT_ACTIVITIES).toHaveLength(5);
    const totalRequired = REPORT_ACTIVITIES.reduce((sum, a) => sum + a.requiredPhotos, 0);
    expect(totalRequired).toBe(10);
  });

  it('detects NAME/USN on pages 1-4 and maps Chapter 2 activity slots while ignoring logos on pages 1-4', async () => {
    const file = await createBkitReferenceMockDocx();
    const { analysis } = await analyzeDocxTemplate(file);

    expect(analysis.namePlaceholderCount).toBe(4);
    expect(analysis.usnPlaceholderCount).toBe(4);
    expect(analysis.estimatedPages).toBe(19);

    // Activity 1 has 2 slots (rId4, rId5), Activities 2..5 have 1 slot each (rId6..rId9)
    expect(analysis.activitySlots['swachh-bharat'].map((s) => s.rId)).toEqual(['rId4', 'rId5']);
    expect(analysis.activitySlots['appropriate-tech'].map((s) => s.rId)).toEqual(['rId6']);
    expect(analysis.activitySlots['helping-students'].map((s) => s.rId)).toEqual(['rId7']);
    expect(analysis.activitySlots['digital-transaction'].map((s) => s.rId)).toEqual(['rId8']);
    expect(analysis.activitySlots['food-preservation'].map((s) => s.rId)).toEqual(['rId9']);
  });

  it('replaces NAME(USN), NAME (USN), and NAME  (USN) across pages 1-4 cleanly', async () => {
    const file = await createBkitReferenceMockDocx();
    const { analysis } = await analyzeDocxTemplate(file);

    const { docxBytes, outputFileName } = await generateCustomizedDocx({
      sourceFile: file,
      studentName: 'Aarav Sharma',
      usn: '3BK22CD001',
      photos: {},
      analysis,
    });

    expect(outputFileName).toBe('AICTE_Activity_Report_3BK22CD001.docx');

    const outZip = await JSZip.loadAsync(docxBytes);
    const outXml = await outZip.file('word/document.xml')!.async('string');

    expect(outXml).toContain('Submitted By Aarav Sharma(3BK22CD001)');
    expect(outXml).toContain('carried out by Aarav Sharma(3BK22CD001) bonafide student');
    expect(outXml).toContain('I, Aarav Sharma (3BK22CD001) student of 7th semester');
    expect(outXml).toContain('Cordially Aarav Sharma  (3BK22CD001)');
  });
});

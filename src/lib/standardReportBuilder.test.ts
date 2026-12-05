import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { generateStandardAicteReportDocx } from './standardReportBuilder';

describe('generateStandardAicteReportDocx', () => {
  it('generates a valid .docx archive with Student Name, USN, and all 5 activity sections', async () => {
    const { docxBytes, outputFileName } = await generateStandardAicteReportDocx({
      studentName: 'Rohan Kulkarni',
      usn: '3bk22cd015',
      photos: {},
    });

    expect(outputFileName).toBe('AICTE_Activity_Report_3BK22CD015.docx');

    const zip = await JSZip.loadAsync(docxBytes);
    expect(zip.file('[Content_Types].xml')).not.toBeNull();
    expect(zip.file('_rels/.rels')).not.toBeNull();
    expect(zip.file('word/document.xml')).not.toBeNull();
    expect(zip.file('word/_rels/document.xml.rels')).not.toBeNull();

    const docXml = await zip.file('word/document.xml')!.async('string');
    expect(docXml).toContain('Rohan Kulkarni (3BK22CD015)');
    expect(docXml).toContain('I, Rohan Kulkarni (3BK22CD015) student of 7th semester');
    expect(docXml).not.toContain('NAME(USN)');
    expect(docXml).not.toContain('I, Akash (USN)');

    expect(docXml).toContain('ACTIVITY HEAD 1: CONTRIBUTION TO SWACHH BHARAT MISSION');
    expect(docXml).toContain('ACTIVITY HEAD 2: PROMOTION TO APPROPRIATE TECHNOLOGY');
    expect(docXml).toContain('ACTIVITY HEAD 3: HELPING LOCAL SCHOOLS ACHIEVE BETTER RESULTS');
    expect(docXml).toContain('ACTIVITY HEAD 4: FACILITATING 100% DIGITIZED MONEY TRANSACTIONS');
    expect(docXml).toContain('ACTIVITY HEAD 5: FOOD PRESERVATION / PACKAGING');

    for (let i = 1; i <= 10; i += 1) {
      expect(docXml).toContain(`r:embed="rIdImg${i}"`);
    }
  });
});

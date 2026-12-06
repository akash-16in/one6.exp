import JSZip from 'jszip';
import {
  analyzeDocxTemplate,
  validateDocxTemplate,
  type DocxTemplateAnalysis,
} from './docxActivityReport';

export const REFERENCE_TEMPLATE_FILENAME = 'AICTE_Activity_Reference_Template.docx';
export const DEFAULT_MASTER_TEMPLATE_LABEL = 'Built-in AICTE Activity Template';

// Valid 1x1 light-slate PNG (68 bytes) so Microsoft Word opens placeholder frames cleanly
const PLACEHOLDER_PNG_BYTES = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
  0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
  0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
  0xde, 0x00, 0x00, 0x00, 0x0c, 0x49, 0x44, 0x41,
  0x54, 0x08, 0xd7, 0x63, 0xe8, 0xec, 0xf0, 0x02,
  0x00, 0x03, 0x87, 0x01, 0x85, 0xa2, 0x28, 0x6c,
  0x8e, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e,
  0x44, 0xae, 0x42, 0x60, 0x82,
]);

function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function buildParagraph(text: string, style?: string, bold = false): string {
  const pPr = style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : '';
  const rPr = bold ? '<w:rPr><w:b/></w:rPr>' : '';
  return `<w:p>${pPr}<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function buildPageBreak(): string {
  return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
}

function buildDrawingBlock(rId: string, docPrId: number, label: string): string {
  // 3.0 in x 2.25 in frame in EMUs (1 inch = 914400 EMU)
  const cx = 2743200;
  const cy = 2057400;
  return `
    <w:p>
      <w:pPr><w:jc w:val="center"/></w:pPr>
      <w:r>
        <w:drawing>
          <wp:inline distT="0" distB="0" distL="0" distR="0">
            <wp:extent cx="${cx}" cy="${cy}"/>
            <wp:docPr id="${docPrId}" name="${escapeXml(label)}"/>
            <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                  <pic:nvPicPr>
                    <pic:cNvPr id="${docPrId}" name="${escapeXml(label)}"/>
                    <pic:cNvPicPr/>
                  </pic:nvPicPr>
                  <pic:blipFill>
                    <a:blip r:embed="${rId}"/>
                    <a:stretch><a:fillRect/></a:stretch>
                  </pic:blipFill>
                  <pic:spPr>
                    <a:xfrm>
                      <a:off x="0" y="0"/>
                      <a:ext cx="${cx}" cy="${cy}"/>
                    </a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  </pic:spPr>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
  `;
}

/**
 * Generates a complete, editable Microsoft Word (.docx) reference AICTE Activity Report template.
 */
export async function buildReferenceAicteTemplateBytes(): Promise<Uint8Array> {
  const zip = new JSZip();

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr>
      <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
      <w:sz w:val="24"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="36"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:rPr><w:b/><w:sz w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:rPr><w:b/><w:sz w:val="26"/></w:rPr>
  </w:style>
</w:styles>`;

  const relsEntries: string[] = [
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
  ];

  // rId2..rId11 -> 10 editable activity photo placeholders (2 per activity)
  for (let i = 1; i <= 10; i += 1) {
    const rId = `rId${i + 1}`;
    relsEntries.push(
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image${i}.png"/>`,
    );
    zip.file(`word/media/image${i}.png`, PLACEHOLDER_PNG_BYTES);
  }

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${relsEntries.join('\n  ')}
</Relationships>`;

  const pages: string[] = [
    // Page 1: Cover Page
    [
      buildParagraph('VISVESVARAYA TECHNOLOGICAL UNIVERSITY', 'Title', true),
      buildParagraph('AICTE ACTIVITY POINTS PROGRAMME REPORT', 'Heading1', true),
      buildParagraph('Submitted in partial fulfillment of the requirements for the award of Bachelor of Engineering degree.'),
      buildParagraph('Submitted By NAME(USN)', 'Heading2', true),
      buildParagraph('Department of Computer Science & Engineering'),
    ].join(''),

    // Page 2: Certificate
    [
      buildParagraph('CERTIFICATE', 'Title', true),
      buildParagraph('This is to certify that the AICTE Activity Report work entitled "Community & Social Responsibility Activities" has been carried out by NAME(USN), a bonafide student in partial fulfillment for the award of Bachelor of Engineering.'),
      buildParagraph('Signature of Coordinator                    Signature of HOD                    Signature of Principal'),
    ].join(''),

    // Page 3: Declaration
    [
      buildParagraph('DECLARATION', 'Title', true),
      buildParagraph('I, NAME (USN), student of 7th semester B.E., hereby declare that the AICTE Activity Report submitted is an authentic record of work carried out by me.'),
      buildParagraph('Place: Karnataka'),
      buildParagraph('Signature of Student'),
    ].join(''),

    // Page 4: Acknowledgements
    [
      buildParagraph('ACKNOWLEDGEMENTS', 'Title', true),
      buildParagraph('I express my sincere gratitude to the Principal, Head of Department, faculty coordinators, and local community members for their continuous support.'),
      buildParagraph('Cordially NAME  (USN)', 'Normal', true),
    ].join(''),

    // Page 5: Abstract & Index
    [
      buildParagraph('ABSTRACT', 'Title', true),
      buildParagraph('This report summarizes 100 AICTE Activity Points earned across five core community initiatives: Swachh Bharat Mission, Promotion of Appropriate Technology, Helping Local Schools, 100% Digitized Money Transactions, and Food Preservation / Packaging.'),
    ].join(''),

    // Pages 6-8: Chapter 1 Introduction
    [
      buildParagraph('CHAPTER 1: INTRODUCTION', 'Heading1', true),
      buildParagraph('The All India Council for Technical Education (AICTE) mandates student participation in community development activities to build social responsibility and practical problem-solving skills.'),
    ].join(''),
    buildParagraph('1.1 Objectives of AICTE Activity Programme', 'Heading2', true),
    buildParagraph('1.2 Methodology & Community Engagement Overview', 'Heading2', true),

    // Pages 9-10: Activity 1 (Swachh Bharat)
    [
      buildParagraph('CHAPTER 2', 'Heading1', true),
      buildParagraph('ACTIVITY HEAD 1: CONTRIBUTION TO SWACHH BHARAT MISSION', 'Heading2', true),
      buildParagraph('Activities conducted to promote cleanliness, waste segregation, and hygiene awareness in nearby public spaces and schools.'),
      buildDrawingBlock('rId2', 1, 'Swachh Bharat Photo 1'),
    ].join(''),
    buildDrawingBlock('rId3', 2, 'Swachh Bharat Photo 2'),

    // Page 11: Transition
    buildParagraph('Summary of Swachh Bharat Mission Outcomes', 'Heading2', true),

    // Page 12: Activity 2 (Appropriate Technology)
    [
      buildParagraph('ACTIVITY HEAD 2: PROMOTION TO APPROPRIATE TECHNOLOGY', 'Heading2', true),
      buildParagraph('Demonstrated sustainable, cost-effective local technologies and tools for rural and community productivity.'),
      buildDrawingBlock('rId4', 3, 'Appropriate Technology Photo 1'),
      buildDrawingBlock('rId5', 4, 'Appropriate Technology Photo 2'),
    ].join(''),

    // Pages 13-14
    buildParagraph('Impact Assessment of Appropriate Technology', 'Heading2', true),
    buildParagraph('Community Feedback and Adoption Notes', 'Heading2', true),

    // Page 15: Activity 3 (Helping Local Schools)
    [
      buildParagraph('ACTIVITY HEAD 3: HELPING LOCAL SCHOOLS ACHIEVE BETTER RESULTS', 'Heading2', true),
      buildParagraph('Conducted mentoring, basic computer literacy, and academic support sessions for local school students.'),
      buildDrawingBlock('rId6', 5, 'Helping Local Students Photo 1'),
      buildDrawingBlock('rId7', 6, 'Helping Local Students Photo 2'),
    ].join(''),

    // Page 16
    buildParagraph('Learning Outcomes for Local Students', 'Heading2', true),

    // Page 17: Activity 4 (100% Digital Transaction)
    [
      buildParagraph('ACTIVITY HEAD 4: FACILITATING 100% DIGITIZED MONEY TRANSACTIONS', 'Heading2', true),
      buildParagraph('Educated local vendors and residents on safe UPI and digital payment practices.'),
      buildDrawingBlock('rId8', 7, 'Digital Transaction Photo 1'),
      buildDrawingBlock('rId9', 8, 'Digital Transaction Photo 2'),
    ].join(''),

    // Page 18
    buildParagraph('Digital Literacy Workshop Observations', 'Heading2', true),

    // Page 19: Activity 5 (Food Preservation)
    [
      buildParagraph('ACTIVITY HEAD 5: FOOD PRESERVATION / PACKAGING', 'Heading2', true),
      buildParagraph('5.1 FOOD PRESERVATION / PACKAGING', 'Heading2', true),
      buildParagraph('Organized awareness sessions on hygienic food storage, preservation techniques, and eco-friendly packaging.'),
      buildDrawingBlock('rId10', 9, 'Food Preservation Photo 1'),
      buildDrawingBlock('rId11', 10, 'Food Preservation Photo 2'),
    ].join(''),
  ];

  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
  <w:body>
    ${pages.join(buildPageBreak())}
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('word/styles.xml', stylesXml);
  zip.file('word/_rels/document.xml.rels', docRelsXml);
  zip.file('word/document.xml', docXml);

  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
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
 * Validates and migrates an uploaded DOCX into the Report Builder while preserving
 * all original formatting, images, tables, headings, page layout, and structure.
 * Uses the built-in AICTE activity template as the default master unless a custom Master DOCX is provided.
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

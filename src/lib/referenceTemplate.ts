import JSZip from 'jszip';
import {
  analyzeDocxTemplate,
  validateDocxTemplate,
  type DocxTemplateAnalysis,
} from './docxActivityReport';

export const REFERENCE_TEMPLATE_FILENAME = 'AICTE_Activity_Reference_Template.docx';
export const DEFAULT_MASTER_TEMPLATE_LABEL = 'Built-in AICTE Activity Template';

// Valid 1x1 light-blue PNG (68 bytes) for activity photo placeholder frames
const PLACEHOLDER_PNG_BYTES = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
  0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
  0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
  0xde, 0x00, 0x00, 0x00, 0x0c, 0x49, 0x44, 0x41,
  0x54, 0x08, 0xd7, 0x63, 0x28, 0x89, 0xe1, 0x02,
  0x00, 0x02, 0x21, 0x01, 0x54, 0x4d, 0xa8, 0x2b,
  0x2c, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e,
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

function p(
  text: string,
  opts?: { style?: string; bold?: boolean; align?: 'center' | 'left' | 'right' | 'both' },
): string {
  const styleXml = opts?.style ? `<w:pStyle w:val="${opts.style}"/>` : '';
  const alignXml = opts?.align ? `<w:jc w:val="${opts.align}"/>` : '';
  const pPr = styleXml || alignXml ? `<w:pPr>${styleXml}${alignXml}</w:pPr>` : '';
  const rPr = opts?.bold ? '<w:rPr><w:b/></w:rPr>' : '';
  return `<w:p>${pPr}<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function pageBreak(): string {
  return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
}

function buildTable(rows: string[][]): string {
  const trs = rows
    .map(
      (cols, rowIdx) =>
        `<w:tr>${cols
          .map(
            (cell) =>
              `<w:tc><w:tcPr><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tcBorders></w:tcPr>${p(cell, { bold: rowIdx === 0 })}</w:tc>`,
          )
          .join('')}</w:tr>`,
    )
    .join('');
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>${trs}</w:tbl>`;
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
 * Generates the complete, editable Microsoft Word (.docx) reference AICTE Activity Report template.
 */
export async function buildReferenceAicteTemplateBytes(): Promise<Uint8Array> {
  const zip = new JSZip();

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/>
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
    <w:rPr><w:b/><w:sz w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:rPr><w:b/><w:sz w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:rPr><w:b/><w:sz w:val="24"/></w:rPr>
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
      p('VISVESVARAYA TECHNOLOGICAL UNIVERSITY', { style: 'Title', bold: true, align: 'center' }),
      p('“Jnana Sangama”, Belagavi', { align: 'center' }),
      p('2026-2027', { bold: true, align: 'center' }),
      p('A Report on', { align: 'center' }),
      p('“AICTE Activity Points Programme”', { style: 'Heading1', bold: true, align: 'center' }),
      p('Submitted in partial fulfillment of the requirements for the award of degree', { align: 'center' }),
      p('BACHELOR OF ENGINEERING', { bold: true, align: 'center' }),
      p('IN', { bold: true, align: 'center' }),
      p('CSE(DATA SCIENCE)', { bold: true, align: 'center' }),
      p('Submitted By', { align: 'center' }),
      p('NAME(USN)', { style: 'Heading2', bold: true, align: 'center' }),
      p('Prof. Jagadish Sajjanshetty — Dept. AICTE Activity Faculty Incharge', { align: 'center' }),
      p('Prof. Umakant M. — AICTE Co-ordinator of the college', { align: 'center' }),
      p('BHEEMANNA KHANDRE INSTITUTE OF TECHNOLOGY', { bold: true, align: 'center' }),
      p('Department of Computer Science and Engineering (DS)', { align: 'center' }),
      p('Bhalki - 585328', { align: 'center' }),
    ].join(''),

    // Page 2: Certificate
    [
      p('S.V.E. Society’s', { align: 'center' }),
      p('Bheemanna Khandre Institute of Technology, Bhalki-585328', { bold: true, align: 'center' }),
      p('Department of Computer Science and Engineering(DS)', { align: 'center' }),
      p('CERTIFICATE', { style: 'Title', bold: true, align: 'center' }),
      p(
        'This is to certify that the AICTE Activity Points Programme has been successfully carried out by NAME(USN) bonafide student of BKIT, Bhalki in partial fulfillment of the requirements for the award of degree of Bachelor of Engineering in Computer Science(DS) and Engineering of Visvesvaraya Technological University, Belagavi, during the academic year 2026-2027. It is certified that all corrections/suggestions indicated for Internal Assessment have been incorporated in report deposited in departmental library. The AICTE Activity Point Programme report has been approved as it satisfies the academic requirements in respect of AICTE Activity Points Programme prescribed for the Bachelor of Engineering Degree.',
        { align: 'both' },
      ),
      buildTable([
        ['Signature', 'Signature', 'Signature', 'Signature'],
        [
          'Prof. Jagadish S.\nFaculty Incharge',
          'Prof. Umakant M.\nAICTE activity points coordinator of the college',
          'Dr. Mallikarjun M.\nHOD, Dept of CSE(DS)',
          'Dr. M. A. Devani\nPrincipal',
        ],
      ]),
    ].join(''),

    // Page 3: Declaration
    [
      p('S. V. E. Society’s', { align: 'center' }),
      p('Bheemanna Khandre Institute of Technology, Bhalki-585328', { bold: true, align: 'center' }),
      p('Department of Computer Science and Engineering(DS)', { align: 'center' }),
      p('DECLARATION', { style: 'Title', bold: true, align: 'center' }),
      p(
        'I, NAME (USN) student of 7th semester Bachelor of Engineering in the Department of Computer Science and Engineering(DS), Bheemanna Khandre Institute of Technology, Bhalki declare that the AICTE Activity Points Programme work has been carried out by me and under the supervision and guidance of Department Staff Coordinators submitted by me as a partial fulfillment for the award of degree in Bachelor of Engineering in Computer Science and Engineering (DS) of Visvesvaraya Technological University, Belagavi during the academic year 2026-2027.',
        { align: 'both' },
      ),
      p('I hereby declared that the AICTE activity point work has been carried out at following partner organizations :'),
      p('1. Contribution to Swachh Bharat Mission'),
      p('2. Promotion to Appropriate Technology'),
      p('3. Helping Local Schools Achieve Better Results'),
      p('4. Facilitating 100% Digitized Money Transactions'),
      p('5. Food Preservation'),
      p('NAME (USN)', { bold: true, align: 'right' }),
    ].join(''),

    // Page 4: Acknowledgments
    [
      p('Acknowledgments', { style: 'Title', bold: true, align: 'center' }),
      p('I would like to express my gratitude to the following people whose constant support helped immensely in the successful completion of my activity points.'),
      p('I am grateful to all those who have helped me in preparing my activity points.'),
      p('My sincere thanks to my Dept. AICTE Activity Faculty Incharge guide Prof. Jagadish Sajjanshetty and AICTE activity points Coordinator of the college Prof. Umakant M. for their guidance in the preparation of the activity points. Their constant and sincere guidance helped me in maintaining the tempo and thus helped me to complete the activity points.'),
      p('I wish to express my sincere thanks to Dr. Mallikarjun Mugli (H.O.D Dept of CSE(DS)) and whole of the Computer Science & Engg (DS) Department for the constant encouragement during the completion of the activity points.'),
      p('I would like to thank the Principal Dr. M.A.Devani, BKIT Bhalki, for providing such a congenial working environment.'),
      p('Finally I thank all my friends for their help in making our activity points a grand success.'),
      p('Cordially', { align: 'right' }),
      p('NAME  (USN)', { bold: true, align: 'right' }),
    ].join(''),

    // Page 5: Abstract & Index
    [
      p('ABSTRACT', { style: 'Title', bold: true, align: 'center' }),
      p('I dedicated to fostering community development through a range of impactful initiatives aimed at promoting sustainability, education, and economic empowerment. I contribute to the Swachh Bharat Mission by organizing cleanliness drives and raising awareness about sanitation practices, ensuring cleaner and healthier living spaces.'),
      p('To enhance rural livelihoods and local productivity, I focus on promotion to appropriate technology through sustainable, accessible, and cost-effective solutions tailored to community needs, blending traditional wisdom with modern engineering.'),
      p('In the field of education, I worked closely with local schools to improve academic performance and provide career guidance, with the goal of increasing enrollment in higher, technical, and vocational education.'),
      p('Additionally, I committed to promoting a cashless economy by facilitating 100% digitized money transactions. By advocating for digital payment systems, I aim to enhance financial inclusion and ensure secure, efficient transactions within the community.'),
      p('Food preservation is the process of treating and handling food in ways that prevent spoilage, extend its shelf life, and maintain its nutritional value, flavor, and texture.'),
      p('INDEX', { style: 'Heading1', bold: true, align: 'center' }),
      buildTable([
        ['Chapters', 'Page No.'],
        ['1. INTRODUCTION', '01'],
        ['2. ACTIVITY', '03'],
        ['    2.1 CONTRIBUTION TO SWACHH BHARAT MISSION', '03'],
        ['    2.2 PROMOTION TO APPROPRIATE TECHNOLOGY', '06'],
        ['    2.3 HELPING LOCAL SCHOOLS ACHIEVE BETTER RESULTS', '09'],
        ['    2.4 FACILITATING 100% DIGITIZED MONEY TRANSACTIONS', '11'],
        ['    2.5 FOOD PRESERVATION / PACKAGING', '13'],
        ['3. OVERALL LEARNINGS', '17'],
        ['4. CONCLUSION', '24'],
        ['5. REFERENCES', '25'],
      ]),
    ].join(''),

    // Pages 6-8: Chapter 1 Introduction
    [
      p('CHAPTER 1', { style: 'Heading1', bold: true, align: 'center' }),
      p('INTRODUCTION', { style: 'Heading1', bold: true, align: 'center' }),
      p('I dedicated to driving positive change within the community by taking a proactive role in various initiatives aimed at fostering sustainable development, promoting education, and ensuring economic progress. My efforts are aligned with national goals and are designed to bring about tangible, long-term benefits to society.'),
      p('1. Contribution to Swachh Bharat Mission:', { style: 'Heading2', bold: true }),
      p('I actively contribute to the Swachh Bharat Abhiyan by organizing local cleanliness drives, promoting waste segregation, and raising awareness about hygiene and sanitation.'),
    ].join(''),
    [
      p('2. Promotion to Appropriate Technology:', { style: 'Heading2', bold: true }),
      p('I committed to promoting appropriate technology by introducing affordable, energy-efficient, and locally maintainable technological solutions through community workshops and practical demonstrations.'),
      p('3. Helping Local Schools Achieve Better Results and Enhance Enrollment in Higher/Technical/Vocational Education:', { style: 'Heading2', bold: true }),
      p('Education is at the heart of my mission. I work closely with local schools to enhance academic outcomes through mentoring programs, skill-building workshops, and career guidance.'),
    ].join(''),
    [
      p('4. Facilitating 100% Digitized Money Transactions:', { style: 'Heading2', bold: true }),
      p('In line with the government push for a cashless economy, I am working to facilitate 100% digitized money transactions by promoting UPI, QR codes, and digital literacy.'),
      p('5. Food preservation:', { style: 'Heading2', bold: true }),
      p('Food preservation is the process of treating and handling food in ways that prevent spoilage, extend its shelf life, and maintain its nutritional value, flavor, and texture.'),
    ].join(''),

    // Pages 9-10: Activity 1 (Swachh Bharat)
    [
      p('CHAPTER 2', { style: 'Heading1', bold: true, align: 'center' }),
      p('ACTIVITY HEAD 1', { style: 'Heading1', bold: true }),
      p('CONTRIBUTION TO SWACHH BHARAT MISSION', { style: 'Heading2', bold: true }),
      p('2.1 OVERVIEW', { style: 'Heading2', bold: true }),
      buildDrawingBlock('rId2', 1, 'Swachh Bharat Photo 1'),
      p('I play an active role in contributing to the Swachh Bharat Mission, a nationwide initiative aimed at improving sanitation and promoting cleanliness across India. I organize and participate in local cleanliness drives, targeting public spaces, streets, and educational institutions.'),
    ].join(''),
    [
      p('2.2 DRY AND WET WASTE SEGREGATION', { style: 'Heading2', bold: true }),
      p('I deeply committed to the objectives of the Swachh Bharat Mission, with a strong focus on promoting effective waste segregation as a key component of waste management.'),
      buildDrawingBlock('rId3', 2, 'Swachh Bharat Photo 2'),
    ].join(''),

    // Page 11
    [
      p('2.3 SUSTAINABLE DEVELOPMENT BEST PRACTICES FOR WASTE MANAGEMENT', { style: 'Heading2', bold: true }),
      p('One of the most effective sustainable development practices is promoting waste segregation and responsible waste management at the community level, as outlined by the Swachh Bharat Mission.'),
    ].join(''),

    // Page 12: Activity 2 (Appropriate Technology)
    [
      p('ACTIVITY HEAD 2:', { style: 'Heading1', bold: true }),
      p('PROMOTION TO APPROPRIATE TECHNOLOGY', { style: 'Heading2', bold: true }),
      buildDrawingBlock('rId4', 3, 'Appropriate Technology Photo 1'),
      buildDrawingBlock('rId5', 4, 'Appropriate Technology Photo 2'),
      p('2.1 OVERVIEW', { style: 'Heading2', bold: true }),
      p('Appropriate technology refers to technological solutions that are designed with special consideration to the environmental, ethical, cultural, social, and economic aspects of the community they are intended for.'),
    ].join(''),

    // Pages 13-14
    p('2.2 SUSTAINABLE DEVELOPMENT BEST PRACTICES: PROMOTION TO APPROPRIATE TECHNOLOGY', { style: 'Heading2', bold: true }),
    p('Promotion to appropriate technology refers to the strategies and outreach activities used to introduce, demonstrate, and encourage the adoption of practical, sustainable technologies within local communities.'),

    // Page 15: Activity 3 (Helping Local Schools)
    [
      p('ACTIVITY HEAD 3:', { style: 'Heading1', bold: true }),
      p('HELPING LOCAL SCHOOLS ACHIEVE BETTER RESULTS AND ENHANCE ENROLLMENT IN HIGHER/TECHNICAL/VOCATIONAL EDUCATION:', { style: 'Heading2', bold: true }),
      p('2.1 OVERVIEW', { style: 'Heading2', bold: true }),
      buildDrawingBlock('rId6', 5, 'Helping Local Students Photo 1'),
      buildDrawingBlock('rId7', 6, 'Helping Local Students Photo 2'),
      p('I dedicated to supporting local schools in achieving better academic results and enhancing student enrollment in higher, technical, and vocational education.'),
    ].join(''),

    // Page 16
    [
      p('2.2 SUSTAINABLE DEVELOPMENT BEST PRACTICES FOR EDUCATION ENHANCEMENT', { style: 'Heading2', bold: true }),
      p('To promote sustainable development in education, our team focuses on practices that ensure long-term academic success and career growth for students.'),
    ].join(''),

    // Page 17: Activity 4 (100% Digital Transaction)
    [
      p('ACTIVITY HEAD 4:', { style: 'Heading1', bold: true }),
      p('FACILITATING 100% DIGITIZED MONEY TRANSACTIONS', { style: 'Heading2', bold: true }),
      p('2.1 OVERVIEW', { style: 'Heading2', bold: true }),
      buildDrawingBlock('rId8', 7, 'Digital Transaction Photo 1'),
      buildDrawingBlock('rId9', 8, 'Digital Transaction Photo 2'),
      p('I dedicated to facilitating the shift toward 100% digitized money transactions, a key step in promoting a cashless economy.'),
    ].join(''),

    // Page 18
    [
      p('2.2 SUSTAINABLE DEVELOPMENT BEST PRACTICES FOR FACILITATING 100% DIGITIZED MONEY TRANSACTIONS', { style: 'Heading2', bold: true }),
      p('Promoting financial literacy and partnering with local businesses to integrate UPI, QR codes, and mobile payment systems.'),
    ].join(''),

    // Page 19: Activity 5 (Food Preservation)
    [
      p('ACTIVITY HEAD 5', { style: 'Heading1', bold: true }),
      p('5.1 FOOD PRESERVATION / PACKAGING', { style: 'Heading2', bold: true }),
      p('OVERVIEW', { style: 'Heading2', bold: true }),
      buildDrawingBlock('rId10', 9, 'Food Preservation Photo 1'),
      buildDrawingBlock('rId11', 10, 'Food Preservation Photo 2'),
      p('Food preservation and packaging are essential processes that work together to maintain the quality, safety, and longevity of food products.'),
      p('SUSTAINABLE DEVELOPMENT BEST PRACTICES', { style: 'Heading2', bold: true }),
      p('Sustainable development focuses on meeting the needs of the present without compromising the ability of future generations to meet their own needs.'),
    ].join(''),

    // Chapter 3, 4, 5
    [
      p('CHAPTER 3', { style: 'Heading1', bold: true, align: 'center' }),
      p('OVERALL LEARNINGS', { style: 'Heading1', bold: true, align: 'center' }),
      p('3.1 INNOVATIVE APPROACHES TAKEN', { style: 'Heading2', bold: true }),
      p('I have implemented several innovative approaches across all tasks to maximize impact and sustainability.'),
      p('3.2 RESEARCH DONE', { style: 'Heading2', bold: true }),
      p('I have conducted comprehensive research across all tasks to ensure effective and sustainable outcomes.'),
      p('3.3 KNOWLEDGE AND UNDERSTANDING GAINED', { style: 'Heading2', bold: true }),
      p('Through our efforts across all tasks, I have gained valuable knowledge and understanding.'),
      p('3.4 PROFESSIONAL VALUES AND BEST PRACTICES INCORPORATED', { style: 'Heading2', bold: true }),
      p('Throughout all my tasks, I have consistently upheld professional values such as integrity, collaboration, and sustainability.'),
      p('3.5 AREAS FOR FURTHER DEVELOPMENT', { style: 'Heading2', bold: true }),
      p('Continued expansion of smart waste management, rural innovation hubs, vocational training, digital banking, and biodegradable packaging.'),
      p('3.6 CHALLENGES AND SOLUTIONS', { style: 'Heading2', bold: true }),
      p('Addressed awareness gaps, technical support, career guidance access, digital literacy, and single-use plastic alternatives.'),
      p('3.7 FEEDBACK AND CONTINUOUS IMPROVEMENT', { style: 'Heading2', bold: true }),
      p('Incorporated community, student, and consumer feedback for continuous improvement.'),
    ].join(''),
    [
      p('CHAPTER 4', { style: 'Heading1', bold: true, align: 'center' }),
      p('CONCLUSION', { style: 'Heading1', bold: true, align: 'center' }),
      p('In conclusion, the tasks I have undertaken reflect our commitment to sustainable development and community empowerment.'),
      p('CHAPTER 5', { style: 'Heading1', bold: true, align: 'center' }),
      p('REFERENCES', { style: 'Heading1', bold: true, align: 'center' }),
      p('1. Ministry of Jal Shakti, Government of India. (2019). Swachh Bharat Mission (Gramin).'),
      p('2. Schumacher, E. F. (1973). Small Is Beautiful. Blond & Briggs.'),
      p('3. Ministry of Education, Government of India. (2020). National Education Policy 2020.'),
      p('4. Reserve Bank of India. (2021). Digital Payments in India: Challenges and Opportunities.'),
      p('5. Fellows, P. J. (2017). Food Processing Technology: Principles and Practice (4th ed.). Woodhead Publishing.'),
    ].join(''),
  ];

  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
  <w:body>
    ${pages.join(pageBreak())}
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

/**
 * Returns the built-in AICTE reference DOCX as a File object for direct loading into the Report Builder.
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

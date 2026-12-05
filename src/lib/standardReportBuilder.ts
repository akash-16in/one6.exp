import JSZip from 'jszip';
import {
  REPORT_ACTIVITIES,
  type ActivityPhotoInputs,
} from './docxActivityReport';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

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
  opts: {
    bold?: boolean;
    sizePt?: number;
    align?: 'left' | 'center' | 'right' | 'both';
    spaceAfter?: number;
    spaceBefore?: number;
    color?: string;
    pageBreakBefore?: boolean;
  } = {},
): string {
  const sizeHalfPt = (opts.sizePt ?? 12) * 2;
  const alignXml = opts.align ? `<w:jc w:val="${opts.align}"/>` : '<w:jc w:val="both"/>';
  const spacingXml = `<w:spacing w:before="${opts.spaceBefore ?? 0}" w:after="${opts.spaceAfter ?? 120}" w:line="360" w:lineRule="auto"/>`;
  const pbXml = opts.pageBreakBefore ? '<w:pageBreakBefore/>' : '';
  const boldXml = opts.bold ? '<w:b/>' : '';
  const colorXml = opts.color ? `<w:color w:val="${opts.color}"/>` : '';

  return `<w:p>
    <w:pPr>${pbXml}${spacingXml}${alignXml}</w:pPr>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>
        ${boldXml}
        ${colorXml}
        <w:sz w:val="${sizeHalfPt}"/>
        <w:szCs w:val="${sizeHalfPt}"/>
      </w:rPr>
      <w:t xml:space="preserve">${escapeXml(text)}</w:t>
    </w:r>
  </w:p>`;
}

function pageBreak(): string {
  return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
}

function imageBoxCellXml(rId: string, caption: string): string {
  // 5.5 inches width x 3.4 inches height in EMUs (1 inch = 914400 EMU)
  const cx = 5029200;
  const cy = 3108960;
  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="8640" w:type="dxa"/>
      <w:jc w:val="center"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="475569"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="475569"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="475569"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="475569"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tr>
      <w:tc>
        <w:tcPr><w:tcW w:w="8640" w:type="dxa"/></w:tcPr>
        <w:p>
          <w:pPr><w:spacing w:before="80" w:after="40"/><w:jc w:val="center"/></w:pPr>
          <w:r>
            <w:drawing>
              <wp:inline distT="0" distB="0" distL="0" distR="0"
                xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
                <wp:extent cx="${cx}" cy="${cy}"/>
                <wp:docPr id="1" name="${escapeXml(caption)}"/>
                <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                    <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                      <pic:nvPicPr>
                        <pic:cNvPr id="0" name="${escapeXml(caption)}"/>
                        <pic:cNvPicPr/>
                      </pic:nvPicPr>
                      <pic:blipFill>
                        <a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
                        <a:stretch><a:fillRect/></a:stretch>
                      </pic:blipFill>
                      <pic:spPr>
                        <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
                        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                      </pic:spPr>
                    </pic:pic>
                  </a:graphicData>
                </a:graphic>
              </wp:inline>
            </w:drawing>
          </w:r>
        </w:p>
      </w:tc>
    </w:tr>
  </w:tbl>`;
}

/**
 * Proportionally center-crops and resizes a photo File to 1200x740 PNG bytes
 * to fit cleanly inside the standard 5.5" x 3.4" bordered activity image box.
 */
async function processPhotoToStandardPng(file: File): Promise<Uint8Array> {
  const targetWidth = 1200;
  const targetHeight = 740;
  const targetRatio = targetWidth / targetHeight;

  const bitmap = await createImageBitmap(file);
  try {
    const srcRatio = bitmap.width / bitmap.height;
    let sx = 0;
    let sy = 0;
    let sWidth = bitmap.width;
    let sHeight = bitmap.height;

    if (srcRatio > targetRatio) {
      sWidth = Math.round(bitmap.height * targetRatio);
      sx = Math.round((bitmap.width - sWidth) / 2);
    } else if (srcRatio < targetRatio) {
      sHeight = Math.round(bitmap.width / targetRatio);
      sy = Math.round((bitmap.height - sHeight) / 2);
    }

    const canvas = document.createElement('canvas');
    canvas.width = targetWidth;
    canvas.height = targetHeight;
    const ctx = canvas.getContext('2d');
    if (!ctx) {
      throw new Error('Could not initialize canvas for photograph processing.');
    }
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, targetWidth, targetHeight);
    ctx.drawImage(bitmap, sx, sy, sWidth, sHeight, 0, 0, targetWidth, targetHeight);

    const blob = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob(resolve, 'image/png', 0.92),
    );
    if (!blob) {
      throw new Error('Failed to encode photograph as PNG.');
    }
    return new Uint8Array(await blob.arrayBuffer());
  } finally {
    bitmap.close();
  }
}

function buildIndexTable(): string {
  const rows: Array<[string, string]> = [
    ['Chapters', 'Page No.'],
    ['1. INTRODUCTION', '01'],
    ['2. ACTIVITY', '03'],
    ['      2.1 CONTRIBUTION TO SWACHH BHARAT MISSION', '03'],
    ['      2.2 PROMOTION TO APPROPRIATE TECHNOLOGY', '06'],
    ['      2.3 HELPING LOCAL SCHOOLS ACHIEVE BETTER RESULTS', '09'],
    ['      2.4 FACILITATING 100% DIGITIZED MONEY TRANSACTIONS', '11'],
    ['      2.5 FOOD PRESERVATION / PACKAGING', '13'],
    ['3. OVERALL LEARNINGS', '17'],
    ['4. CONCLUSION', '24'],
    ['5. REFERENCES', '25'],
  ];

  const rowsXml = rows
    .map(
      ([col1, col2], idx) => `<w:tr>
      <w:tc><w:tcPr><w:tcW w:w="7000" w:type="dxa"/></w:tcPr>${p(col1, { bold: idx === 0, align: 'left', spaceAfter: 60 })}</w:tc>
      <w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr>${p(col2, { bold: idx === 0, align: 'center', spaceAfter: 60 })}</w:tc>
    </w:tr>`,
    )
    .join('');

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="8800" w:type="dxa"/>
      <w:jc w:val="center"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>
        <w:left w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>
        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>
        <w:right w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
      </w:tblBorders>
    </w:tblPr>
    ${rowsXml}
  </w:tbl>`;
}

/**
 * Generates the complete BKIT AICTE Activity Points Programme .docx report
 * using the attached standard reference document structure, populated with
 * Student Name, USN (pages 1-4), and all 10 activity photographs.
 */
export async function generateStandardAicteReportDocx(params: {
  studentName: string;
  usn: string;
  photos: ActivityPhotoInputs;
}): Promise<{ docxBytes: Uint8Array; outputFileName: string }> {
  const name = params.studentName.trim();
  const usn = params.usn.trim().toUpperCase();

  const zip = new JSZip();

  // Process all 10 photos into word/media/photo_<i>.png
  const relEntries: string[] = [];
  const photoRIds: Record<string, [string, string]> = {};
  let imgCounter = 1;

  for (const act of REPORT_ACTIVITIES) {
    const pair = params.photos[act.id];
    const rId1 = `rIdImg${imgCounter}`;
    const media1 = `media/photo_${imgCounter}.png`;
    imgCounter += 1;

    const rId2 = `rIdImg${imgCounter}`;
    const media2 = `media/photo_${imgCounter}.png`;
    imgCounter += 1;

    photoRIds[act.id] = [rId1, rId2];

    if (pair?.[0]) {
      zip.file(`word/${media1}`, await processPhotoToStandardPng(pair[0]));
      relEntries.push(
        `<Relationship Id="${rId1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${media1}"/>`,
      );
    }
    if (pair?.[1]) {
      zip.file(`word/${media2}`, await processPhotoToStandardPng(pair[1]));
      relEntries.push(
        `<Relationship Id="${rId2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${media2}"/>`,
      );
    }
  }

  const bodyParts: string[] = [
    // PAGE 1: COVER PAGE
    p('VISVESVARAYA TECHNOLOGICAL UNIVERSITY', { bold: true, sizePt: 16, align: 'center', spaceAfter: 80 }),
    p('“Jnana Sangama”, Belagavi', { sizePt: 12, align: 'center', spaceAfter: 120 }),
    p('2026-2027', { bold: true, sizePt: 12, align: 'center', spaceAfter: 160 }),
    p('A Report on', { sizePt: 13, align: 'center', spaceAfter: 80 }),
    p('“AICTE Activity Points Programme”', { bold: true, sizePt: 16, align: 'center', spaceAfter: 160 }),
    p('Submitted in partial fulfillment of the requirements for the award of degree', { sizePt: 12, align: 'center', spaceAfter: 80 }),
    p('BACHELOR OF ENGINEERING', { bold: true, sizePt: 14, align: 'center', spaceAfter: 40 }),
    p('IN', { bold: true, sizePt: 12, align: 'center', spaceAfter: 40 }),
    p('CSE (DATA SCIENCE)', { bold: true, sizePt: 14, align: 'center', spaceAfter: 160 }),
    p('Submitted By', { bold: true, sizePt: 12, align: 'center', spaceAfter: 60 }),
    p(`${name} (${usn})`, { bold: true, sizePt: 14, align: 'center', spaceAfter: 200 }),
    p('Prof. Jagadish Sajjanshetty — Dept. AICTE Activity Faculty Incharge', { sizePt: 11, align: 'center', spaceAfter: 60 }),
    p('Prof. Umakant M. — AICTE Co-ordinator of the College', { sizePt: 11, align: 'center', spaceAfter: 200 }),
    p('BHEEMANNA KHANDRE INSTITUTE OF TECHNOLOGY', { bold: true, sizePt: 13, align: 'center', spaceAfter: 40 }),
    p('Department of Computer Science and Engineering (DS)', { bold: true, sizePt: 12, align: 'center', spaceAfter: 40 }),
    p('Bhalki - 585328', { sizePt: 12, align: 'center' }),
    pageBreak(),

    // PAGE 2: CERTIFICATE
    p("S.V.E. Society's", { sizePt: 12, align: 'center', spaceAfter: 40 }),
    p('Bheemanna Khandre Institute of Technology, Bhalki-585328', { bold: true, sizePt: 13, align: 'center', spaceAfter: 40 }),
    p('Department of Computer Science and Engineering (DS)', { bold: true, sizePt: 12, align: 'center', spaceAfter: 180 }),
    p('CERTIFICATE', { bold: true, sizePt: 16, align: 'center', spaceAfter: 180 }),
    p(
      `This is to certify that the AICTE Activity Points Programme has been successfully carried out by ${name} (${usn}), bonafide student of BKIT, Bhalki in partial fulfillment of the requirements for the award of degree of Bachelor of Engineering in Computer Science (DS) and Engineering of Visvesvaraya Technological University, Belagavi, during the academic year 2026-2027. It is certified that all corrections/suggestions indicated for Internal Assessment have been incorporated in report deposited in departmental library. The AICTE Activity Point Programme report has been approved as it satisfies the academic requirements in respect of AICTE Activity Points Programme prescribed for the Bachelor of Engineering Degree.`,
      { sizePt: 12, align: 'both', spaceAfter: 360 },
    ),
    p('_________          _________          _________          _________', { align: 'center', spaceAfter: 40 }),
    p('Prof. Jagadish S.     Prof. Umakant M.     Dr. Mallikarjun M.     Dr. M. A. Devani', { bold: true, sizePt: 10, align: 'center', spaceAfter: 40 }),
    p('Faculty Incharge      AICTE Coordinator       HOD, Dept of CSE(DS)       Principal', { sizePt: 10, align: 'center' }),
    pageBreak(),

    // PAGE 3: DECLARATION
    p("S.V.E. Society's", { sizePt: 12, align: 'center', spaceAfter: 40 }),
    p('Bheemanna Khandre Institute of Technology, Bhalki-585328', { bold: true, sizePt: 13, align: 'center', spaceAfter: 40 }),
    p('Department of Computer Science and Engineering (DS)', { bold: true, sizePt: 12, align: 'center', spaceAfter: 180 }),
    p('DECLARATION', { bold: true, sizePt: 16, align: 'center', spaceAfter: 180 }),
    p(
      `I, ${name} (${usn}) student of 7th semester Bachelor of Engineering in the Department of Computer Science and Engineering (DS), Bheemanna Khandre Institute of Technology, Bhalki declare that the AICTE Activity Points Programme work has been carried out by me and under the supervision and guidance of Department Staff Coordinators submitted by me as a partial fulfillment for the award of degree in Bachelor of Engineering in Computer Science and Engineering (DS) of Visvesvaraya Technological University, Belagavi during the academic year 2026-2027.`,
      { sizePt: 12, align: 'both', spaceAfter: 140 },
    ),
    p('I hereby declare that the AICTE activity point work has been carried out at following partner organizations:', { sizePt: 12, spaceAfter: 100 }),
    p('1. Contribution to Swachh Bharat Mission', { sizePt: 12, spaceAfter: 40 }),
    p('2. Promotion to Appropriate Technology', { sizePt: 12, spaceAfter: 40 }),
    p('3. Helping Local Schools Achieve Better Results', { sizePt: 12, spaceAfter: 40 }),
    p('4. Facilitating 100% Digitized Money Transactions', { sizePt: 12, spaceAfter: 40 }),
    p('5. Food Preservation', { sizePt: 12, spaceAfter: 240 }),
    p(`${name} (${usn})`, { bold: true, sizePt: 12, align: 'right' }),
    pageBreak(),

    // PAGE 4: ACKNOWLEDGMENTS
    p('ACKNOWLEDGMENTS', { bold: true, sizePt: 16, align: 'center', spaceAfter: 180 }),
    p('I would like to express my gratitude to the following people whose constant support helped immensely in the successful completion of my activity points.', { sizePt: 12 }),
    p('My sincere thanks to my Dept. AICTE Activity Faculty Incharge guide Prof. Jagadish Sajjanshetty and AICTE activity points Coordinator of the college Prof. Umakant M. for their guidance in the preparation of the activity points.', { sizePt: 12 }),
    p('I wish to express my sincere thanks to Dr. Mallikarjun Mugli (H.O.D Dept of CSE(DS)) and whole of the Computer Science & Engg (DS) Department for the constant encouragement during the completion of the activity points.', { sizePt: 12 }),
    p('I would like to thank the Principal Dr. M. A. Devani, BKIT Bhalki, for providing such a congenial working environment. Finally I thank all my friends for their help in making our activity points a grand success.', { sizePt: 12, spaceAfter: 240 }),
    p('Cordially', { sizePt: 12, align: 'right', spaceAfter: 40 }),
    p(`${name} (${usn})`, { bold: true, sizePt: 12, align: 'right' }),
    pageBreak(),

    // ABSTRACT & INDEX
    p('ABSTRACT', { bold: true, sizePt: 15, align: 'center', spaceAfter: 140 }),
    p('I am dedicated to fostering community development through a range of impactful initiatives aimed at promoting sustainability, education, and economic empowerment across Swachh Bharat Mission, Appropriate Technology, Helping Local Schools, 100% Digitized Money Transactions, and Food Preservation.', { sizePt: 12, spaceAfter: 200 }),
    p('INDEX', { bold: true, sizePt: 15, align: 'center', spaceAfter: 120 }),
    buildIndexTable(),
    pageBreak(),

    // CHAPTER 1: INTRODUCTION
    p('CHAPTER 1', { bold: true, sizePt: 15, align: 'center', spaceAfter: 60 }),
    p('INTRODUCTION', { bold: true, sizePt: 14, align: 'center', spaceAfter: 140 }),
    p('I am dedicated to driving positive change within the community by taking a proactive role in initiatives aimed at fostering sustainable development, promoting education, and ensuring economic progress.', { sizePt: 12 }),
    p('1. Contribution to Swachh Bharat Mission: Organizing local cleanliness drives, promoting waste segregation, and raising awareness about hygiene and sanitation.', { sizePt: 12 }),
    p('2. Promotion to Appropriate Technology: Introducing affordable, energy-efficient, and locally maintainable technological solutions.', { sizePt: 12 }),
    p('3. Helping Local Schools Achieve Better Results: Supporting local schools through mentoring programs, workshops, and career guidance.', { sizePt: 12 }),
    p('4. Facilitating 100% Digitized Money Transactions: Promoting UPI, QR codes, mobile wallets, and financial literacy for a cashless economy.', { sizePt: 12 }),
    p('5. Food Preservation: Treating and handling food to prevent spoilage, extend shelf life, and maintain nutritional value.', { sizePt: 12 }),
    pageBreak(),

    // CHAPTER 2: ACTIVITIES WITH 2 PHOTOS EACH
    p('CHAPTER 2', { bold: true, sizePt: 15, align: 'center', spaceAfter: 80 }),
    p('ACTIVITY HEAD 1: CONTRIBUTION TO SWACHH BHARAT MISSION', { bold: true, sizePt: 13, align: 'left', spaceAfter: 100 }),
    p('2.1 OVERVIEW', { bold: true, sizePt: 12, align: 'left', spaceAfter: 80 }),
    imageBoxCellXml(photoRIds['swachh-bharat'][0], 'Swachh Bharat Photo 1'),
    p('I play an active role in contributing to the Swachh Bharat Mission by organizing local cleanliness drives, promoting waste segregation at source, and conducting community sanitation awareness campaigns.', { sizePt: 12, spaceBefore: 120 }),
    p('2.2 DRY AND WET WASTE SEGREGATION', { bold: true, sizePt: 12, align: 'left', spaceAfter: 80 }),
    imageBoxCellXml(photoRIds['swachh-bharat'][1], 'Swachh Bharat Photo 2'),
    pageBreak(),

    p('ACTIVITY HEAD 2: PROMOTION TO APPROPRIATE TECHNOLOGY', { bold: true, sizePt: 13, align: 'left', spaceAfter: 100 }),
    imageBoxCellXml(photoRIds['appropriate-tech'][0], 'Appropriate Technology Photo 1'),
    p('', { spaceAfter: 80 }),
    imageBoxCellXml(photoRIds['appropriate-tech'][1], 'Appropriate Technology Photo 2'),
    p('2.1 OVERVIEW: Appropriate technology emphasizes small-scale, decentralized, energy-efficient, and locally maintainable innovations such as solar dryers, rainwater harvesting, and low-cost rural engineering solutions.', { sizePt: 12, spaceBefore: 120 }),
    pageBreak(),

    p('ACTIVITY HEAD 3: HELPING LOCAL SCHOOLS ACHIEVE BETTER RESULTS', { bold: true, sizePt: 13, align: 'left', spaceAfter: 100 }),
    p('2.1 OVERVIEW', { bold: true, sizePt: 12, align: 'left', spaceAfter: 80 }),
    imageBoxCellXml(photoRIds['helping-students'][0], 'Helping Local Schools Photo 1'),
    p('', { spaceAfter: 80 }),
    imageBoxCellXml(photoRIds['helping-students'][1], 'Helping Local Schools Photo 2'),
    p('Collaborated with local schools through mentoring sessions, study-skill workshops, and career counseling to increase enrollment in higher, technical, and vocational education.', { sizePt: 12, spaceBefore: 120 }),
    pageBreak(),

    p('ACTIVITY HEAD 4: FACILITATING 100% DIGITIZED MONEY TRANSACTIONS', { bold: true, sizePt: 13, align: 'left', spaceAfter: 100 }),
    p('2.1 OVERVIEW', { bold: true, sizePt: 12, align: 'left', spaceAfter: 80 }),
    imageBoxCellXml(photoRIds['digital-transaction'][0], 'Digital Transaction Photo 1'),
    p('', { spaceAfter: 80 }),
    imageBoxCellXml(photoRIds['digital-transaction'][1], 'Digital Transaction Photo 2'),
    p('Conducted awareness campaigns and hands-on demonstrations on UPI, mobile wallets, QR codes, POS integration, and digital payment cybersecurity.', { sizePt: 12, spaceBefore: 120 }),
    pageBreak(),

    p('ACTIVITY HEAD 5: FOOD PRESERVATION / PACKAGING', { bold: true, sizePt: 13, align: 'left', spaceAfter: 100 }),
    p('5.1 OVERVIEW', { bold: true, sizePt: 12, align: 'left', spaceAfter: 80 }),
    imageBoxCellXml(photoRIds['food-preservation'][0], 'Food Preservation Photo 1'),
    p('', { spaceAfter: 80 }),
    imageBoxCellXml(photoRIds['food-preservation'][1], 'Food Preservation Photo 2'),
    p('Explored traditional and modern food preservation and packaging techniques that extend shelf life, reduce food waste, and maintain nutritional quality.', { sizePt: 12, spaceBefore: 120 }),
    pageBreak(),

    // CHAPTER 3: OVERALL LEARNINGS
    p('CHAPTER 3', { bold: true, sizePt: 15, align: 'center', spaceAfter: 60 }),
    p('OVERALL LEARNINGS', { bold: true, sizePt: 14, align: 'center', spaceAfter: 120 }),
    p('3.1 INNOVATIVE APPROACHES TAKEN: Smart waste segregation awareness, low-cost solar/water prototypes, digital career guidance, UPI/QR adoption, and smart/biodegradable food packaging.', { sizePt: 12 }),
    p('3.2 RESEARCH DONE: Studied municipal waste models, open-source rural engineering, vocational education frameworks, digital financial inclusion, and food safety practices.', { sizePt: 12 }),
    p('3.3 KNOWLEDGE AND UNDERSTANDING GAINED: Deepened understanding of community participation, sustainability, financial literacy, and engineering impact.', { sizePt: 12 }),
    p('3.4 PROFESSIONAL VALUES & BEST PRACTICES: Integrity, collaboration, affordability, equity, and cybersecurity.', { sizePt: 12 }),
    p('3.5 AREAS FOR FURTHER DEVELOPMENT & 3.6 CHALLENGES AND SOLUTIONS: Scaling rural infrastructure, technical training, and eco-friendly packaging.', { sizePt: 12 }),
    pageBreak(),

    // CHAPTER 4 & 5: CONCLUSION & REFERENCES
    p('CHAPTER 4: CONCLUSION', { bold: true, sizePt: 15, align: 'center', spaceAfter: 120 }),
    p('The AICTE Activity Points Programme initiatives reflect a commitment to sustainable development, education, financial inclusion, and community empowerment.', { sizePt: 12, spaceAfter: 200 }),
    p('CHAPTER 5: REFERENCES', { bold: true, sizePt: 15, align: 'center', spaceAfter: 120 }),
    p('1. Ministry of Jal Shakti, Government of India (2019). Swachh Bharat Mission.', { sizePt: 12 }),
    p('2. Schumacher, E. F. (1973). Small Is Beautiful: A Study of Economics As If People Mattered.', { sizePt: 12 }),
    p('3. Ministry of Education, Government of India (2020). National Education Policy 2020.', { sizePt: 12 }),
    p('4. Reserve Bank of India (2021). Digital Payments in India: Challenges and Opportunities.', { sizePt: 12 }),
    p('5. Fellows, P. J. (2017). Food Processing Technology: Principles and Practice.', { sizePt: 12 }),
  ];

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
  <w:document
    xmlns:w="${W_NS}"
    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
    xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
    <w:body>
      ${bodyParts.join('\n')}
      <w:sectPr>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
      </w:sectPr>
    </w:body>
  </w:document>`;

  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
  <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    ${relEntries.join('\n')}
  </Relationships>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
  <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  </Relationships>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
  <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Default Extension="png" ContentType="image/png"/>
    <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  </Types>`;

  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('word/document.xml', documentXml);
  zip.file('word/_rels/document.xml.rels', relsXml);

  const docxBytes = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  const safeUsn = usn.replace(/[^a-zA-Z0-9_-]+/g, '_') || 'Report';
  return {
    docxBytes,
    outputFileName: `AICTE_Activity_Report_${safeUsn}.docx`,
  };
}

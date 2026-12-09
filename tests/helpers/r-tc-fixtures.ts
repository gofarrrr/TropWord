/**
 * Deterministic synthetic .docx fixture generator for Round R-TC (TC-01..TC-13 from docs/review/wywiad-wordcraft.md).
 *
 * Rules:
 * - 100% synthetic Polish legal text.
 * - Human/party names restricted strictly to: "Jan Kowalski", "Anna Nowak", "Prawnik"
 *   (plus LexDocx's built-in "Asystent" only where the test case explicitly tests Assistant artifacts).
 * - Fixed ZIP timestamps and compression level so every call produces byte-identical .docx buffers.
 * - Valid OOXML packages (0 checkPackage findings on every non-adversarial base fixture).
 */
import zlib from 'node:zlib';
import JSZip from 'jszip';

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const FIXED_DATE = new Date(Date.UTC(2026, 0, 1, 0, 0, 0));
const ISO_DATE = '2026-01-02T10:00:00Z';

const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  w16cid: 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
  w16cex: 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
} as const;

const W_ROOT_ATTRS =
  `xmlns:w="${NS.w}" xmlns:r="${NS.r}" xmlns:mc="${NS.mc}" ` +
  `xmlns:w14="${NS.w14}" xmlns:w15="${NS.w15}" ` +
  `xmlns:w16cid="${NS.w16cid}" xmlns:w16cex="${NS.w16cex}" ` +
  `xmlns:wp="${NS.wp}" xmlns:a="${NS.a}" xmlns:pic="${NS.pic}" ` +
  `mc:Ignorable="w14 w15 w16cid w16cex"`;

const CT_BASE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

interface KnownPartMeta {
  pattern: RegExp;
  contentType: string;
  relationship: string;
}

const KNOWN_PARTS: readonly KnownPartMeta[] = [
  { pattern: /^word\/styles\.xml$/, contentType: `${CT_BASE}.styles+xml`, relationship: `${REL_BASE}/styles` },
  { pattern: /^word\/numbering\.xml$/, contentType: `${CT_BASE}.numbering+xml`, relationship: `${REL_BASE}/numbering` },
  { pattern: /^word\/settings\.xml$/, contentType: `${CT_BASE}.settings+xml`, relationship: `${REL_BASE}/settings` },
  { pattern: /^word\/fontTable\.xml$/, contentType: `${CT_BASE}.fontTable+xml`, relationship: `${REL_BASE}/fontTable` },
  { pattern: /^word\/comments\.xml$/, contentType: `${CT_BASE}.comments+xml`, relationship: `${REL_BASE}/comments` },
  {
    pattern: /^word\/commentsExtended\.xml$/,
    contentType: `${CT_BASE}.commentsExtended+xml`,
    relationship: 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
  },
  {
    pattern: /^word\/commentsIds\.xml$/,
    contentType: `${CT_BASE}.commentsIds+xml`,
    relationship: 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
  },
  {
    pattern: /^word\/commentsExtensible\.xml$/,
    contentType: `${CT_BASE}.commentsExtensible+xml`,
    relationship: 'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible',
  },
  { pattern: /^word\/footnotes\.xml$/, contentType: `${CT_BASE}.footnotes+xml`, relationship: `${REL_BASE}/footnotes` },
  { pattern: /^word\/endnotes\.xml$/, contentType: `${CT_BASE}.endnotes+xml`, relationship: `${REL_BASE}/endnotes` },
  { pattern: /^word\/header[^/]*\.xml$/, contentType: `${CT_BASE}.header+xml`, relationship: `${REL_BASE}/header` },
  { pattern: /^word\/footer[^/]*\.xml$/, contentType: `${CT_BASE}.footer+xml`, relationship: `${REL_BASE}/footer` },
];

export interface DocxPackageSpec {
  parts: Record<string, string | Uint8Array>;
  /** Extra relationships to emit in word/_rels/document.xml.rels (e.g. specific rId for header or image). */
  extraDocRels?: Array<{ id: string; type: string; target: string }>;
  /** Extra Default content-type extensions (e.g. png -> image/png). */
  extraDefaultTypes?: Array<{ extension: string; contentType: string }>;
}

const docWrap = (body: string): string =>
  `${XML_DECL}<w:document ${W_ROOT_ATTRS}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`;

const docWrapWithSectPr = (body: string, sectPrInner: string): string =>
  `${XML_DECL}<w:document ${W_ROOT_ATTRS}><w:body>${body}<w:sectPr>${sectPrInner}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`;

const p = (text: string, paraId?: string): string =>
  `<w:p${paraId ? ` w14:paraId="${paraId}"` : ''}><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const MINIMAL_STYLES = `${XML_DECL}<w:styles ${W_ROOT_ATTRS}>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr>
  </w:style>
</w:styles>`;

/** Build a deterministic .docx Buffer from parts + standard OOXML skeleton. */
export async function buildDeterministicDocx(spec: DocxPackageSpec): Promise<Buffer> {
  const zip = new JSZip();
  const entries = Object.entries(spec.parts).sort(([a], [b]) => a.localeCompare(b));
  for (const [name, content] of entries) {
    zip.file(name, content, { date: FIXED_DATE, createFolders: false });
  }
  if (!zip.file('word/styles.xml')) {
    zip.file('word/styles.xml', MINIMAL_STYLES, { date: FIXED_DATE, createFolders: false });
  }

  const allPartNames = Object.keys(zip.files)
    .filter((name) => !zip.files[name]!.dir)
    .sort((a, b) => a.localeCompare(b));

  const extraRelTargets = new Set((spec.extraDocRels ?? []).map((rel) => rel.target));
  const autoKnown = allPartNames.flatMap((name) => {
    const meta = KNOWN_PARTS.find((item) => item.pattern.test(name));
    return meta ? [{ name, meta }] : [];
  });

  if (!zip.file('[Content_Types].xml')) {
    const defaults = [
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`,
      `<Default Extension="xml" ContentType="application/xml"/>`,
      ...(spec.extraDefaultTypes ?? []).map(
        ({ extension, contentType }) => `<Default Extension="${extension}" ContentType="${contentType}"/>`,
      ),
    ].join('');
    const overrides = [
      `<Override PartName="/word/document.xml" ContentType="${CT_BASE}.document.main+xml"/>`,
      ...autoKnown.map(({ name, meta }) => `<Override PartName="/${name}" ContentType="${meta.contentType}"/>`),
    ].join('');
    zip.file(
      '[Content_Types].xml',
      `${XML_DECL}<Types xmlns="${NS.ct}">${defaults}${overrides}</Types>`,
      { date: FIXED_DATE, createFolders: false },
    );
  }

  if (!zip.file('_rels/.rels')) {
    zip.file(
      '_rels/.rels',
      `${XML_DECL}<Relationships xmlns="${NS.rel}">` +
        `<Relationship Id="rId1" Type="${REL_BASE}/officeDocument" Target="word/document.xml"/>` +
        `</Relationships>`,
      { date: FIXED_DATE, createFolders: false },
    );
  }

  if (!zip.file('word/_rels/document.xml.rels')) {
    const rels: string[] = [];
    for (const rel of spec.extraDocRels ?? []) {
      rels.push(`<Relationship Id="${rel.id}" Type="${rel.type}" Target="${rel.target}"/>`);
    }
    let idx = 1;
    for (const { name, meta } of autoKnown) {
      const target = name.slice('word/'.length);
      if (extraRelTargets.has(target)) continue;
      rels.push(`<Relationship Id="rIdAuto${idx++}" Type="${meta.relationship}" Target="${target}"/>`);
    }
    if (rels.length > 0) {
      zip.file(
        'word/_rels/document.xml.rels',
        `${XML_DECL}<Relationships xmlns="${NS.rel}">${rels.join('')}</Relationships>`,
        { date: FIXED_DATE, createFolders: false },
      );
    }
  }

  for (const entry of Object.values(zip.files)) {
    entry.date = FIXED_DATE;
  }
  return zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

/** Deterministic CRC32 for building minimal valid 1x1 RGB PNG images. */
function crc32(buf: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    crc ^= buf[i]!;
    for (let bit = 0; bit < 8; bit++) {
      crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    }
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function pngChunk(type: string, data: Uint8Array): Buffer {
  const typeBytes = Buffer.from(type, 'ascii');
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const body = Buffer.concat([typeBytes, data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(body), 0);
  return Buffer.concat([len, body, crc]);
}

/** Generates a valid minimal 1x1 24-bit RGB PNG with deterministic bytes for the given RGB color. */
export function makeMinimalPng(r: number, g: number, b: number): Buffer {
  const sig = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(1, 0); // width = 1
  ihdr.writeUInt32BE(1, 4); // height = 1
  ihdr[8] = 8; // bit depth = 8
  ihdr[9] = 2; // color type = RGB
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;
  const rawScanline = Buffer.from([0, r & 0xff, g & 0xff, b & 0xff]);
  const idat = zlib.deflateSync(rawScanline, { level: 6 });
  return Buffer.concat([sig, pngChunk('IHDR', ihdr), pngChunk('IDAT', idat), pngChunk('IEND', Buffer.alloc(0))]);
}

// ============================================================================
// TC-01: Expanded tags in word/settings.xml (WordCraft #6125)
// ============================================================================
export async function buildTc01Fixtures(): Promise<{ a: Buffer; b: Buffer }> {
  const settingsXml =
    `${XML_DECL}<w:settings ${W_ROOT_ATTRS}>` +
    `<w:trackRevisions></w:trackRevisions>` +
    `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"></w:compatSetting></w:compat>` +
    `</w:settings>`;

  const a = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Umowa o świadczenie usług zawarta pomiędzy Jan Kowalski a Anna Nowak.', '00001001') +
          p('Termin płatności wynagrodzenia wynosi 14 dni od dnia doręczenia faktury.', '00001002'),
      ),
      'word/settings.xml': settingsXml,
    },
  });
  const b = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Umowa o świadczenie usług zawarta pomiędzy Jan Kowalski a Anna Nowak.', '00001001') +
          p('Termin płatności wynagrodzenia wynosi 30 dni od dnia doręczenia faktury.', '00001002'),
      ),
      'word/settings.xml': settingsXml,
    },
  });
  return { a, b };
}

// ============================================================================
// TC-02: Comment in table cell + reply thread in commentsExtended.xml (#6273, #6274)
// ============================================================================
export async function buildTc02Fixtures(): Promise<{ a: Buffer; b: Buffer }> {
  const tableA =
    `<w:tbl><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>` +
    `<w:tr><w:tc>${p('Strona umowy', '00002001')}</w:tc><w:tc>${p('Zobowiązanie', '00002002')}</w:tc></w:tr>` +
    `<w:tr><w:tc>${p('Jan Kowalski', '00002003')}</w:tc><w:tc>${p('Dostawa dokumentacji w terminie.', '00002004')}</w:tc></w:tr>` +
    `</w:tbl>`;

  const tableB =
    `<w:tbl><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>` +
    `<w:tr><w:tc>${p('Strona umowy', '00002001')}</w:tc><w:tc>${p('Zobowiązanie', '00002002')}</w:tc></w:tr>` +
    `<w:tr><w:tc>${p('Jan Kowalski', '00002003')}</w:tc>` +
    `<w:tc><w:p w14:paraId="00002004">` +
    `<w:r><w:t xml:space="preserve">Dostawa </w:t></w:r>` +
    `<w:commentRangeStart w:id="1"/>` +
    `<w:r><w:t>dokumentacji</w:t></w:r>` +
    `<w:commentRangeEnd w:id="1"/>` +
    `<w:r><w:commentReference w:id="1"/></w:r>` +
    `<w:r><w:commentReference w:id="2"/></w:r>` +
    `<w:r><w:t xml:space="preserve"> w terminie.</w:t></w:r>` +
    `</w:p></w:tc></w:tr>` +
    `</w:tbl>`;

  const commentsXml =
    `${XML_DECL}<w:comments ${W_ROOT_ATTRS}>` +
    `<w:comment w:id="1" w:author="Jan Kowalski" w:initials="JK" w:date="${ISO_DATE}">` +
    `<w:p w14:paraId="00002101"><w:r><w:t>Proszę doprecyzować zakres dokumentacji.</w:t></w:r></w:p>` +
    `</w:comment>` +
    `<w:comment w:id="2" w:author="Anna Nowak" w:initials="AN" w:date="${ISO_DATE}">` +
    `<w:p w14:paraId="00002102"><w:r><w:t>Zakres określa załącznik nr 1.</w:t></w:r></w:p>` +
    `</w:comment>` +
    `</w:comments>`;

  const commentsExtendedXml =
    `${XML_DECL}<w15:commentsEx xmlns:w15="${NS.w15}" xmlns:mc="${NS.mc}" mc:Ignorable="w15">` +
    `<w15:commentEx w15:paraId="00002101" w15:done="0"/>` +
    `<w15:commentEx w15:paraId="00002102" w15:paraIdParent="00002101" w15:done="0"/>` +
    `</w15:commentsEx>`;

  const a = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Termin płatności wynosi 14 dni.', '00002010') + tableA,
      ),
    },
  });
  const b = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Termin płatności wynosi 30 dni.', '00002010') + tableB,
      ),
      'word/comments.xml': commentsXml,
      'word/commentsExtended.xml': commentsExtendedXml,
    },
  });
  return { a, b };
}

// ============================================================================
// TC-03: Content control w:sdt inside table cell (#6291)
// ============================================================================
export async function buildTc03Fixtures(): Promise<{ a: Buffer; b: Buffer; nestedA: Buffer; nestedB: Buffer }> {
  const makeDoc = (term: string, nested: boolean) => {
    const innerP = p(`Zapłata w terminie ${term} na rachunek Anna Nowak.`, '00003002');
    const sdtBlock = nested
      ? `<w:sdt><w:sdtPr><w:id w:val="301"/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="302"/></w:sdtPr><w:sdtContent>${innerP}</w:sdtContent></w:sdt></w:sdtContent></w:sdt>`
      : `<w:sdt><w:sdtPr><w:id w:val="301"/></w:sdtPr><w:sdtContent>${innerP}</w:sdtContent></w:sdt>`;
    const tbl =
      `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="6000"/></w:tblGrid>` +
      `<w:tr><w:tc>${p('Termin zapłaty', '00003001')}</w:tc><w:tc>${sdtBlock}</w:tc></w:tr>` +
      `</w:tbl>`;
    return docWrap(p('Umowa pomiędzy Jan Kowalski i Anna Nowak.', '00003000') + tbl);
  };

  const a = await buildDeterministicDocx({ parts: { 'word/document.xml': makeDoc('14 dni', false) } });
  const b = await buildDeterministicDocx({ parts: { 'word/document.xml': makeDoc('30 dni', false) } });
  const nestedA = await buildDeterministicDocx({ parts: { 'word/document.xml': makeDoc('14 dni', true) } });
  const nestedB = await buildDeterministicDocx({ parts: { 'word/document.xml': makeDoc('30 dni', true) } });
  return { a, b, nestedA, nestedB };
}

// ============================================================================
// TC-04: Collision of numbering.xml, styles.xml and media/image1.png (#5571)
// ============================================================================
export async function buildTc04Fixtures(): Promise<{ a: Buffer; b: Buffer; pngA: Buffer; pngB: Buffer }> {
  const pngA = makeMinimalPng(220, 20, 20); // Red 1x1 PNG
  const pngB = makeMinimalPng(20, 40, 220); // Blue 1x1 PNG

  const drawingRun = (docPrId: number, rId: string, name: string) =>
    `<w:r><w:drawing><wp:inline><wp:extent cx="95250" cy="95250"/>` +
    `<wp:docPr id="${docPrId}" name="${name}"/>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="95250" cy="95250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

  const makeNumbering = (lvlText: string, numFmt: string) =>
    `${XML_DECL}<w:numbering ${W_ROOT_ATTRS}>` +
    `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${numFmt}"/><w:lvlText w:val="${lvlText}"/></w:lvl></w:abstractNum>` +
    `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>` +
    `</w:numbering>`;

  const makeStyles = (align: string, sz: string) =>
    `${XML_DECL}<w:styles ${W_ROOT_ATTRS}>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Klauzula"><w:name w:val="Klauzula"/><w:basedOn w:val="Normal"/>` +
    `<w:pPr><w:jc w:val="${align}"/></w:pPr><w:rPr><w:sz w:val="${sz}"/></w:rPr></w:style>` +
    `</w:styles>`;

  const makeDoc = (clauseText: string, imgName: string) =>
    docWrap(
      `<w:p w14:paraId="00004001"><w:pPr><w:pStyle w:val="Klauzula"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>` +
        `<w:r><w:t>${clauseText}</w:t></w:r></w:p>` +
        `<w:p w14:paraId="00004002"><w:r><w:t xml:space="preserve">Pieczęć strony: </w:t></w:r>${drawingRun(1, 'rIdImg1', imgName)}</w:p>`,
    );

  const imgRel = { id: 'rIdImg1', type: `${REL_BASE}/image`, target: 'media/image1.png' };
  const pngType = { extension: 'png', contentType: 'image/png' };

  const a = await buildDeterministicDocx({
    parts: {
      'word/document.xml': makeDoc('Postanowienie wersji A dla Jan Kowalski.', 'pieczec-a.png'),
      'word/numbering.xml': makeNumbering('%1.', 'decimal'),
      'word/styles.xml': makeStyles('left', '22'),
      'word/media/image1.png': pngA,
    },
    extraDocRels: [imgRel],
    extraDefaultTypes: [pngType],
  });

  const b = await buildDeterministicDocx({
    parts: {
      'word/document.xml': makeDoc('Postanowienie wersji B dla Anna Nowak.', 'pieczec-b.png'),
      'word/numbering.xml': makeNumbering('§ %1', 'decimal'),
      'word/styles.xml': makeStyles('both', '24'),
      'word/media/image1.png': pngB,
    },
    extraDocRels: [imgRel],
    extraDefaultTypes: [pngType],
  });

  return { a, b, pngA, pngB };
}

// ============================================================================
// TC-05: Single cell + added row diff in 5x3 payment schedule table (#5921)
// ============================================================================
export async function buildTc05Fixtures(): Promise<{ a: Buffer; b: Buffer }> {
  const row = (c0: string, c1: string, c2: string, pidBase: number) =>
    `<w:tr>` +
    `<w:tc>${p(c0, (pidBase + 0).toString(16).padStart(8, '0').toUpperCase())}</w:tc>` +
    `<w:tc>${p(c1, (pidBase + 1).toString(16).padStart(8, '0').toUpperCase())}</w:tc>` +
    `<w:tc>${p(c2, (pidBase + 2).toString(16).padStart(8, '0').toUpperCase())}</w:tc>` +
    `</w:tr>`;

  const grid = `<w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="3500"/><w:gridCol w:w="3000"/></w:tblGrid>`;
  const rowsCommon = [
    row('Rata', 'Opis płatności', 'Kwota', 0x00005010),
    row('Rata 1', 'Zaliczka dla Jan Kowalski', '5 000 PLN', 0x00005020),
    row('Rata 2', 'Etap pośredni dla Anna Nowak', '10 000 PLN', 0x00005030),
    row('Rata 3', 'Odbiór częściowy', '8 000 PLN', 0x00005040),
    row('Rata 4', 'Rozliczenie końcowe', '7 000 PLN', 0x00005050),
  ];

  const rowsB = [
    rowsCommon[0]!,
    rowsCommon[1]!,
    row('Rata 2', 'Etap pośredni dla Anna Nowak', '12 500 PLN', 0x00005030),
    rowsCommon[3]!,
    rowsCommon[4]!,
    row('Rata 5', 'Premia za terminowość', '2 500 PLN', 0x00005060),
  ];

  const a = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Harmonogram płatności umowy.', '00005001') +
          `<w:tbl>${grid}${rowsCommon.join('')}</w:tbl>`,
      ),
    },
  });
  const b = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Harmonogram płatności umowy.', '00005001') +
          `<w:tbl>${grid}${rowsB.join('')}</w:tbl>`,
      ),
    },
  });
  return { a, b };
}

// ============================================================================
// TC-06: Comment reply anchors in word/document.xml (#3952)
// ============================================================================
export async function buildTc06Fixture(): Promise<Buffer> {
  return buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Umowa zlecenia między Jan Kowalski a Anna Nowak.', '00006001') +
          p('Zleceniobiorca zobowiązuje się do zachowania poufności przez okres 24 miesięcy.', '00006002') +
          p('W razie naruszenia poufności przysługuje kara umowna w kwocie 5 000 PLN.', '00006003'),
      ),
    },
  });
}

// ============================================================================
// TC-07: Nested revision w:ins + w:del UI & resolve consistency (#10076)
// ============================================================================
export async function buildTc07Fixtures(): Promise<{
  twoAuthors: Buffer;
  sameAuthorAssistant: Buffer;
  sameAuthorLawyer: Buffer;
  pureInsWrappingDel: Buffer;
}> {
  const twoAuthors = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Umowa stron Jan Kowalski i Anna Nowak.', '00007001') +
          `<w:p w14:paraId="00007002">` +
          `<w:r><w:t xml:space="preserve">Strona zapłaci </w:t></w:r>` +
          `<w:ins w:id="10" w:author="Jan Kowalski" w:date="${ISO_DATE}">` +
          `<w:r><w:t xml:space="preserve">dodatkową </w:t></w:r>` +
          `<w:del w:id="11" w:author="Anna Nowak" w:date="${ISO_DATE}"><w:r><w:delText>karę umowną</w:delText></w:r></w:del>` +
          `<w:r><w:t xml:space="preserve"> opłatę</w:t></w:r>` +
          `</w:ins>` +
          `<w:r><w:t>.</w:t></w:r>` +
          `</w:p>`,
      ),
    },
  });

  const sameAuthorAssistant = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Umowa stron Jan Kowalski i Anna Nowak.', '00007101') +
          `<w:p w14:paraId="00007102">` +
          `<w:r><w:t xml:space="preserve">Strona zachowuje </w:t></w:r>` +
          `<w:ins w:id="20" w:author="Asystent" w:date="${ISO_DATE}">` +
          `<w:r><w:t xml:space="preserve">rozszerzony </w:t></w:r>` +
          `<w:del w:id="21" w:author="Asystent" w:date="${ISO_DATE}"><w:r><w:delText>dodatkowy termin</w:delText></w:r></w:del>` +
          `<w:r><w:t xml:space="preserve"> okres próbny</w:t></w:r>` +
          `</w:ins>` +
          `<w:r><w:t>.</w:t></w:r>` +
          `</w:p>`,
      ),
    },
  });

  const sameAuthorLawyer = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Umowa stron Jan Kowalski i Anna Nowak.', '00007201') +
          `<w:p w14:paraId="00007202">` +
          `<w:r><w:t xml:space="preserve">Strona zastrzega </w:t></w:r>` +
          `<w:ins w:id="30" w:author="Prawnik" w:date="${ISO_DATE}">` +
          `<w:r><w:t xml:space="preserve">wyłączne </w:t></w:r>` +
          `<w:del w:id="31" w:author="Prawnik" w:date="${ISO_DATE}"><w:r><w:delText>prawo odstąpienia</w:delText></w:r></w:del>` +
          `<w:r><w:t xml:space="preserve"> uprawnienie</w:t></w:r>` +
          `</w:ins>` +
          `<w:r><w:t>.</w:t></w:r>` +
          `</w:p>`,
      ),
    },
  });

  const pureInsWrappingDel = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Umowa stron Jan Kowalski i Anna Nowak.', '00007301') +
          `<w:p w14:paraId="00007302">` +
          `<w:r><w:t xml:space="preserve">Strona zapłaci </w:t></w:r>` +
          `<w:ins w:id="40" w:author="Jan Kowalski" w:date="${ISO_DATE}">` +
          `<w:del w:id="41" w:author="Anna Nowak" w:date="${ISO_DATE}"><w:r><w:delText>karę umowną</w:delText></w:r></w:del>` +
          `</w:ins>` +
          `<w:r><w:t>.</w:t></w:r>` +
          `</w:p>`,
      ),
    },
  });

  return { twoAuthors, sameAuthorAssistant, sameAuthorLawyer, pureInsWrappingDel };
}

// ============================================================================
// TC-08: Paragraph numbering inherited via styles.xml -> basedOn -> w:numPr (#3459, #6017)
// ============================================================================
export async function buildTc08Fixture(): Promise<Buffer> {
  const numberingXml =
    `${XML_DECL}<w:numbering ${W_ROOT_ATTRS}>` +
    `<w:abstractNum w:abstractNumId="0">` +
    `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="§ %1"/></w:lvl>` +
    `</w:abstractNum>` +
    `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>` +
    `</w:numbering>`;

  const stylesXml =
    `${XML_DECL}<w:styles ${W_ROOT_ATTRS}>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="ParagrafBazowy"><w:name w:val="ParagrafBazowy"/><w:basedOn w:val="Normal"/>` +
    `<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="ParagrafUmowy"><w:name w:val="ParagrafUmowy"/><w:basedOn w:val="ParagrafBazowy"/></w:style>` +
    `</w:styles>`;

  const styledP = (text: string, paraId: string) =>
    `<w:p w14:paraId="${paraId}"><w:pPr><w:pStyle w:val="ParagrafUmowy"/></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

  return buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        styledP('Przedmiotem umowy jest świadczenie usług przez Jan Kowalski.', '00008001') +
          styledP('Wynagrodzenie należne Anna Nowak wynosi 5 000 PLN.', '00008002') +
          styledP('Rozliczenie następuje zgodnie z § 2 oraz z zastrzeżeniem § 9.', '00008003'),
      ),
      'word/styles.xml': stylesXml,
      'word/numbering.xml': numberingXml,
    },
  });
}

// ============================================================================
// TC-09: Table with w:gridBefore, w:vMerge, and nested 2x2 table (#1174, #10118)
// ============================================================================
export async function buildTc09Fixture(): Promise<Buffer> {
  const nestedTbl =
    `<w:tbl><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>` +
    `<w:tr><w:tc>${p('Podpozycja A', '00009101')}</w:tc><w:tc>${p('100 PLN', '00009102')}</w:tc></w:tr>` +
    `<w:tr><w:tc>${p('Podpozycja B', '00009103')}</w:tc><w:tc>${p('200 PLN', '00009104')}</w:tc></w:tr>` +
    `</w:tbl>`;

  const outerTbl =
    `<w:tbl><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="3000"/><w:gridCol w:w="3500"/></w:tblGrid>` +
    `<w:tr>` +
    `<w:tc>${p('Kolumna 1', '00009001')}</w:tc>` +
    `<w:tc>${p('Kolumna 2', '00009002')}</w:tc>` +
    `<w:tc>${p('Kolumna 3', '00009003')}</w:tc>` +
    `</w:tr>` +
    // Row 1: w:gridBefore = 1, then 2 cells
    `<w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="2500" w:type="dxa"/></w:trPr>` +
    `<w:tc>${p('Jan Kowalski', '00009004')}</w:tc>` +
    `<w:tc>${p('Termin zapłaty wynosi 14 dni.', '00009005')}</w:tc>` +
    `</w:tr>` +
    // Row 2: vMerge restart + nested 2x2 table
    `<w:tr>` +
    `<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>${p('Blok scalony', '00009006')}</w:tc>` +
    `<w:tc>${p('Anna Nowak', '00009007')}</w:tc>` +
    `<w:tc>${p('Szczegóły:', '00009008')}${nestedTbl}</w:tc>` +
    `</w:tr>` +
    // Row 3: vMerge continuation
    `<w:tr>` +
    `<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p w14:paraId="00009009"/></w:tc>` +
    `<w:tc>${p('Prawnik', '00009010')}</w:tc>` +
    `<w:tc>${p('Zatwierdzono.', '00009011')}</w:tc>` +
    `</w:tr>` +
    `</w:tbl>`;

  return buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(p('Zestawienie warunków umowy.', '00009000') + outerTbl),
    },
  });
}

// ============================================================================
// TC-10: Assistant / internal comment anchored in header1.xml or footnotes.xml (#2289)
// ============================================================================
export async function buildTc10Fixtures(): Promise<{
  assistantInHeaderAndFootnote: Buffer;
  lawyerInHeaderAndFootnote: Buffer;
}> {
  const buildWithAuthor = async (author: string, initials: string, bodyText: string) => {
    const headerXml =
      `${XML_DECL}<w:hdr ${W_ROOT_ATTRS}>` +
      `<w:p w14:paraId="0000A010">` +
      `<w:commentRangeStart w:id="1"/>` +
      `<w:r><w:t>Nagłówek umowy Jan Kowalski</w:t></w:r>` +
      `<w:commentRangeEnd w:id="1"/>` +
      `<w:r><w:commentReference w:id="1"/></w:r>` +
      `</w:p></w:hdr>`;

    const footnotesXml =
      `${XML_DECL}<w:footnotes ${W_ROOT_ATTRS}>` +
      `<w:footnote w:type="separator" w:id="-1"><w:p w14:paraId="0000A020"><w:r><w:separator/></w:r></w:p></w:footnote>` +
      `<w:footnote w:type="continuationSeparator" w:id="0"><w:p w14:paraId="0000A021"><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="1"><w:p w14:paraId="0000A022">` +
      `<w:commentRangeStart w:id="2"/>` +
      `<w:r><w:t>Przypis dolny Anna Nowak.</w:t></w:r>` +
      `<w:commentRangeEnd w:id="2"/>` +
      `<w:r><w:commentReference w:id="2"/></w:r>` +
      `</w:p></w:footnote></w:footnotes>`;

    const commentsXml =
      `${XML_DECL}<w:comments ${W_ROOT_ATTRS}>` +
      `<w:comment w:id="1" w:author="${author}" w:initials="${initials}" w:date="${ISO_DATE}">` +
      `<w:p w14:paraId="0000A101"><w:r><w:t>${bodyText} (nagłówek)</w:t></w:r></w:p>` +
      `</w:comment>` +
      `<w:comment w:id="2" w:author="${author}" w:initials="${initials}" w:date="${ISO_DATE}">` +
      `<w:p w14:paraId="0000A102"><w:r><w:t>${bodyText} (przypis)</w:t></w:r></w:p>` +
      `</w:comment>` +
      `</w:comments>`;

    const docXml = docWrapWithSectPr(
      `<w:p w14:paraId="0000A001"><w:r><w:t xml:space="preserve">Treść główna umowy pomiędzy Jan Kowalski a Anna Nowak</w:t></w:r>` +
        `<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t>.</w:t></w:r></w:p>`,
      `<w:headerReference w:type="default" r:id="rIdHdr1"/>`,
    );

    return buildDeterministicDocx({
      parts: {
        'word/document.xml': docXml,
        'word/header1.xml': headerXml,
        'word/footnotes.xml': footnotesXml,
        'word/comments.xml': commentsXml,
      },
      extraDocRels: [{ id: 'rIdHdr1', type: `${REL_BASE}/header`, target: 'header1.xml' }],
    });
  };

  return {
    assistantInHeaderAndFootnote: await buildWithAuthor('Asystent', 'A', 'Notatka Asystenta do sprawdzenia'),
    lawyerInHeaderAndFootnote: await buildWithAuthor('Prawnik', 'P', 'Notatka wewnętrzna kancelarii'),
  };
}

// ============================================================================
// TC-11: Missing font with w:altName, Polish diacritics, §, nested IF/PAGE field (#2702, #2029)
// ============================================================================
export async function buildTc11Fixtures(): Promise<{
  withAltNameAndDiacritics: Buffer;
  withNestedIfPageField: Buffer;
}> {
  const fontTableXml =
    `${XML_DECL}<w:fonts ${W_ROOT_ATTRS}>` +
    `<w:font w:name="KancelariaCustomSans"><w:altName w:val="Calibri"/></w:font>` +
    `</w:fonts>`;

  const stylesXml =
    `${XML_DECL}<w:styles ${W_ROOT_ATTRS}>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>` +
    `<w:rPr><w:rFonts w:ascii="KancelariaCustomSans" w:hAnsi="KancelariaCustomSans" w:cs="KancelariaCustomSans"/><w:sz w:val="22"/></w:rPr>` +
    `</w:style></w:styles>`;

  const simplePageField =
    `<w:p w14:paraId="0000B003">` +
    `<w:r><w:t xml:space="preserve">Numer strony: </w:t></w:r>` +
    `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
    `<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>` +
    `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
    `<w:r><w:t>1</w:t></w:r>` +
    `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
    `</w:p>`;

  const nestedIfPageField =
    `<w:p w14:paraId="0000B003">` +
    `<w:r><w:t xml:space="preserve">Oznaczenie strony: </w:t></w:r>` +
    `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
    `<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>` +
    `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
    `<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>` +
    `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
    `<w:r><w:t>1</w:t></w:r>` +
    `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
    `<w:r><w:instrText xml:space="preserve"> = 1 "Strona pierwsza" "Kolejna strona" </w:instrText></w:r>` +
    `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
    `<w:r><w:t>Strona pierwsza</w:t></w:r>` +
    `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
    `</w:p>`;

  const commonParas =
    p('§ 1. Umowa zawarta przez Jan Kowalski i Anna Nowak oraz Prawnik.', '0000B001') +
    p('§ 2. Zażółć gęślą jaźń — ZAŻÓŁĆ GĘŚLĄ JAŹŃ (ąćęłńóśźż ĄĆĘŁŃÓŚŹŻ).', '0000B002');

  const withAltNameAndDiacritics = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(commonParas + simplePageField),
      'word/styles.xml': stylesXml,
      'word/fontTable.xml': fontTableXml,
    },
  });

  const withNestedIfPageField = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(commonParas + nestedIfPageField),
      'word/styles.xml': stylesXml,
      'word/fontTable.xml': fontTableXml,
    },
  });

  return { withAltNameAndDiacritics, withNestedIfPageField };
}

// ============================================================================
// TC-12: Performance stress fixture (2000 styles depth-16 basedOn, 1000 numbering, 200 paras, 500 revisions) (#3614, #3615)
// ============================================================================
export async function buildTc12Fixture(): Promise<Buffer> {
  const styleParts: string[] = [
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>`,
  ];
  for (let i = 1; i <= 2000; i++) {
    const chainPos = (i - 1) % 16;
    const parentId = chainPos === 0 ? 'Normal' : `StylKlauzuli_${i - 1}`;
    styleParts.push(
      `<w:style w:type="paragraph" w:styleId="StylKlauzuli_${i}"><w:name w:val="StylKlauzuli_${i}"/>` +
        `<w:basedOn w:val="${parentId}"/></w:style>`,
    );
  }
  const stylesXml = `${XML_DECL}<w:styles ${W_ROOT_ATTRS}>${styleParts.join('')}</w:styles>`;

  const absParts: string[] = [];
  const numParts: string[] = [];
  for (let i = 1; i <= 1000; i++) {
    absParts.push(
      `<w:abstractNum w:abstractNumId="${i}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>`,
    );
    numParts.push(`<w:num w:numId="${i}"><w:abstractNumId w:val="${i}"/></w:num>`);
  }
  const numberingXml = `${XML_DECL}<w:numbering ${W_ROOT_ATTRS}>${absParts.join('')}${numParts.join('')}</w:numbering>`;

  const bodyParts: string[] = [];
  let revId = 1;
  for (let pIdx = 1; pIdx <= 200; pIdx++) {
    const paraId = (0x0000c000 + pIdx).toString(16).padStart(8, '0').toUpperCase();
    const styleId = `StylKlauzuli_${((pIdx * 16) % 2000) || 16}`;
    // Distribute 500 tracked changes across the 200 paragraphs: first 100 paragraphs get 3 changes, next 100 get 2 changes -> 300 + 200 = 500!
    const revCount = pIdx <= 100 ? 3 : 2;
    let revs = '';
    for (let r = 0; r < revCount; r++) {
      const id = revId++;
      const isAssistant = id % 2 === 1;
      const author = isAssistant ? 'Asystent' : 'Anna Nowak';
      if (r % 2 === 0) {
        revs += `<w:ins w:id="${id}" w:author="${author}" w:date="${ISO_DATE}"><w:r><w:t xml:space="preserve"> dopisek_${id}</w:t></w:r></w:ins>`;
      } else {
        revs += `<w:del w:id="${id}" w:author="${author}" w:date="${ISO_DATE}"><w:r><w:delText xml:space="preserve"> usuniete_${id}</w:delText></w:r></w:del>`;
      }
    }
    bodyParts.push(
      `<w:p w14:paraId="${paraId}"><w:pPr><w:pStyle w:val="${styleId}"/></w:pPr>` +
        `<w:r><w:t xml:space="preserve">§ ${pIdx}. Postanowienie umowy pomiędzy Jan Kowalski a Anna Nowak.</w:t></w:r>${revs}</w:p>`,
    );
  }

  return buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(bodyParts.join('')),
      'word/styles.xml': stylesXml,
      'word/numbering.xml': numberingXml,
    },
  });
}

// ============================================================================
// TC-13: Unbalanced w:fldChar (begin without end) and duplicate w:comment w:id (EVIDENCE.md)
// ============================================================================
export async function buildTc13Fixtures(): Promise<{
  commentDup: Buffer;
  fldUnbalanced: Buffer;
}> {
  const commentDup = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        `<w:p w14:paraId="0000D001">` +
          `<w:commentRangeStart w:id="1"/>` +
          `<w:r><w:t>Klauzula sporna między Jan Kowalski a Anna Nowak.</w:t></w:r>` +
          `<w:commentRangeEnd w:id="1"/>` +
          `<w:r><w:commentReference w:id="1"/></w:r>` +
          `</w:p>`,
      ),
      'word/comments.xml':
        `${XML_DECL}<w:comments ${W_ROOT_ATTRS}>` +
        `<w:comment w:id="1" w:author="Jan Kowalski" w:initials="JK" w:date="${ISO_DATE}">` +
        `<w:p w14:paraId="0000D101"><w:r><w:t>Pierwszy komentarz o id 1.</w:t></w:r></w:p></w:comment>` +
        `<w:comment w:id="1" w:author="Anna Nowak" w:initials="AN" w:date="${ISO_DATE}">` +
        `<w:p w14:paraId="0000D102"><w:r><w:t>Zduplikowany komentarz o id 1.</w:t></w:r></w:p></w:comment>` +
        `</w:comments>`,
    },
  });

  const fldUnbalanced = await buildDeterministicDocx({
    parts: {
      'word/document.xml': docWrap(
        p('Umowa pomiędzy Jan Kowalski a Anna Nowak.', '0000D201') +
          `<w:p w14:paraId="0000D202">` +
          `<w:r><w:t xml:space="preserve">Numer strony: </w:t></w:r>` +
          `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
          `<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>` +
          `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
          `<w:r><w:t>1</w:t></w:r>` +
          // Deliberately missing <w:fldChar w:fldCharType="end"/>
          `</w:p>` +
          p('Termin wykonania zobowiązania wynosi 14 dni.', '0000D203'),
      ),
    },
  });

  return { commentDup, fldUnbalanced };
}

import assert from 'node:assert/strict';
import test from 'node:test';
import JSZip from 'jszip';
import { exportCleanDocxToPdf, verifyPdfExport } from './export-pdf';

const FIXED_TIMESTAMP = '2026-12-08T12:00:00Z';

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const P = (t: string, ppr = '') =>
  `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r></w:p>`;
const BR = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const FILL = (n: number, tag = 'F') =>
  Array.from({ length: n }, (_, i) => P(`${tag}${i} Akapit wypełniający numer ${i} z unikalną treścią do testów strażnika.`)).join('');
const SYM = (font: string, chars: string[], tail = '') =>
  `<w:p>${chars.map((c) => `<w:r><w:sym w:font="${font}" w:char="${c}"/></w:r>`).join('')}${tail ? `<w:r><w:t xml:space="preserve">${esc(tail)}</w:t></w:r>` : ''}</w:p>`;
const FLD = (instr: string, cached: string, pre = '') =>
  `<w:p>${pre ? `<w:r><w:t xml:space="preserve">${esc(pre)}</w:t></w:r>` : ''}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${esc(instr)} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${esc(cached)}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
const TBL_AB = () =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${P('A')}</w:tc><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${P('B')}</w:tc></w:tr></w:tbl>`;

interface DocOpts {
  headerXml?: string;
  firstHeaderXml?: string;
  footerXml?: string;
  titlePg?: boolean;
  secondSection?: {
    body: string;
    headerXml?: string;
  };
}

async function buildDocx(body: string, o: DocOpts = {}): Promise<Uint8Array> {
  const zip = new JSZip();
  const ov: string[] = [];
  const rels: string[] = [];
  let sect = '';

  if (o.headerXml !== undefined) {
    ov.push('<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>');
    rels.push('<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>');
    zip.file('word/header1.xml', `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${NS}>${o.headerXml}</w:hdr>`);
    sect += '<w:headerReference w:type="default" r:id="rIdH"/>';
  }
  if (o.firstHeaderXml !== undefined) {
    ov.push('<Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>');
    rels.push('<Relationship Id="rIdH2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>');
    zip.file('word/header2.xml', `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${NS}>${o.firstHeaderXml}</w:hdr>`);
    sect += '<w:headerReference w:type="first" r:id="rIdH2"/>';
  }
  if (o.footerXml !== undefined) {
    ov.push('<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>');
    rels.push('<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>');
    zip.file('word/footer1.xml', `<?xml version="1.0" encoding="UTF-8"?><w:ftr ${NS}>${o.footerXml}</w:ftr>`);
    sect += '<w:footerReference w:type="default" r:id="rIdF"/>';
  }

  let bodyXml = body;
  let finalSect = sect;
  if (o.titlePg) finalSect += '<w:titlePg/>';

  if (o.secondSection) {
    let sect2 = '';
    if (o.secondSection.headerXml !== undefined) {
      ov.push('<Override PartName="/word/header3.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>');
      rels.push('<Relationship Id="rIdH3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header3.xml"/>');
      zip.file('word/header3.xml', `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${NS}>${o.secondSection.headerXml}</w:hdr>`);
      sect2 += '<w:headerReference w:type="default" r:id="rIdH3"/>';
    }
    const sect1Pr = `<w:p><w:pPr><w:sectPr>${finalSect}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:pPr></w:p>`;
    bodyXml = `${body}${sect1Pr}${o.secondSection.body}`;
    finalSect = sect2;
  }

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${ov.join('')}</Types>`,
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`,
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body>${bodyXml}<w:sectPr>${finalSect}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  );
  return new Uint8Array(await zip.generateAsync({ type: 'nodebuffer' }));
}

async function renderPdfBytes(docxBytes: Uint8Array): Promise<Uint8Array> {
  const first = await exportCleanDocxToPdf(docxBytes, { timestamp: FIXED_TIMESTAMP });
  if (first.ok) return first.bytes;
  if ('warningFingerprint' in first && first.warningFingerprint) {
    const second = await exportCleanDocxToPdf(docxBytes, {
      timestamp: FIXED_TIMESTAMP,
      confirmWarningsFingerprint: first.warningFingerprint,
    });
    if (second.ok) return second.bytes;
  }
  throw new Error(`Expected PDF export to succeed, got: ${JSON.stringify(first)}`);
}

test('R6c-D1 (Blocker) titlePg without first header/footer (fin1 S2, S2b, S3f) and two sections with different headers export ok', async () => {
  const TT = 'UMOWA NR 7/2026 O ŚWIADCZENIE USŁUG';

  // S2: titlePg, no first-page header, body title on page 1 equals default header
  const s2 = await buildDocx(P(TT) + FILL(3) + BR + FILL(3, 'G'), {
    titlePg: true,
    headerXml: P(TT),
  });
  const s2Res = await exportCleanDocxToPdf(s2, { timestamp: FIXED_TIMESTAMP });
  assert.equal(s2Res.ok, true, `S2 must export ok, got: ${!s2Res.ok ? s2Res.reason : 'ok'}`);

  // S2b: titlePg, empty first-page header part, body title on page 1 equals default header
  const s2b = await buildDocx(P(TT) + FILL(3) + BR + FILL(3, 'G'), {
    titlePg: true,
    firstHeaderXml: P(''),
    headerXml: P(TT),
  });
  const s2bRes = await exportCleanDocxToPdf(s2b, { timestamp: FIXED_TIMESTAMP });
  assert.equal(s2bRes.ok, true, `S2b must export ok, got: ${!s2bRes.ok ? s2bRes.reason : 'ok'}`);

  // S2c: titlePg, no first header, body title on page 1 DROPPED -> must still refuse!
  const s2Lossy = await buildDocx(FILL(3) + BR + FILL(3, 'G'), {
    titlePg: true,
    headerXml: P(TT),
  });
  const s2cCheck = await verifyPdfExport(s2, await renderPdfBytes(s2Lossy), { unencodable: [], unsupported: [] });
  assert.equal(s2cCheck.ok, false);
  assert.equal(s2cCheck.code, 'incomplete_text');
  assert.equal(
    s2cCheck.reason,
    `Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („${TT}”). Plik PDF nie został zapisany.`,
  );

  // S3f: titlePg, no first-page footer, default footer "Strona {PAGE}", body last line on page 1 is "Strona 1"
  const s3f = await buildDocx(FILL(3) + P('Strona 1') + BR + FILL(3, 'G') + BR + FILL(3, 'H'), {
    titlePg: true,
    footerXml: FLD('PAGE', '1', 'Strona '),
  });
  const s3fRes = await exportCleanDocxToPdf(s3f, { timestamp: FIXED_TIMESTAMP });
  assert.equal(s3fRes.ok, true, `S3f must export ok, got: ${!s3fRes.ok ? s3fRes.reason : 'ok'}`);

  // Two-section document with DIFFERENT headers, where section 1 body quotes section 2's header text!
  const H1 = 'Sekcja pierwsza — Warunki ogólne';
  const H2 = 'Sekcja druga — Załącznik cenowy';
  const twoSect = await buildDocx(P(H2) + FILL(2), {
    headerXml: P(H1),
    secondSection: {
      body: FILL(2, 'S'),
      headerXml: P(H2),
    },
  });
  const twoSectRes = await exportCleanDocxToPdf(twoSect, { timestamp: FIXED_TIMESTAMP });
  assert.equal(twoSectRes.ok, true, `two sections with different headers must export ok, got: ${!twoSectRes.ok ? twoSectRes.reason : 'ok'}`);
});

test('R6c-D2 (fin2 T1-T5) field-only paragraphs consume their own rendered line so dropped paragraphs cannot steal them', async () => {
  const cases: Array<[string, string, string]> = [
    [
      'T1 sym-only bullet dropped, SEQ-only para before it',
      P('Akapit A.') + FLD('SEQ Zal', '1') + SYM('Symbol', ['F0B7']) + P('Akapit B.'),
      P('Akapit A.') + FLD('SEQ Zal', '1') + P('Akapit B.'),
    ],
    [
      'T2 sym-only bullet dropped, PAGE-only para before it',
      P('Akapit A.') + FLD('PAGE', '1') + SYM('Symbol', ['F0B7']) + P('Akapit B.'),
      P('Akapit A.') + FLD('PAGE', '1') + P('Akapit B.'),
    ],
    [
      'T3 plain "1" dropped, PAGE-only para before it',
      P('Akapit A.') + FLD('PAGE', '1') + P('1') + P('Akapit B.'),
      P('Akapit A.') + FLD('PAGE', '1') + P('Akapit B.'),
    ],
    [
      'T4 plain "8 grudnia 2026" dropped, DATE-only para before it',
      P('Akapit A.') + FLD('DATE \\@ "d MMMM yyyy"', '8 grudnia 2026') + P('8 grudnia 2026') + P('Akapit B.'),
      P('Akapit A.') + FLD('DATE \\@ "d MMMM yyyy"', '8 grudnia 2026') + P('Akapit B.'),
    ],
    [
      'T5 sym-only "αβγ" dropped, DATE-only para before it',
      P('Akapit A.') + FLD('DATE', 'xyz') + SYM('Symbol', ['F061', 'F062', 'F067']) + P('Akapit B.'),
      P('Akapit A.') + FLD('DATE', 'xyz') + P('Akapit B.'),
    ],
  ];

  for (const [label, fullBody, lossyBody] of cases) {
    const full = await buildDocx(fullBody);
    const lossy = await buildDocx(lossyBody);
    const check = await verifyPdfExport(full, await renderPdfBytes(lossy), { unencodable: [], unsupported: [] });
    assert.equal(check.ok, false, `${label}: must refuse dropped paragraph`);
    assert.equal(check.code, 'incomplete_text', `${label}: expected incomplete_text, got ${check.code}`);
  }
});

test('R6c-D3 footer PAGE field rejects lowercase roman ("Stronami") unless \\* roman switch is present', async () => {
  // Full doc has footer "Strona {PAGE}" (no \* roman switch).
  // Lossy PDF replaces the footer text with "Stronami" (lowercase "mi" would falsely match [ivxlcdm]!).
  const full = await buildDocx(FILL(3), {
    footerXml: FLD('PAGE', '1', 'Strona '),
  });
  const wrongFooter = await buildDocx(FILL(3), {
    footerXml: P('Stronami'),
  });
  assert.equal((await exportCleanDocxToPdf(full, { timestamp: FIXED_TIMESTAMP })).ok, true);
  const check = await verifyPdfExport(full, await renderPdfBytes(wrongFooter), { unencodable: [], unsupported: [] });
  assert.equal(check.ok, false, '"Strona {PAGE}" must NOT match "Stronami"');
  assert.equal(check.code, 'incomplete_text');

  // With \* roman switch, lowercase roman "Strona i" IS accepted
  const romanFull = await buildDocx(FILL(3), {
    footerXml: FLD('PAGE \\* roman', 'i', 'Strona '),
  });
  const romanPdf = await buildDocx(FILL(3), {
    footerXml: P('Strona i'),
  });
  const romanCheck = await verifyPdfExport(romanFull, await renderPdfBytes(romanPdf), { unencodable: [], unsupported: [] });
  assert.equal(romanCheck.ok, true, '"Strona {PAGE \\* roman}" must match "Strona i"');
});

test('R6c-D4 refusal quote for symbol-only paragraph shows mapped char or "[symbol]" and quotes the dropped sym in S1b (not "A")', async () => {
  // S1a: Wingdings F0FC -> mapped char "✓"
  const s1aFull = await buildDocx(FILL(2) + SYM('Wingdings', ['F0FC']) + P('Tekst.'));
  const s1aLossy = await buildDocx(FILL(2) + P('Tekst.'));
  const s1aCheck = await verifyPdfExport(s1aFull, await renderPdfBytes(s1aLossy), { unencodable: [], unsupported: [] });
  assert.equal(s1aCheck.ok, false);
  assert.equal(s1aCheck.code, 'incomplete_text');
  assert.equal(
    s1aCheck.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („✓”). Plik PDF nie został zapisany.',
  );

  // S1b: Wingdings F0FC dropped with table cells "A", "B" after -> must quote "✓", NOT "A"!
  const s1bFull = await buildDocx(FILL(2) + SYM('Wingdings', ['F0FC']) + TBL_AB());
  const s1bLossy = await buildDocx(FILL(2) + TBL_AB());
  const s1bCheck = await verifyPdfExport(s1bFull, await renderPdfBytes(s1bLossy), { unencodable: [], unsupported: [] });
  assert.equal(s1bCheck.ok, false);
  assert.equal(s1bCheck.code, 'incomplete_text');
  assert.equal(
    s1bCheck.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („✓”). Plik PDF nie został zapisany.',
  );

  // S1d: Unknown PUA Wingdings F0FB dropped -> must quote "[symbol]", NOT raw PUA or empty ""!
  const s1dFull = await buildDocx(SYM('Wingdings', ['F0FC']) + P('Środek.') + SYM('Wingdings', ['F0FB']));
  const s1dLossy = await buildDocx(SYM('Wingdings', ['F0FC']) + P('Środek.'));
  const s1dCheck = await verifyPdfExport(s1dFull, await renderPdfBytes(s1dLossy), { unencodable: [], unsupported: [] });
  assert.equal(s1dCheck.ok, false);
  assert.equal(s1dCheck.code, 'incomplete_text');
  assert.equal(
    s1dCheck.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („[symbol]”). Plik PDF nie został zapisany.',
  );
});

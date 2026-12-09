import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import JSZip from 'jszip';
import { exportCleanDocxToPdf, verifyPdfExport } from './export-pdf';
import { cleanDocxParts } from './export-layer';

const FIXED_TIMESTAMP = '2026-12-08T12:00:00Z';
const WORD_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/word');
const EDYTOR_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/edytor');

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const P = (t: string, ppr = '') =>
  `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r></w:p>`;
const NUM = (t: string) => P(t, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
const BR = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const FNP = (t: string, id: number) =>
  `<w:p><w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r></w:p>`;
const FILL = (n: number, tag = 'F') =>
  Array.from({ length: n }, (_, i) => P(`${tag}${i} Akapit wypełniający numer ${i} z unikalną treścią do testów strażnika.`)).join('');

interface SyntheticDocOpts {
  header?: string[];
  firstHeader?: string[];
  evenHeader?: string[];
  footer?: string[];
  footnotes?: Record<number, string>;
  titlePg?: boolean;
  evenAndOddHeaders?: boolean;
  secondSection?: {
    body: string;
    header?: string[];
  };
}

async function buildSyntheticDocx(body: string, o: SyntheticDocOpts = {}): Promise<Uint8Array> {
  const zip = new JSZip();
  const ov: string[] = [];
  const rels: string[] = [];
  let sect = '';

  if (o.header) {
    ov.push('<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>');
    rels.push('<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>');
    zip.file('word/header1.xml', `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${NS}>${o.header.map((t) => P(t)).join('')}</w:hdr>`);
    sect += '<w:headerReference w:type="default" r:id="rIdH"/>';
  }
  if (o.firstHeader) {
    ov.push('<Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>');
    rels.push('<Relationship Id="rIdH2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>');
    zip.file('word/header2.xml', `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${NS}>${o.firstHeader.map((t) => P(t)).join('')}</w:hdr>`);
    sect += '<w:headerReference w:type="first" r:id="rIdH2"/>';
  }
  if (o.evenHeader) {
    ov.push('<Override PartName="/word/header3.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>');
    rels.push('<Relationship Id="rIdH3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header3.xml"/>');
    zip.file('word/header3.xml', `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${NS}>${o.evenHeader.map((t) => P(t)).join('')}</w:hdr>`);
    sect += '<w:headerReference w:type="even" r:id="rIdH3"/>';
  }
  if (o.footer) {
    ov.push('<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>');
    rels.push('<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>');
    zip.file('word/footer1.xml', `<?xml version="1.0" encoding="UTF-8"?><w:ftr ${NS}>${o.footer.map((t) => P(t)).join('')}</w:ftr>`);
    sect += '<w:footerReference w:type="default" r:id="rIdF"/>';
  }
  if (o.footnotes) {
    ov.push('<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>');
    rels.push('<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>');
    const items = Object.entries(o.footnotes)
      .map(
        ([id, t]) =>
          `<w:footnote w:id="${id}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${esc(t)}</w:t></w:r></w:p></w:footnote>`,
      )
      .join('');
    zip.file(
      'word/footnotes.xml',
      `<?xml version="1.0" encoding="UTF-8"?><w:footnotes ${NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>${items}</w:footnotes>`,
    );
  }
  if (o.evenAndOddHeaders) {
    ov.push('<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>');
    rels.push('<Relationship Id="rIdSet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>');
    zip.file('word/settings.xml', `<?xml version="1.0" encoding="UTF-8"?><w:settings ${NS}><w:evenAndOddHeaders/></w:settings>`);
  }

  let bodyXml = body;
  let finalSect = sect;
  if (o.titlePg) finalSect += '<w:titlePg/>';

  if (o.secondSection) {
    let sect2 = '';
    if (o.secondSection.header) {
      ov.push('<Override PartName="/word/header4.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>');
      rels.push('<Relationship Id="rIdH4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header4.xml"/>');
      zip.file(
        'word/header4.xml',
        `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${NS}>${o.secondSection.header.map((t) => P(t)).join('')}</w:hdr>`,
      );
      sect2 += '<w:headerReference w:type="default" r:id="rIdH4"/>';
    }
    const sect1Pr = `<w:p><w:pPr><w:sectPr>${finalSect}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:pPr></w:p>`;
    bodyXml = `${body}${sect1Pr}${o.secondSection.body}`;
    finalSect = sect2;
  }

  ov.push('<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>');
  rels.push('<Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>');
  zip.file(
    'word/numbering.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  );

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

test('R6c-C-B1 w:sym mapped by folio (fx5-lo.docx) passes Guard 1 (exports ok after mathRun warning), and dropping that paragraph is refused', async () => {
  const fx5Bytes = new Uint8Array(await fs.readFile(path.join(EDYTOR_FIXTURES, 'fx5-lo.docx')));

  // 1. Clean fx5-lo.docx must pass Guard 1 with 0 missing paragraphs (it only reports Guard 2 mathRun warning)
  const first = await exportCleanDocxToPdf(fx5Bytes, { timestamp: FIXED_TIMESTAMP });
  if (!first.ok) {
    assert.notEqual(first.code, 'incomplete_text', `fx5-lo.docx must NOT fail Guard 1, got: ${first.reason}`);
    assert.equal(first.code, 'glyph_warnings');
    assert.equal(
      first.reason,
      'Ostrzeżenie: eksport PDF nie obsługuje części elementów dokumentu (wzory matematyczne). Potwierdź zapis mimo to, aby utworzyć plik PDF.',
    );
    const confirmed = await exportCleanDocxToPdf(fx5Bytes, {
      timestamp: FIXED_TIMESTAMP,
      confirmWarningsFingerprint: first.warningFingerprint,
    });
    assert.equal(confirmed.ok, true, 'fx5-lo.docx must export ok after confirming mathRun warning');
  }

  // 2. Mutant PDF generated from fx5-lo.docx with the w:sym paragraph removed must be refused by Guard 1
  const zip = await JSZip.loadAsync(fx5Bytes);
  const docXml = await zip.file('word/document.xml')!.async('string');
  const strippedXml = docXml.replace(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*?<w:sym\b[\s\S]*?<\/w:p>/, '');
  assert.notEqual(strippedXml, docXml, 'must strip the w:sym paragraph from fx5-lo.docx');
  zip.file('word/document.xml', strippedXml);
  const lossyDocx = new Uint8Array(await zip.generateAsync({ type: 'nodebuffer' }));
  const lossyPdf = await renderPdfBytes(lossyDocx);

  const check = await verifyPdfExport(fx5Bytes, lossyPdf, { unencodable: [], unsupported: [] });
  assert.equal(check.ok, false);
  assert.equal(check.code, 'incomplete_text');
  assert.equal(check.missingParagraphCount, 1);
  assert.match(check.reason, /Łącznik nierozdzielający/);
});

test('R6c-C-B2 identical headers across different parts (titlePg, even/odd, two sections) export ok; distinct dropped first header refused', async () => {
  // E2: titlePg with identical first and default header text
  const e2Docx = await buildSyntheticDocx(FILL(2) + BR + FILL(2, 'G') + BR + FILL(2, 'H'), {
    titlePg: true,
    firstHeader: ['Umowa nr 7'],
    header: ['Umowa nr 7'],
  });
  const e2Res = await exportCleanDocxToPdf(e2Docx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(e2Res.ok, true, `titlePg identical header must export ok, got: ${!e2Res.ok ? e2Res.reason : 'ok'}`);

  // Even/odd headers with identical text
  const evenOddDocx = await buildSyntheticDocx(FILL(2) + BR + FILL(2, 'G') + BR + FILL(2, 'H'), {
    evenAndOddHeaders: true,
    header: ['Umowa nr 7'],
    evenHeader: ['Umowa nr 7'],
  });
  const evenOddRes = await exportCleanDocxToPdf(evenOddDocx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(evenOddRes.ok, true, `even/odd identical headers must export ok, got: ${!evenOddRes.ok ? evenOddRes.reason : 'ok'}`);

  // Two sections with identical header text in separate header parts
  const twoSectDocx = await buildSyntheticDocx(FILL(2), {
    header: ['Umowa nr 7'],
    secondSection: {
      body: FILL(2, 'S'),
      header: ['Umowa nr 7'],
    },
  });
  const twoSectRes = await exportCleanDocxToPdf(twoSectDocx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(twoSectRes.ok, true, `two sections with identical headers must export ok, got: ${!twoSectRes.ok ? twoSectRes.reason : 'ok'}`);

  // Control: titlePg with DISTINCT first header dropped must still be refused
  const eFull = await buildSyntheticDocx(FILL(3) + BR + FILL(3, 'G'), {
    titlePg: true,
    firstHeader: ['KANCELARIA ADWOKACKA — STRONA TYTUŁOWA'],
    header: ['Umowa nr 7'],
  });
  const eLossy = await buildSyntheticDocx(FILL(3) + BR + FILL(3, 'G'), {
    titlePg: true,
    header: ['Umowa nr 7'],
  });
  const eSelf = await exportCleanDocxToPdf(eFull, { timestamp: FIXED_TIMESTAMP });
  assert.equal(eSelf.ok, true);
  const eVerify = await verifyPdfExport(eFull, await renderPdfBytes(eLossy), { unencodable: [], unsupported: [] });
  assert.equal(eVerify.ok, false);
  assert.equal(eVerify.code, 'incomplete_text');
  assert.equal(eVerify.missingParagraphCount, 1);
  assert.equal(
    eVerify.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („KANCELARIA ADWOKACKA — STRONA TYTUŁOWA”). Plik PDF nie został zapisany.',
  );
});

test('R6c-C-B3 body cannot steal footer or header line (rr1 cases I, A, A2)', async () => {
  // Case I: body paragraph equals footer text ("Strona umowy"), body paragraph dropped (2 pages)
  const iFull = await buildSyntheticDocx(FILL(3) + P('Strona umowy') + BR + FILL(2, 'G'), {
    footer: ['Strona umowy'],
  });
  const iLossy = await buildSyntheticDocx(FILL(3) + BR + FILL(2, 'G'), {
    footer: ['Strona umowy'],
  });
  const iSelf = await exportCleanDocxToPdf(iFull, { timestamp: FIXED_TIMESTAMP });
  assert.equal(iSelf.ok, true);
  const iCheck = await verifyPdfExport(iFull, await renderPdfBytes(iLossy), { unencodable: [], unsupported: [] });
  assert.equal(iCheck.ok, false, 'dropped body paragraph equal to footer must be refused');
  assert.equal(iCheck.code, 'incomplete_text');
  assert.equal(iCheck.missingParagraphCount, 1);
  assert.equal(
    iCheck.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („Strona umowy”). Plik PDF nie został zapisany.',
  );

  // Case A (2 pages) & A2 (1 page): body title equals header text, title dropped -> must quote ONLY the title!
  const T = 'UMOWA NR 7/2026 O ŚWIADCZENIE USŁUG';
  for (const [label, fullBody, lossyBody] of [
    ['A (2 pages)', P(T) + FILL(3) + BR + FILL(3, 'G'), FILL(3) + BR + FILL(3, 'G')],
    ['A2 (1 page)', P(T) + FILL(3), FILL(3)],
  ] as const) {
    const full = await buildSyntheticDocx(fullBody, { header: [T] });
    const lossy = await buildSyntheticDocx(lossyBody, { header: [T] });
    const self = await exportCleanDocxToPdf(full, { timestamp: FIXED_TIMESTAMP });
    assert.equal(self.ok, true, `${label} control must pass`);
    const check = await verifyPdfExport(full, await renderPdfBytes(lossy), { unencodable: [], unsupported: [] });
    assert.equal(check.ok, false, `${label} must refuse`);
    assert.equal(check.code, 'incomplete_text');
    assert.equal(check.missingParagraphCount, 1, `${label} must report exactly 1 missing paragraph, got: ${check.reason}`);
    assert.equal(
      check.reason,
      `Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („${T}”). Plik PDF nie został zapisany.`,
    );
  }
});

test('R6c-C-G numbering label of a numbered item cannot satisfy a dropped plain paragraph ("1.")', async () => {
  const full = await buildSyntheticDocx(P('1.') + NUM('Przedmiot umowy.'));
  const lossy = await buildSyntheticDocx(NUM('Przedmiot umowy.'));

  const self = await exportCleanDocxToPdf(full, { timestamp: FIXED_TIMESTAMP });
  assert.equal(self.ok, true, 'control with plain "1." before numbered item must export ok');

  const check = await verifyPdfExport(full, await renderPdfBytes(lossy), { unencodable: [], unsupported: [] });
  assert.equal(check.ok, false, 'dropped plain "1." before numbered item must be refused');
  assert.equal(check.code, 'incomplete_text');
  assert.equal(check.missingParagraphCount, 1);
  assert.equal(
    check.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („1.”). Plik PDF nie został zapisany.',
  );
});

test('R6c-C-MissingQuotes refusal quotes the paragraphs that actually went missing (rr1 cases C, D, and multi-drop)', async () => {
  // Case C: repeated paragraph dropped -> must quote ONLY R, NOT "Środek."
  const R = 'Strony zgodnie oświadczają, że nie wnoszą zastrzeżeń.';
  const cFull = await buildSyntheticDocx(P('Wstęp.') + P(R) + P('Środek.') + P(R) + P('Koniec.'));
  const cLossy = await buildSyntheticDocx(P('Wstęp.') + P('Środek.') + P(R) + P('Koniec.'));
  assert.equal((await exportCleanDocxToPdf(cFull, { timestamp: FIXED_TIMESTAMP })).ok, true);
  const cCheck = await verifyPdfExport(cFull, await renderPdfBytes(cLossy), { unencodable: [], unsupported: [] });
  assert.equal(cCheck.ok, false);
  assert.equal(cCheck.code, 'incomplete_text');
  assert.equal(cCheck.missingParagraphCount, 1, `Case C should report 1 missing paragraph, got: ${cCheck.reason}`);
  assert.equal(
    cCheck.reason,
    `Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („${R}”). Plik PDF nie został zapisany.`,
  );

  // Multiple missing paragraphs including a duplicate + a distinct later paragraph: must quote BOTH missing ones, not present ones
  const mFull = await buildSyntheticDocx(P('Wstęp.') + P(R) + P('Środek.') + P(R) + P('Klauzula poufności.') + P('Koniec.'));
  const mLossy = await buildSyntheticDocx(P('Wstęp.') + P('Środek.') + P(R) + P('Koniec.'));
  const mCheck = await verifyPdfExport(mFull, await renderPdfBytes(mLossy), { unencodable: [], unsupported: [] });
  assert.equal(mCheck.ok, false);
  assert.equal(mCheck.code, 'incomplete_text');
  assert.equal(mCheck.missingParagraphCount, 2, `Multi-drop should report 2 missing paragraphs, got: ${mCheck.reason}`);
  assert.equal(
    mCheck.reason,
    `Odmowa zapisu PDF: w wygenerowanym pliku brakuje 2 akapitów z dokumentu (m.in. „${R}”, „Klauzula poufności.”). Plik PDF nie został zapisany.`,
  );

  // Case D: footnote dropped -> "Dalej." (present in PDF) must NOT be falsely quoted as missing
  const dFull = await buildSyntheticDocx(FNP('Zgodnie z ustawą', 1) + P('Dalej.'), {
    footnotes: { 1: 'Dz.U. 2020 poz. 1740.' },
  });
  const dLossy = await buildSyntheticDocx(P('Zgodnie z ustawą') + P('Dalej.'));
  assert.equal((await exportCleanDocxToPdf(dFull, { timestamp: FIXED_TIMESTAMP })).ok, true);
  const dCheck = await verifyPdfExport(dFull, await renderPdfBytes(dLossy), { unencodable: [], unsupported: [] });
  assert.equal(dCheck.ok, false);
  assert.equal(dCheck.code, 'incomplete_text');
  assert.equal(dCheck.reason.includes('Dalej.'), false, `Present paragraph "Dalej." must not be quoted as missing: ${dCheck.reason}`);
  assert.ok(dCheck.reason.includes('Dz.U. 2020 poz. 1740.'), `Missing footnote must be quoted: ${dCheck.reason}`);
});

test('R6c-C-AllFixtures every cleanable fixture in tests/fixtures/word and tests/fixtures/edytor exports to PDF with zero Guard 1 refusals', async () => {
  const dirs = [
    { label: 'word', dir: WORD_FIXTURES },
    { label: 'edytor', dir: EDYTOR_FIXTURES },
  ];
  let cleanableCount = 0;
  const blockedFixtures: string[] = [];

  for (const { label, dir } of dirs) {
    const files = (await fs.readdir(dir)).filter((f) => f.endsWith('.docx')).sort();
    for (const file of files) {
      const rawBytes = new Uint8Array(await fs.readFile(path.join(dir, file)));
      const zip = await JSZip.loadAsync(rawBytes);
      const authors = new Set<string>();
      for (const name of Object.keys(zip.files)) {
        if (!name.endsWith('.xml')) continue;
        const xml = await zip.file(name)!.async('string');
        for (const m of xml.matchAll(/w:author="([^"]*)"/g)) {
          authors.add(m[1]);
        }
      }

      let cleanBytes: Uint8Array;
      try {
        cleanBytes = await cleanDocxParts(rawBytes, authors, 'r.pr. Anna Nowak');
      } catch {
        blockedFixtures.push(`${label}/${file}`);
        continue;
      }

      cleanableCount += 1;
      const first = await exportCleanDocxToPdf(cleanBytes, { timestamp: FIXED_TIMESTAMP });
      if (!first.ok) {
        assert.notEqual(
          first.code,
          'incomplete_text',
          `${label}/${file} must NOT fail Guard 1, got: ${first.reason}`,
        );
        assert.ok(
          'warningFingerprint' in first && typeof first.warningFingerprint === 'string',
          `${label}/${file} unexpected refusal: ${first.code} — ${first.reason}`,
        );
        const confirmed = await exportCleanDocxToPdf(cleanBytes, {
          timestamp: FIXED_TIMESTAMP,
          confirmWarningsFingerprint: first.warningFingerprint,
        });
        assert.equal(confirmed.ok, true, `${label}/${file} confirmed retry must succeed`);
      }
    }
  }

  assert.equal(cleanableCount, 13, 'expected all 13 cleanable fixtures across word/ and edytor/');
  assert.deepEqual(blockedFixtures, ['word/zmiany-sledzone-oxpt.docx']);
});

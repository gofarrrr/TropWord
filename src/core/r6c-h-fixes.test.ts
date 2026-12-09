import assert from 'node:assert/strict';
import test from 'node:test';
import JSZip from 'jszip';
import { exportCleanDocxToPdf, verifyPdfExport } from './export-pdf';

const FIXED_TIMESTAMP = '2026-12-08T12:00:00Z';

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const P = (t: string) => `<w:p><w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r></w:p>`;
const BR = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const FILL = (n: number, tag = 'F') =>
  Array.from({ length: n }, (_, i) => P(`${tag}${i} Akapit wypełniający numer ${i} z unikalną treścią do testów strażnika.`)).join('');

interface SectionSpec {
  body: string;
  refs?: Array<['header' | 'footer', 'default' | 'first' | 'even', string]>;
  titlePg?: boolean;
  pgNumStart?: number;
  continuous?: boolean;
}

async function buildSectionsDocx(
  sections: SectionSpec[],
  parts: Record<string, string>,
  settingsInner = '',
): Promise<Uint8Array> {
  const zip = new JSZip();
  const ov: string[] = [];
  const rels: string[] = [];

  for (const [name, inner] of Object.entries(parts)) {
    const isFooter = name.startsWith('footer') || name.startsWith('f');
    ov.push(
      `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${isFooter ? 'footer' : 'header'}+xml"/>`,
    );
    rels.push(
      `<Relationship Id="r_${name}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${isFooter ? 'footer' : 'header'}" Target="${name}.xml"/>`,
    );
    zip.file(
      `word/${name}.xml`,
      `<?xml version="1.0" encoding="UTF-8"?><w:${isFooter ? 'ftr' : 'hdr'} ${NS}>${inner}</w:${isFooter ? 'ftr' : 'hdr'}>`,
    );
  }

  if (settingsInner) {
    ov.push(
      '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
    );
    rels.push(
      '<Relationship Id="r_settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
    );
    zip.file('word/settings.xml', `<?xml version="1.0" encoding="UTF-8"?><w:settings ${NS}>${settingsInner}</w:settings>`);
  }

  const sectPrXml = (s: SectionSpec) =>
    `<w:sectPr>${(s.refs ?? []).map(([k, t, p]) => `<w:${k}Reference w:type="${t}" r:id="r_${p}"/>`).join('')}` +
    `${s.continuous ? '<w:type w:val="continuous"/>' : ''}` +
    `<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>` +
    `${s.pgNumStart !== undefined ? `<w:pgNumType w:start="${s.pgNumStart}"/>` : ''}` +
    `${s.titlePg ? '<w:titlePg/>' : ''}</w:sectPr>`;

  let bodyXml = '';
  sections.forEach((s, i) => {
    if (i < sections.length - 1) bodyXml += s.body + `<w:p><w:pPr>${sectPrXml(s)}</w:pPr></w:p>`;
    else bodyXml += s.body + sectPrXml(s);
  });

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
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body>${bodyXml}</w:body></w:document>`);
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

test('R6c-H1 (g2 x) uncertain section with all pages mapped refuses blank even header (H1) and blank even footer (H2) while controls (H0) stay ok', async () => {
  const s0: SectionSpec = {
    body: FILL(3) + P('Tak') + BR + FILL(3, 'K'),
    refs: [
      ['header', 'default', 'h0'],
      ['header', 'even', 'h0e'],
    ],
  };
  const s1: SectionSpec = {
    body: P('Tak'),
    continuous: true,
  };
  const makeS2 = (pgNumStart?: number): SectionSpec => ({
    body: P('Tytuł S2') + FILL(3, 'M') + BR + FILL(3, 'N') + BR + FILL(3, 'O') + BR + FILL(2, 'Q'),
    ...(pgNumStart !== undefined ? { pgNumStart } : {}),
    refs: [
      ['header', 'default', 'h2'],
      ['header', 'even', 'h2e'],
      ['footer', 'default', 'f2'],
      ['footer', 'even', 'f2e'],
    ],
  });
  const makeParts = (h2e: string, f2e = P('Stopka S2 parzysta')) => ({
    h0: P('S0 nieparzysta'),
    h0e: P('S0 parzysta'),
    h2: P('S2 nieparzysta'),
    h2e,
    f2: P('Stopka S2 nieparzysta'),
    f2e,
  });

  for (const st of [undefined, 1]) {
    const fullDocx = await buildSectionsDocx([s0, s1, makeS2(st)], makeParts(P('S2 parzysta')), '<w:evenAndOddHeaders/>');

    // H0: control must pass ok=true
    const ctlRes = await exportCleanDocxToPdf(fullDocx, { timestamp: FIXED_TIMESTAMP });
    assert.equal(
      ctlRes.ok,
      true,
      `H0 control st=${st}: expected ok=true, got ${!ctlRes.ok ? `${ctlRes.code}: ${ctlRes.reason}` : 'ok'}`,
    );

    // H1: s2 even header blank in PDF -> must refuse quoting „S2 parzysta”
    const h1LossyDocx = await buildSectionsDocx([s0, s1, makeS2(st)], makeParts('<w:p/>'), '<w:evenAndOddHeaders/>');
    const h1Check = await verifyPdfExport(fullDocx, await renderPdfBytes(h1LossyDocx), { unencodable: [], unsupported: [] });
    assert.equal(h1Check.ok, false, `H1 blank even header st=${st} must be refused`);
    assert.equal(h1Check.code, 'incomplete_text');
    assert.equal(
      h1Check.reason,
      'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („S2 parzysta”). Plik PDF nie został zapisany.',
    );

    // H2: s2 even footer blank in PDF -> must refuse quoting „Stopka S2 parzysta”
    const h2LossyDocx = await buildSectionsDocx(
      [s0, s1, makeS2(st)],
      makeParts(P('S2 parzysta'), '<w:p/>'),
      '<w:evenAndOddHeaders/>',
    );
    const h2Check = await verifyPdfExport(fullDocx, await renderPdfBytes(h2LossyDocx), { unencodable: [], unsupported: [] });
    assert.equal(h2Check.ok, false, `H2 blank even footer st=${st} must be refused`);
    assert.equal(h2Check.code, 'incomplete_text');
    assert.equal(
      h2Check.reason,
      'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („Stopka S2 parzysta”). Plik PDF nie został zapisany.',
    );
  }
});

test('R6c-H2 uncertain titlePg section with all pages mapped requires first, default, and even headers', async () => {
  const s0: SectionSpec = {
    body: FILL(3) + P('Tak'),
    refs: [
      ['header', 'default', 'h0'],
      ['header', 'even', 'h0e'],
    ],
  };
  const s1: SectionSpec = { body: P('Tak'), continuous: true };
  const s2: SectionSpec = {
    body: P('Tytuł S2') + FILL(3, 'M') + BR + FILL(3, 'N') + BR + FILL(3, 'O'),
    titlePg: true,
    refs: [
      ['header', 'first', 'h2f'],
      ['header', 'default', 'h2'],
      ['header', 'even', 'h2e'],
    ],
  };
  const makeParts = (h2f: string, h2: string, h2e: string) => ({
    h0: P('S0 nieparzysta'),
    h0e: P('S0 parzysta'),
    h2f,
    h2,
    h2e,
  });

  const fullDocx = await buildSectionsDocx(
    [s0, s1, s2],
    makeParts(P('S2 pierwsza'), P('S2 nieparzysta'), P('S2 parzysta')),
    '<w:evenAndOddHeaders/>',
  );
  const ctlRes = await exportCleanDocxToPdf(fullDocx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(ctlRes.ok, true, `titlePg uncertain control: got ${!ctlRes.ok ? `${ctlRes.code}: ${ctlRes.reason}` : 'ok'}`);

  for (const [label, parts, quote] of [
    ['first', makeParts('<w:p/>', P('S2 nieparzysta'), P('S2 parzysta')), 'S2 pierwsza'],
    ['default', makeParts(P('S2 pierwsza'), '<w:p/>', P('S2 parzysta')), 'S2 nieparzysta'],
    ['even', makeParts(P('S2 pierwsza'), P('S2 nieparzysta'), '<w:p/>'), 'S2 parzysta'],
  ] as const) {
    const lossyDocx = await buildSectionsDocx([s0, s1, s2], parts, '<w:evenAndOddHeaders/>');
    const check = await verifyPdfExport(fullDocx, await renderPdfBytes(lossyDocx), { unencodable: [], unsupported: [] });
    assert.equal(check.ok, false, `blank ${label} header in uncertain titlePg section must be refused`);
    assert.equal(check.code, 'incomplete_text');
    assert.equal(
      check.reason,
      `Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („${quote}”). Plik PDF nie został zapisany.`,
    );
  }
});

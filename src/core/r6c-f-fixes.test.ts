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
    const isFooter = name.startsWith('footer');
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

test('R6c-F1 (e2 x P1x) titlePg + evenAndOddHeaders + pgNumType start=0, 1, 2 all export ok', async () => {
  for (const start of [0, 1, 2]) {
    const docx = await buildSectionsDocx(
      [
        {
          body: FILL(3) + BR + FILL(3, 'G') + BR + FILL(2, 'H') + BR + FILL(2, 'I'),
          titlePg: true,
          pgNumStart: start,
          refs: [
            ['header', 'first', 'header0'],
            ['header', 'default', 'header1'],
            ['header', 'even', 'header2'],
            ['footer', 'default', 'footer1'],
            ['footer', 'even', 'footer2'],
          ],
        },
      ],
      {
        header0: P('Okładka'),
        header1: P('Nagłówek nieparzysty'),
        header2: P('Nagłówek parzysty'),
        footer1: P('Stopka nieparzysta'),
        footer2: P('Stopka parzysta'),
      },
      '<w:evenAndOddHeaders/>',
    );
    const res = await exportCleanDocxToPdf(docx, { timestamp: FIXED_TIMESTAMP });
    assert.equal(res.ok, true, `P1x start=${start}: expected ok=true, got ${!res.ok ? `${res.code}: ${res.reason}` : 'ok'}`);
    assert.equal(res.pageCount, 4);
  }
});

test('R6c-F2 (e1 a P1/P1b + dropped even header) evenAndOddHeaders with pgNumType start=2 exports ok and still refuses drops', async () => {
  const makeEo = (body: string, includeEvenHeader = true) =>
    buildSectionsDocx(
      [
        {
          body,
          pgNumStart: 2,
          refs: includeEvenHeader
            ? [
                ['header', 'default', 'header1'],
                ['header', 'even', 'header2'],
              ]
            : [['header', 'default', 'header1']],
        },
      ],
      includeEvenHeader
        ? { header1: P('Nagłówek nieparzysty'), header2: P('Nagłówek parzysty') }
        : { header1: P('Nagłówek nieparzysty') },
      '<w:evenAndOddHeaders/>',
    );

  // P1: control (3 pages: displayed 2=even, 3=odd, 4=even)
  const p1Docx = await makeEo(FILL(3) + BR + FILL(3, 'G') + BR + FILL(2, 'H'));
  const p1Res = await exportCleanDocxToPdf(p1Docx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(p1Res.ok, true, `P1 start=2: expected ok=true, got ${!p1Res.ok ? `${p1Res.code}: ${p1Res.reason}` : 'ok'}`);
  assert.equal(p1Res.pageCount, 3);

  // P1b: body paragraph matching even header on page 1 dropped -> must refuse quoting „Nagłówek parzysty”
  const p1bFull = await makeEo(P('Nagłówek parzysty') + FILL(3) + BR + FILL(3, 'G') + BR + FILL(2, 'H'));
  const p1bCheck = await verifyPdfExport(p1bFull, p1Res.bytes, { unencodable: [], unsupported: [] });
  assert.equal(p1bCheck.ok, false);
  assert.equal(p1bCheck.code, 'incomplete_text');
  assert.equal(
    p1bCheck.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („Nagłówek parzysty”). Plik PDF nie został zapisany.',
  );

  // Dropped even header itself with start=2 -> must refuse quoting „Nagłówek parzysty”
  const noEvenPdf = await renderPdfBytes(await makeEo(FILL(3) + BR + FILL(3, 'G') + BR + FILL(2, 'H'), false));
  const droppedEvenCheck = await verifyPdfExport(p1Docx, noEvenPdf, { unencodable: [], unsupported: [] });
  assert.equal(droppedEvenCheck.ok, false);
  assert.equal(droppedEvenCheck.code, 'incomplete_text');
  assert.equal(
    droppedEvenCheck.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („Nagłówek parzysty”). Plik PDF nie został zapisany.',
  );
});

test('R6c-F3 multi-section without pgNumType start continues previous section displayed numbering and honours titlePg on physical first page', async () => {
  // Section 0: start=2, 2 pages -> displayed 2 (even), 3 (odd)
  // Section 1: NO start (continues -> 4, 5, 6), titlePg -> physical page 1 of s1 (displayed 4) gets first header,
  //            physical page 2 of s1 (displayed 5) gets default (odd) header,
  //            physical page 3 of s1 (displayed 6) gets even header.
  const makeMulti = (s1EvenXml: string) =>
    buildSectionsDocx(
      [
        {
          body: FILL(3, 'A') + BR + FILL(3, 'B'),
          pgNumStart: 2,
          refs: [
            ['header', 'default', 'header1'],
            ['header', 'even', 'header2'],
          ],
        },
        {
          body: FILL(3, 'C') + BR + FILL(3, 'D') + BR + FILL(3, 'E'),
          titlePg: true,
          refs: [
            ['header', 'first', 'header3'],
            ['header', 'default', 'header4'],
            ['header', 'even', 'header5'],
          ],
        },
      ],
      {
        header1: P('Sekcja 1 nieparzysty'),
        header2: P('Sekcja 1 parzysty'),
        header3: P('Sekcja 2 pierwsza strona'),
        header4: P('Sekcja 2 nieparzysty'),
        header5: s1EvenXml,
      },
      '<w:evenAndOddHeaders/>',
    );

  const fullDocx = await makeMulti(P('Sekcja 2 parzysty'));
  const fullRes = await exportCleanDocxToPdf(fullDocx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(fullRes.ok, true, `Multi-section continuation: expected ok=true, got ${!fullRes.ok ? `${fullRes.code}: ${fullRes.reason}` : 'ok'}`);
  assert.equal(fullRes.pageCount, 5);

  // Dropped section-2 even header (displayed page 6) must still be refused
  const emptyS1EvenDocx = await makeMulti('<w:p/>');
  const droppedCheck = await verifyPdfExport(fullDocx, await renderPdfBytes(emptyS1EvenDocx), { unencodable: [], unsupported: [] });
  assert.equal(droppedCheck.ok, false);
  assert.equal(droppedCheck.code, 'incomplete_text');
  assert.equal(
    droppedCheck.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („Sekcja 2 parzysty”). Plik PDF nie został zapisany.',
  );
});

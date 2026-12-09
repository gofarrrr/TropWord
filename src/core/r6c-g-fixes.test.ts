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

const LONG_PARA = P(Array.from({ length: 260 }, (_, i) => `L zdanie numer ${i} bez powtórzeń`).join(' ') + '.');

function buildQ2Docx(firstBlock: string, start?: number, midExtra = ''): Promise<Uint8Array> {
  const s0: SectionSpec = {
    body: FILL(3) + BR + FILL(3, 'K'),
    refs: [
      ['header', 'default', 'h0'],
      ['header', 'even', 'h0e'],
    ],
  };
  const s1: SectionSpec = {
    body: firstBlock + midExtra + FILL(3, 'G') + BR + FILL(3, 'H') + BR + FILL(3, 'I'),
    ...(start !== undefined ? { pgNumStart: start } : {}),
    refs: [
      ['header', 'default', 'h1'],
      ['header', 'even', 'h1e'],
    ],
  };
  return buildSectionsDocx(
    [s0, s1],
    {
      h0: P('S0 nieparzysta'),
      h0e: P('S0 parzysta'),
      h1: P('S1 nieparzysta'),
      h1e: P('S1 parzysta'),
    },
    '<w:evenAndOddHeaders/>',
  );
}

test('R6c-G1 (f1 q2) multi-section with unmapped section-1 page 1 exports ok for start=undefined, 1, 2 (and controls stay ok)', async () => {
  for (const start of [undefined, 1, 2]) {
    const ctrlDocx = await buildQ2Docx(P('Tytuł sekcji drugiej'), start);
    const ctrlRes = await exportCleanDocxToPdf(ctrlDocx, { timestamp: FIXED_TIMESTAMP });
    assert.equal(
      ctrlRes.ok,
      true,
      `Q2 control start=${start}: expected ok=true, got ${!ctrlRes.ok ? `${ctrlRes.code}: ${ctrlRes.reason}` : 'ok'}`,
    );

    const unmappedDocx = await buildQ2Docx(LONG_PARA, start);
    const unmappedRes = await exportCleanDocxToPdf(unmappedDocx, { timestamp: FIXED_TIMESTAMP });
    assert.equal(
      unmappedRes.ok,
      true,
      `Q2 unmapped s1 p1 start=${start}: expected ok=true, got ${!unmappedRes.ok ? `${unmappedRes.code}: ${unmappedRes.reason}` : 'ok'}`,
    );
  }
});

test('R6c-G2 uncertain multi-section layout still refuses a dropped body paragraph equal to header text', async () => {
  for (const [start, headerText] of [
    [1, 'S1 nieparzysta'],
    [1, 'S1 parzysta'],
    [2, 'S1 nieparzysta'],
    [2, 'S1 parzysta'],
  ] as const) {
    const fullDocx = await buildQ2Docx(LONG_PARA, start, P(headerText));
    const lossyDocx = await buildQ2Docx(LONG_PARA, start, '');
    const fullCtl = await exportCleanDocxToPdf(fullDocx, { timestamp: FIXED_TIMESTAMP });
    assert.equal(
      fullCtl.ok,
      true,
      `Q2 uncertain control start=${start} body=="${headerText}": expected ok=true, got ${!fullCtl.ok ? `${fullCtl.code}: ${fullCtl.reason}` : 'ok'}`,
    );

    const lossyPdf = await renderPdfBytes(lossyDocx);
    const check = await verifyPdfExport(fullDocx, lossyPdf, { unencodable: [], unsupported: [] });
    assert.equal(check.ok, false, `start=${start} dropped body "${headerText}" must be refused`);
    assert.equal(check.code, 'incomplete_text');
    assert.equal(
      check.reason,
      `Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („${headerText}”). Plik PDF nie został zapisany.`,
    );
  }
});

test('R6c-G3 (f1 q1) all 12 even/odd start=0/1/2 titlePg=false/true cases plus Q1b/Q1c stay intact', async () => {
  const body = FILL(3) + BR + FILL(3, 'G') + BR + FILL(2, 'H') + BR + FILL(2, 'I');
  for (const titlePg of [false, true]) {
    for (const start of [0, 1, 2]) {
      const makeDocx = (includeEven: boolean) =>
        buildSectionsDocx(
          [
            {
              body,
              titlePg,
              pgNumStart: start,
              refs: [
                ...(titlePg ? ([['header', 'first', 'header0']] as Array<['header', 'first', string]>) : []),
                ['header', 'default', 'header1'],
                ...(includeEven ? ([['header', 'even', 'header2']] as Array<['header', 'even', string]>) : []),
              ],
            },
          ],
          {
            ...(titlePg ? { header0: P('Okładka') } : {}),
            header1: P('Nagłówek nieparzysty'),
            ...(includeEven ? { header2: P('Nagłówek parzysty') } : {}),
          },
          '<w:evenAndOddHeaders/>',
        );

      const full = await makeDocx(true);
      const lossy = await makeDocx(false);

      const ctlRes = await exportCleanDocxToPdf(full, { timestamp: FIXED_TIMESTAMP });
      assert.equal(
        ctlRes.ok,
        true,
        `Q1 ctl titlePg=${titlePg} start=${start}: expected ok=true, got ${!ctlRes.ok ? `${ctlRes.code}: ${ctlRes.reason}` : 'ok'}`,
      );

      const dropCheck = await verifyPdfExport(full, await renderPdfBytes(lossy), { unencodable: [], unsupported: [] });
      assert.equal(dropCheck.ok, false, `Q1 dropped even header titlePg=${titlePg} start=${start} must refuse`);
      assert.equal(dropCheck.code, 'incomplete_text');
      assert.equal(
        dropCheck.reason,
        'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („Nagłówek parzysty”). Plik PDF nie został zapisany.',
      );
    }
  }

  // Q1b / Q1c: start=0 body paragraph equal to odd/even header on page 2 dropped
  const makeStart0 = (extra: string) =>
    buildSectionsDocx(
      [
        {
          body: FILL(3) + BR + extra + FILL(3, 'G') + BR + FILL(2, 'H'),
          pgNumStart: 0,
          refs: [
            ['header', 'default', 'header1'],
            ['header', 'even', 'header2'],
          ],
        },
      ],
      { header1: P('Nagłówek nieparzysty'), header2: P('Nagłówek parzysty') },
      '<w:evenAndOddHeaders/>',
    );
  const basePdf = await renderPdfBytes(await makeStart0(''));
  for (const droppedText of ['Nagłówek nieparzysty', 'Nagłówek parzysty']) {
    const check = await verifyPdfExport(await makeStart0(P(droppedText)), basePdf, { unencodable: [], unsupported: [] });
    assert.equal(check.ok, false);
    assert.equal(check.code, 'incomplete_text');
    assert.equal(
      check.reason,
      `Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („${droppedText}”). Plik PDF nie został zapisany.`,
    );
  }
});

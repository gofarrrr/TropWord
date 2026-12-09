/**
 * R4h D8: zmiany formatowania sledzone (w:rPrChange, w:pPrChange, ...) prawnika i Asystenta, ktore eksport czysty przyjmuje,
 * dostaja wpisy w dzienniku razem ze zwyklymi zmianami: po jednym wpisie zbiorczym na autora z liczba i identyfikatorami.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, LAWYER, fixtureBytes, loadParts, openCase, partText } from './helpers';

const NAME = 'mec. Anna Nowak';

async function withFormattingRevisions(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  const xml = await zip.file('word/document.xml')!.async('string');
  const revision = (id: number, author: string, kind: 'rPrChange' | 'pPrChange') => kind === 'rPrChange'
    ? `<w:r><w:rPr><w:b/><w:rPrChange w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>Pogrubione</w:t></w:r>`
    : '';
  const paragraphChange = (id: number, author: string) => `<w:pPrChange w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z"><w:pPr/></w:pPrChange>`;
  let next = xml.replace('</w:p>', `${revision(960, 'Asystent', 'rPrChange')}${revision(961, LAWYER, 'rPrChange')}</w:p>`);
  // The change of the paragraph properties is the last child of the first paragraph's w:pPr.
  const withParagraph = next.replace('<w:jc w:val="center"/><w:rPr></w:rPr></w:pPr>', `<w:jc w:val="center"/><w:rPr></w:rPr>${paragraphChange(962, 'Asystent')}</w:pPr>`);
  assert.notEqual(withParagraph, next, 'the paragraph revision is injected');
  next = withParagraph;
  assert.notEqual(next, xml);
  zip.file('word/document.xml', next);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

for (const engine of ENGINES) {
  test(`[${engine}] R4h D8 formatting revisions of the lawyer and the assistant accepted by the clean export are in the per-author journal entries`, async (t) => {
    const c = await openCase(engine, 'umowa-lo', undefined, await withFormattingRevisions());
    t.after(c.cleanup);
    const before = c.hub.getDecisionLog(c.docId).length;
    const out = await c.hub.exportForClient(c.docId, 'clean', NAME);
    // What the journal says was accepted is gone from the file.
    assert.equal(/PrChange/.test(partText(await loadParts(fs.readFileSync(out.outputPath)), 'word/document.xml')), false, 'no formatting revision is left in the clean file');
    const entries = c.hub.getDecisionLog(c.docId).slice(before).filter((entry) => entry.action === 'accept_all_by_author');
    const ids = entries.flatMap((entry) => entry.changeIds);
    assert.ok(ids.some((id) => /rPrChange.*960/.test(id)), `the character formatting revision of the assistant is journaled: ${JSON.stringify(entries)}`);
    assert.ok(ids.some((id) => /pPrChange.*962/.test(id)), `the paragraph formatting revision of the assistant is journaled: ${JSON.stringify(ids)}`);
    assert.ok(ids.some((id) => /rPrChange.*961/.test(id)), 'the formatting revision of the lawyer is journaled');
    for (const entry of entries) {
      assert.equal(entry.count, entry.changeIds.length, 'the count is the number of ids');
      assert.equal((entry as unknown as { context?: string }).context, 'clean_export');
    }
    assert.deepEqual(entries.map((entry) => entry.targetAuthor).sort(), ['Asystent', LAWYER].sort(), 'one entry per author');
  });
}

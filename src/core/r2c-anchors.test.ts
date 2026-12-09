/**
 * R2c (findings 1 and 8b): an insertion lands right after the anchor it names. A paragraph with only a tab and an
 * empty paragraph both read as empty, yet each anchor stays on its own paragraph; insertion after a table works.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { call, ENGINES, fixtureBytes, inspect, LAWYER, openCase, reopenCase } from '../../tests/acceptance/helpers';

/** umowa-lo with a tab-only paragraph and an empty paragraph in front of the title (synthetic). */
async function tabThenEmpty(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace(/<w:body>/, '<w:body><w:p><w:r><w:tab/></w:r></w:p><w:p/>'));
  return zip.generateAsync({ type: 'nodebuffer' });
}

for (const engine of ENGINES) {
  test(`R2c ${engine} (finding 1): insertion after a tab-only paragraph lands after it, not after the next empty one`, async (t) => {
    const c = await openCase(engine, 'tab-pusty', LAWYER, await tabThenEmpty());
    t.after(c.cleanup);
    const before = (await inspect(c)).anchors.map((a) => a.visibleText);
    assert.deepEqual(before.slice(0, 3), ['', '', 'UMOWA O ŚWIADCZENIE USŁUG']);
    const answer = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'p_001', text: 'Nowy akapit.', reason: 'Test.' });
    assert.equal(answer.status, 'applied', answer.reason);
    const after = (await inspect(c)).anchors.map((a) => a.visibleText);
    assert.deepEqual(after.slice(0, 4), ['', 'Nowy akapit.', '', 'UMOWA O ŚWIADCZENIE USŁUG']);
    assert.deepEqual((await inspect(await reopenCase(c))).anchors.map((a) => a.visibleText).slice(0, 4), after.slice(0, 4));
  });

  test(`R2c ${engine} (finding 8b): insertion after a table lands right after the table`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchors = (await inspect(c)).anchors;
    const lastCell = anchors.filter((a) => a.anchorId.startsWith('tbl_0.')).at(-1)!;
    const next = anchors[anchors.indexOf(lastCell) + 1];
    const answer = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'tbl_0', text: 'Po tabeli.', reason: 'Test.' });
    assert.equal(answer.status, 'applied', answer.reason);
    const after = (await inspect(c)).anchors.map((a) => a.visibleText);
    const at = after.indexOf('Po tabeli.');
    assert.equal(after[at - 1], lastCell.visibleText, 'right after the last cell of the table');
    assert.equal(after[at + 1], next.visibleText, 'before the paragraph that followed the table');
  });
}

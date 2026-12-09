/**
 * R2d (S1): a literal match of oldText wins; a non-breaking space matches an ordinary one only when there is no
 * literal match, and occurrences are counted within the mode that was used.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { call, ENGINES, fixtureBytes, inspect, LAWYER, openCase } from '../../tests/acceptance/helpers';

async function netGross(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
  const xml = await zip.file('word/document.xml')!.async('string');
  const next = xml.replace('Umowę sporządzono w dwóch jednobrzmiących egzemplarzach.', 'Netto 1 000; brutto 1 000');
  assert.notEqual(next, xml);
  zip.file('word/document.xml', next);
  return zip.generateAsync({ type: 'nodebuffer' });
}

for (const engine of ENGINES) {
  test(`R2d ${engine} (S1): "1 000" occurrence 1 is the literal match (brutto), not the one with a non-breaking space`, async (t) => {
    const c = await openCase(engine, 'netto-brutto', LAWYER, await netGross());
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.startsWith('Netto'))!;
    const answer = await call(c, 'propose_edit', { anchorId: anchor.anchorId, oldText: '1 000', occurrence: 1, newText: '2 000', reason: 'Test.' });
    assert.equal(answer.status, 'applied', answer.reason);
    const after = (await inspect(c)).anchors.find((a) => a.anchorId === anchor.anchorId)!.visibleText;
    assert.equal(after, 'Netto 1 000; brutto 2 000');
  });
}

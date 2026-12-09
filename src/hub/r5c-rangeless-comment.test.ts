/**
 * R5b-6 (found by the R5b-C invariant, which counts every marker of a foreign comment): recenzja-lo has a comment of
 * Jan Kowalski with only a reference in the text (no range). Adding a comment elsewhere must not give that comment a
 * range (the old engine wrote one on the first paragraph, its fallback anchor). Checked on the saved working copy, on
 * both engines.
 */
import assert from 'node:assert/strict';
import test from 'node:test';
import JSZip from 'jszip';
import fs from 'node:fs';
import { call, ENGINES, openCase } from '../../tests/acceptance/helpers';

const markers = (xml: string, id: string) =>
  (xml.match(new RegExp(`<w:comment(?:RangeStart|RangeEnd|Reference)\\b[^>]*w:id=["']${id}["'][^>]*>`, 'g')) ?? []).map((tag) => tag.replace(/\s.*/, ''));

for (const engine of ENGINES) {
  test(`[${engine}] R5b-6 a comment elsewhere does not give a foreign comment without a range in the text a range`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const original = await (await JSZip.loadAsync(c.original)).file('word/document.xml')!.async('string');
    assert.deepEqual(markers(original, '1'), ['<w:commentReference'], 'the fixture: comment 1 has only a reference');
    const answer = await call(c, 'propose_comment', { anchorId: 'p_002', quote: 'Strony', body: 'Nowa uwaga.' });
    assert.equal(answer.status, 'applied', answer.reason);
    const saved = await (await JSZip.loadAsync(fs.readFileSync(c.workingPath))).file('word/document.xml')!.async('string');
    assert.deepEqual(markers(saved, '1'), ['<w:commentReference'], 'comment 1 still has only its reference');
  });
}

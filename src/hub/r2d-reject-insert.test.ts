/**
 * R2d (S3): rejecting an inserted paragraph removes the whole paragraph, its mark included: no empty paragraph and
 * no assistant insertion left in the paragraph mark's run properties.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { call, ENGINES, inspect, openCase, reopenCase } from '../../tests/acceptance/helpers';

for (const engine of ENGINES) {
  for (const after of ['tbl_0', 'p_003']) {
    test(`R2d ${engine} (S3): rejecting a paragraph inserted after ${after} leaves no empty paragraph`, async (t) => {
      const c = await openCase(engine, 'umowa-lo');
      t.after(c.cleanup);
      const before = (await inspect(c)).anchors.map((a) => a.visibleText);
      const insert = await call(c, 'propose_insert_paragraph', { afterAnchorId: after, text: 'Nowy akapit.', reason: 'Test.' });
      assert.equal(insert.status, 'applied', insert.reason);
      const { result } = await c.hub.resolveChange(c.docId, insert.changeId!, 'reject');
      assert.equal(result.status, 'applied', result.reason);
      assert.deepEqual((await inspect(c)).anchors.map((a) => a.visibleText), before, 'memory: the paragraphs as before');
      assert.deepEqual((await inspect(await reopenCase(c))).anchors.map((a) => a.visibleText), before, 'file: the paragraphs as before');
      const xml = await (await JSZip.loadAsync(fs.readFileSync(c.workingPath))).file('word/document.xml')!.async('string');
      assert.equal(/<w:ins\b[^>]*w:author="Asystent"/.test(xml), false, 'no assistant insertion is left');
    });
  }
}

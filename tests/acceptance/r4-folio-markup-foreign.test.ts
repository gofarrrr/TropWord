/**
 * R4: wersja ze sledzonymi zmianami pliku z cudzymi zmianami tez nie niesie sladu folio, a cudze zmiany zostaja.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { ENGINES, call, inspect, occurrenceOf, openCase } from './helpers';
import { traceCount, zipTexts } from './r4-helpers';

for (const engine of ENGINES) {
  test(`[${engine}] R4 the redline of a file with changes of another author carries no folio trace, and the other author's changes survive`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const { anchors } = await inspect(c);
    const word = /[A-Za-zĄąĆćĘęŁłŃńÓóŚśŹźŻż]{5,}/;
    const target = anchors.find((anchor) => word.test(anchor.visibleText) && !anchor.hasTrackedChanges)!;
    const hit = word.exec(target.visibleText)!;
    const edit = await call(c, 'propose_edit', {
      anchorId: target.anchorId, ...occurrenceOf(target.visibleText, hit.index, hit[0].length), newText: 'zmieniony', reason: 'Zmiana testowa.',
    });
    assert.equal(edit.status, 'applied', edit.reason);
    const result = await c.hub.exportForClient(c.docId, 'redline', 'r.pr. Jan Kowalski');
    const exported = await zipTexts(new Uint8Array(fs.readFileSync(result.outputPath)));
    assert.equal(traceCount(exported), 0);
    assert.match(exported.get('word/document.xml')!, /w:author="Jan Kowalski"/);
  });
}

/**
 * Measurement for R2 (part of T-30, run on demand): the time of one lawyer decision (reject of an assistant
 * proposal, through the hub: engine, scope guard, foreign-change guard, verified save, case file) on p3000-lo
 * (FX-7: 3000 paragraphs, 300 open changes of Jan Kowalski). The 300 foreign changes must stay canonically equal.
 * Runs only with LEXDOCX_PERF=1 (it takes minutes on the old engine); prints the numbers.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { performance } from 'node:perf_hooks';
import { extractRawRevisionElements } from '../../src/core/canon-xml';
import { canonicalForeignXml } from '../../src/core/foreign-invariant';
import { ENGINES, call, inspect, loadParts, openCase, partText } from './helpers';

const enabled = process.env.LEXDOCX_PERF === '1';

for (const engine of ENGINES) {
  test(`[${engine}] decision time with 300 foreign changes (p3000-lo)`, { skip: enabled ? false : 'LEXDOCX_PERF=1 runs this measurement' }, async (t) => {
    const t0 = performance.now();
    const c = await openCase(engine, 'p3000-lo');
    t.after(c.cleanup);
    const opened = performance.now();
    const { anchors, trackedChanges } = await inspect(c);
    const foreignBefore = trackedChanges.filter((change) => change.author === 'Jan Kowalski').length;
    const target = anchors.find((anchor) => !anchor.hasTrackedChanges && /\w{5,}/.test(anchor.visibleText))!;
    const word = /\p{L}{5,}/u.exec(target.visibleText)![0];
    const proposed = await call(c, 'propose_edit', { anchorId: target.anchorId, oldText: word, occurrence: 1, newText: 'zmienione', reason: 'Pomiar.' });
    assert.equal(proposed.status, 'applied', proposed.reason);
    const afterProposal = performance.now();
    const { result } = await c.hub.resolveChange(c.docId, proposed.changeId!, 'reject');
    const decided = performance.now();
    assert.equal(result.status, 'applied', JSON.stringify(result));
    const canon = async (bytes: Buffer) => extractRawRevisionElements(partText(await loadParts(bytes), 'word/document.xml'), 'Jan Kowalski').map(canonicalForeignXml);
    assert.deepEqual(await canon(fs.readFileSync(c.workingPath)), await canon(c.original), 'the 300 foreign changes are canonically the same');
    console.log(`[perf ${engine}] foreign=${foreignBefore} open=${Math.round(opened - t0)}ms propose+save=${Math.round(afterProposal - opened)}ms decision(reject)+save=${Math.round(decided - afterProposal)}ms`);
  });
}

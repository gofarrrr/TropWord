/**
 * R2d (B1): a decision resolves exactly the revisions its proposal recorded, never another proposal with the same
 * author and date in the same paragraph.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { call, ENGINES, inspect, openCase, reopenCase } from '../../tests/acceptance/helpers';

for (const engine of ENGINES) {
  test(`R2d ${engine} (B1): rejecting one of two proposals made at the same moment leaves the other open`, async (t) => {
    t.mock.timers.enable({ apis: ['Date'], now: Date.parse('2026-12-03T10:00:00.000Z') });
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const first = await call(c, 'propose_edit', { anchorId: 'p_001', oldText: 'UMOWA', occurrence: 1, newText: 'KONTRAKT', reason: 'Test.' });
    const second = await call(c, 'propose_edit', { anchorId: 'p_001', oldText: 'USŁUG', occurrence: 1, newText: 'PRAC', reason: 'Test.' });
    assert.equal(first.status, 'applied', first.reason);
    assert.equal(second.status, 'applied', second.reason);
    const { result } = await c.hub.resolveChange(c.docId, first.changeId!, 'reject');
    assert.equal(result.status, 'applied', result.reason);
    const secondIds = [second.changeId, ...((second as { relatedChangeIds?: string[] }).relatedChangeIds ?? [])];
    assert.deepEqual((result.relatedChangeIds ?? []).filter((id) => secondIds.includes(id)), [], 'nothing of the second proposal');
    const after = await inspect(c);
    const open = after.trackedChanges.filter((change) => change.anchorId === 'p_001');
    assert.ok(open.some((change) => change.changeId === second.changeId), 'the second proposal is still open');
    assert.ok(open.every((change) => change.oldText !== 'UMOWA'), 'the first proposal is gone');
    const text = after.anchors.find((a) => a.anchorId === 'p_001')!.visibleText;
    assert.ok(text.startsWith('UMOWA'), text);
    assert.deepEqual((await inspect(await reopenCase(c))).trackedChanges.filter((ch) => ch.anchorId === 'p_001').length, open.length);
  });
}

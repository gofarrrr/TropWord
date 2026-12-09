/**
 * R3o S1: the hub's editor:release names the flush of its operation (the window ends only that operation's hold).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { ENGINES, call, inspect, openCase } from './helpers';

for (const engine of ENGINES) {
  test(`[${engine}] R3o S1: editor:release carries the flushId of its operation`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const target = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    const releases: unknown[] = [];
    const stop = c.hub.subscribe((event) => { if (event.docId === c.docId && event.type === 'editor:release') releases.push(event.payload); });
    t.after(stop);
    let n = 0;
    c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [], flushId: `op${++n}` }));
    assert.equal((await call(c, 'propose_edit', { anchorId: target.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'Test' })).status, 'applied');
    assert.equal((await call(c, 'propose_edit', { anchorId: target.anchorId, oldText: 'nie ma takiego', newText: 'x', reason: 'Test' })).status, 'rejected');
    assert.deepEqual(releases, [{ flushId: 'op1' }, { flushId: 'op2' }]);
  });
}

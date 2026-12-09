/**
 * R3c item 4: a window that has unsaved edits but cannot tell in which paragraphs answers the flush with
 * `unknown`; the hub then refuses the agent's operation on that document and the document does not change.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { UNKNOWN_EDITING_MESSAGE } from '../../src/hub/editor-sync';
import { ENGINES, call, inspect, openCase } from './helpers';

for (const engine of ENGINES) {
  test(`[${engine}] R3c a flush answered "unknown" refuses the agent's operation`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    const before = (await c.hub.getWorkingCopy(c.docId)).docRevision;
    c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [], unknown: true }));
    const answer = await call(c, 'propose_edit', { anchorId: anchor.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Test' });
    assert.equal(answer.status, 'rejected');
    assert.equal(answer.reason, UNKNOWN_EDITING_MESSAGE);
    assert.equal((await c.hub.getWorkingCopy(c.docId)).docRevision, before);
    c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [] }));
    const again = await call(c, 'propose_edit', { anchorId: anchor.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Test' });
    assert.equal(again.status, 'applied', again.reason);
  });
}

/**
 * R3l item 5 (hub side): the working copy names the SHA-256 of the window bytes that made its revision, so the window
 * recognizes its own late save even though the hub stores the bytes normalized. A revision made by the assistant
 * names none (so it is never taken for the window's).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { ENGINES, LAWYER, call, inspect, openCase } from './helpers';
import { windowEdit } from './window-sim';

for (const engine of ENGINES) {
  test(`[${engine}] R3l item 5: the working copy names the hash of the window bytes behind its revision`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchors = (await inspect(c)).anchors;
    const wc = await c.hub.getWorkingCopy(c.docId);
    assert.equal(wc.savedFrom, undefined, 'no window save made the opened revision');
    const sent = await windowEdit(wc.bytes, anchors.find((a) => a.visibleText.includes('Termin płatności'))!.anchorId, '14 dni', '21 dni', LAWYER);
    assert.equal((await c.hub.editorSave(c.docId, wc.docRevision, sent)).status, 'applied');
    const after = await c.hub.getWorkingCopy(c.docId);
    assert.equal(after.savedFrom, createHash('sha256').update(sent).digest('hex'));
    const agent = await call(c, 'propose_edit', { anchorId: anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'r' });
    assert.equal(agent.status, 'applied', agent.reason);
    assert.equal((await c.hub.getWorkingCopy(c.docId)).savedFrom, undefined, 'the assistant\'s revision names no window bytes');
  });
}

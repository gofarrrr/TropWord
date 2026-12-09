/**
 * R3n D3b (owner decision D3): the assistant gets a refusal for a propose_* operation in the paragraph that holds the
 * lawyer's caret. The window names its caret paragraph (paraId) in its answer to the hub's editor:flush, only while the
 * lawyer is active in it (an idle or closed window names none), so the report never outlives the window. Other
 * paragraphs stay open to the assistant (the document is not blocked).
 * D3a: after every propose_* the hub announces editor:release, so a window that holds typing for the operation ends the
 * hold also when the operation was refused (no new revision).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import type { EditorFlushAck } from '../../src/hub/editor-sync';
import { ENGINES, call, inspect, openCase } from './helpers';

const REPRO: { todo?: string } = {};

for (const engine of ENGINES) {
  test(`[${engine}] R3n D3b: propose_* in the lawyer's caret paragraph is refused; other paragraphs are not blocked`, REPRO, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchors = (await inspect(c)).anchors;
    const caret = anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    const other = anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    const { paraIds } = await c.hub.paraIdMap(c.docId);
    const caretParaId = paraIds[caret.anchorId];
    assert.ok(caretParaId, 'the caret paragraph has a paraId');
    c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [], caretParaIds: [caretParaId] }) as EditorFlushAck);
    const before = (await c.hub.getWorkingCopy(c.docId)).docRevision;

    const edit = await call(c, 'propose_edit', { anchorId: caret.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Test' });
    assert.equal(edit.status, 'rejected');
    assert.match(edit.reason ?? '', /kursor/);
    const comment = await call(c, 'propose_comment', { anchorId: caret.anchorId, quote: 'dwóch', body: 'Sprawdź liczbę egzemplarzy.' });
    assert.equal(comment.status, 'rejected');
    assert.match(comment.reason ?? '', /kursor/);
    const inserted = await call(c, 'propose_insert_paragraph', { afterAnchorId: caret.anchorId, text: 'Nowy akapit testowy.', reason: 'Test' });
    assert.equal(inserted.status, 'rejected');
    assert.match(inserted.reason ?? '', /kursor/);
    assert.equal((await c.hub.getWorkingCopy(c.docId)).docRevision, before, 'the document did not change');

    const elsewhere = await call(c, 'propose_edit', { anchorId: other.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'Test' });
    assert.equal(elsewhere.status, 'applied', elsewhere.reason);

    // The caret moved away (or the window went idle): the paragraph is open again.
    c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [] }));
    const later = await call(c, 'propose_edit', { anchorId: caret.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Test' });
    assert.equal(later.status, 'applied', later.reason);
  });

  test(`[${engine}] R3n D3a: the hub announces editor:release after every propose_* (applied or refused)`, REPRO, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchors = (await inspect(c)).anchors;
    const target = anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    const events: string[] = [];
    const stop = c.hub.subscribe((event) => { if (event.docId === c.docId) events.push(event.type); });
    t.after(stop);
    c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [] }));
    const applied = await call(c, 'propose_edit', { anchorId: target.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'Test' });
    assert.equal(applied.status, 'applied', applied.reason);
    const refused = await call(c, 'propose_edit', { anchorId: target.anchorId, oldText: 'nie ma takiego tekstu', newText: 'x', reason: 'Test' });
    assert.equal(refused.status, 'rejected');
    assert.equal(events.filter((type) => type === 'editor:release').length, 2, events.join(', '));
    assert.ok(events.lastIndexOf('doc:revision') < events.indexOf('editor:release', events.indexOf('doc:revision')), 'release after the revision');
  });
}

/**
 * R3i item 1 (Sol's review of R3h): the lawyer may add, change and remove tracked changes they authored themselves
 * (the editor's author) through the window, e.g. undo of a saved deletion. Changes of other authors (the assistant,
 * foreign authors) keep their identity: a save that removes one, or relabels one as the lawyer's, is still refused.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { decodeXmlBytes } from '../../src/core/xml-text';
import { ENGINES, LAWYER, call, inspect, openCase } from './helpers';
import { windowDecide, windowEdit } from './window-sim';

/** Reproduce commit: fails before the fix (reported as todo so the suite stays green). */
const REPRO: { todo?: string } = {};

for (const engine of ENGINES) {
  test(`[${engine}] R3i undo of the lawyer's own saved replacement (own deletion and insertion removed) is applied; the assistant's change stays`, REPRO, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchors = (await inspect(c)).anchors;
    const payment = anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    const copies = anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    const agent = await call(c, 'propose_edit', { anchorId: copies.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Trzy egzemplarze' });
    assert.equal(agent.status, 'applied', agent.reason);
    const assistantBefore = (await inspect(c)).trackedChanges.filter((change) => change.author !== LAWYER);
    let wc = await c.hub.getWorkingCopy(c.docId);
    const saved = await c.hub.editorSave(c.docId, wc.docRevision, await windowEdit(wc.bytes, payment.anchorId, '14 dni', '21 dni', LAWYER));
    assert.equal(saved.status, 'applied');
    const own = (await inspect(c)).trackedChanges.filter((change) => change.author === LAWYER);
    assert.ok(own.length > 0);
    wc = await c.hub.getWorkingCopy(c.docId);
    let undone = wc.bytes;
    for (const change of own) undone = await windowDecide(undone, change.changeId, 'reject', LAWYER);
    const answer = await c.hub.editorSave(c.docId, wc.docRevision, undone);
    assert.equal(answer.status, 'applied', 'reason' in answer ? answer.reason : '');
    const after = await inspect(c);
    assert.equal(after.trackedChanges.filter((change) => change.author === LAWYER).length, 0, 'the lawyer has no pending change');
    assert.deepEqual(
      after.trackedChanges.filter((change) => change.author !== LAWYER).map((change) => [change.author, change.kind, change.oldText, change.newText]),
      assistantBefore.map((change) => [change.author, change.kind, change.oldText, change.newText]),
      'the assistant\'s changes are unchanged',
    );
  });
}

for (const engine of ENGINES) {
  test(`[${engine}] R3i guard: a window save that relabels the assistant's change as the lawyer's is refused (it could then be removed as own)`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const copies = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    const agent = await call(c, 'propose_edit', { anchorId: copies.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Trzy egzemplarze' });
    assert.equal(agent.status, 'applied', agent.reason);
    const wc = await c.hub.getWorkingCopy(c.docId);
    const zip = await JSZip.loadAsync(wc.bytes);
    const xml = decodeXmlBytes(await zip.file('word/document.xml')!.async('uint8array'), false);
    const relabelled = xml.replace(/w:author="Asystent"/g, `w:author="${LAWYER}"`);
    assert.notEqual(relabelled, xml);
    zip.file('word/document.xml', relabelled);
    const relabelledBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const answer = await c.hub.editorSave(c.docId, wc.docRevision, relabelledBytes);
    assert.equal(answer.status, 'rejected');
    assert.ok('reason' in answer);
    assert.match(answer.reason, /Asystent/, 'the refusal names the assistant\'s changes');
    assert.ok((await inspect(c)).trackedChanges.some((change) => change.author === 'Asystent'), 'the assistant\'s change is still pending');
  });
}

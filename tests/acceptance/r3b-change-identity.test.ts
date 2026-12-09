/**
 * R3b items 4 and 7: the window's save keeps every pending tracked change with the same identity (author, kind,
 * text, paragraph w14:paraId, position in the text before changes, and for an inserted paragraph the paragraph
 * before it), unless the lawyer's own new typing in that paragraph changed it.
 * - R3i: a window save that rejects the lawyer's own pending replacement (undo) is applied: the lawyer's own tracked
 *   changes may be removed through the window (before R3i it was refused);
 * - a window save that moves an assistant's inserted paragraph elsewhere is refused;
 * - R3k D2 (owner decision): typing inside an assistant's insertion is saved as the lawyer's tracked insertion; the
 *   assistant's insertion stays, split into parts (before R3k it was refused).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { decodeXmlBytes } from '../../src/core/xml-text';
import { movedOrResolvedMessage } from '../../src/hub/editor-save-identity';
import { ENGINES, LAWYER, call, inspect, openCase } from './helpers';
import { windowDecide, windowEdit } from './window-sim';

async function mutateDocumentXml(bytes: Uint8Array, change: (xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const xml = decodeXmlBytes(await zip.file('word/document.xml')!.async('uint8array'), false);
  const next = change(xml);
  assert.notEqual(next, xml, 'the mutation changed the document');
  zip.file('word/document.xml', next);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

for (const engine of ENGINES) {
  test(`[${engine}] R3b/R3i a window save that rejects the lawyer's own pending replacement (the deleted text comes back) is applied`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    let wc = await c.hub.getWorkingCopy(c.docId);
    const saved = await c.hub.editorSave(c.docId, wc.docRevision, await windowEdit(wc.bytes, anchor.anchorId, '14 dni', '21 dni', LAWYER));
    assert.equal(saved.status, 'applied');
    const lawyerChanges = (await inspect(c)).trackedChanges.filter((change) => change.author === LAWYER);
    assert.ok(lawyerChanges.length > 0);
    wc = await c.hub.getWorkingCopy(c.docId);
    const rejected = await windowDecide(wc.bytes, lawyerChanges[0].changeId, 'reject', LAWYER);
    const answer = await c.hub.editorSave(c.docId, wc.docRevision, rejected);
    assert.equal(answer.status, 'applied', 'reason' in answer ? answer.reason : '');
    assert.ok((await inspect(c)).trackedChanges.filter((change) => change.author === LAWYER).length < lawyerChanges.length);
  });

  test(`[${engine}] R3b a window save that moves an assistant's inserted paragraph is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    const inserted = await call(c, 'propose_insert_paragraph', { afterAnchorId: anchor.anchorId, text: 'Klauzula Asystenta o odsetkach.', reason: 'Odsetki' });
    assert.equal(inserted.status, 'applied', inserted.reason);
    const wc = await c.hub.getWorkingCopy(c.docId);
    const moved = await mutateDocumentXml(wc.bytes, (xml) => {
      const at = xml.indexOf('odsetkach.'); // the old engine may write a no-break space after "o"
      const start = xml.lastIndexOf('<w:p ', at);
      const paragraph = xml.slice(start, xml.indexOf('</w:p>', at) + '</w:p>'.length);
      const without = xml.replace(paragraph, '');
      const end = without.lastIndexOf('<w:sectPr');
      return without.slice(0, end) + paragraph + without.slice(end);
    });
    const answer = await c.hub.editorSave(c.docId, wc.docRevision, moved);
    assert.equal(answer.status, 'rejected');
    assert.ok('reason' in answer);
    const count = Number(/liczba zmian: (\d+)/.exec(answer.reason)?.[1]);
    assert.equal(answer.reason, movedOrResolvedMessage(count, 'Asystent'));
  });

  test(`[${engine}] R3b/R3k D2 typing inside an assistant's insertion is saved (the lawyer's tracked insertion; the assistant's insertion stays, in parts)`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    const agent = await call(c, 'propose_edit', { anchorId: anchor.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Trzy egzemplarze' });
    assert.equal(agent.status, 'applied', agent.reason);
    const wc = await c.hub.getWorkingCopy(c.docId);
    // The lawyer types "X" in the middle of the assistant's "trzech": a lawyer insertion nested in it.
    const typed = await mutateDocumentXml(wc.bytes, (xml) => xml.replace(
      /(<w:ins\b[^>]*w:author="Asystent"[^>]*>)([\s\S]*?)<w:t([^>]*)>trzech<\/w:t>([\s\S]*?)<\/w:ins>/,
      (_m, open: string, before: string, tAttrs: string, after: string) =>
        `${open}${before}<w:t${tAttrs}>trz</w:t>${after}</w:ins><w:ins w:id="9901" w:author="${LAWYER}" w:date="2026-12-04T10:00:00Z"><w:r><w:t>X</w:t></w:r></w:ins>${open.replace(/w:id="\d+"/, 'w:id="9902"')}<w:r><w:t>ech</w:t></w:r></w:ins>`,
    ));
    const answer = await c.hub.editorSave(c.docId, wc.docRevision, typed);
    assert.equal(answer.status, 'applied', 'reason' in answer ? answer.reason : '');
    const changes = (await inspect(c)).trackedChanges;
    assert.ok(changes.some((change) => change.author === LAWYER && change.newText === 'X'), 'the lawyer\'s X is tracked');
    assert.equal(changes.filter((change) => change.author === 'Asystent').map((change) => change.newText).join(''), 'trzech', 'the assistant\'s insertion is kept in parts');
  });

  test(`[${engine}] R3b lawyer typing next to an assistant change in the same paragraph, and again in own insertion, is saved`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    const agent = await call(c, 'propose_edit', { anchorId: anchor.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Trzy egzemplarze' });
    assert.equal(agent.status, 'applied', agent.reason);
    let wc = await c.hub.getWorkingCopy(c.docId);
    const first = await c.hub.editorSave(c.docId, wc.docRevision, await windowEdit(wc.bytes, anchor.anchorId, 'egzemplarzach', 'kopiach', LAWYER));
    assert.equal(first.status, 'applied', 'reason' in first ? first.reason : '');
    wc = await c.hub.getWorkingCopy(c.docId);
    const second = await c.hub.editorSave(c.docId, wc.docRevision, await mutateDocumentXml(wc.bytes, (xml) => xml.replace('>kopiach<', '>kopiach papierowych<')));
    assert.equal(second.status, 'applied', 'reason' in second ? second.reason : '');
    assert.ok((await inspect(c)).trackedChanges.some((change) => change.author === 'Asystent'), 'the assistant change stays');
  });
}

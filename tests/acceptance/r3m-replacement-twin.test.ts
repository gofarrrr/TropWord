import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { decodeXmlBytes } from '../../src/core/xml-text';
import { ENGINES, LAWYER, call, inspect, openCase, type Case } from './helpers';
import { bodyDocument } from './proposal-model';

/**
 * R3m-4 (review of R3m item 1): an imported replacement of the assistant (no reason recorded) is listed under its
 * deletion's changeId, so the split of its insertion is found by text. A pending proposal with the same author and
 * text must not give its reason to the split parts: the save is refused (which change was split is unknown) or the
 * parts carry no reason. The twin keeps its own reason either way.
 */
const ASSISTANT = 'Asystent';
const DATE = '2026-01-01T00:00:00Z';
const TWIN_REASON = 'Powod blizniaka';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const ins = (id: number, author: string, text: string) => `<w:ins w:id="${id}" w:author="${author}" w:date="${DATE}">${run(text)}</w:ins>`;
const del = (id: number, author: string, text: string) =>
  `<w:del w:id="${id}" w:author="${author}" w:date="${DATE}"><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;

async function saveXml(c: Case, edit: (xml: string) => string) {
  const wc = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(wc.bytes);
  const xml = decodeXmlBytes(await zip.file('word/document.xml')!.async('uint8array'), false);
  const edited = edit(xml);
  assert.notEqual(edited, xml, 'the edit changed document.xml');
  zip.file('word/document.xml', edited);
  return c.hub.editorSave(c.docId, wc.docRevision, await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

for (const engine of ENGINES) {
  test(`[${engine}] R3m-4: splitting an imported replacement never takes the reason of a proposal with the same text`, async (t) => {
    const body = `<w:p>${run('Start ')}${del(1, ASSISTANT, 'Stary')}${ins(2, ASSISTANT, 'AlphaBeta')}${run(' koniec')}</w:p><w:p>${run('Drugi akapit')}</w:p>`;
    const c = await openCase(engine, 'r3m4', undefined, await bodyDocument(body));
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText === 'Drugi akapit')!;
    const proposal = await call(c, 'propose_insert_paragraph', { afterAnchorId: anchor.anchorId, text: 'AlphaBeta', reason: TWIN_REASON });
    assert.equal(proposal.status, 'applied', proposal.reason);
    const re = /(<w:ins w:id="2"[^>]*>)(<w:r><w:t xml:space="preserve">)AlphaBeta(<\/w:t><\/w:r><\/w:ins>)/;
    const saved = await saveXml(c, (xml) => xml.replace(re, (_whole, open: string, head: string, tail: string) =>
      `${open}${head}Alpha${tail}${ins(9901, LAWYER, 'X')}${open.replace('w:id="2"', 'w:id="9902"')}${head}Beta${tail}`));
    const changes = (await inspect(c)).trackedChanges as unknown as Array<{ author: string; newText: string; reason: string }>;
    const withTwinReason = changes.filter((change) => change.reason === TWIN_REASON);
    assert.equal(withTwinReason.length >= 1, true, 'the twin keeps its reason');
    assert.ok(withTwinReason.every((change) => change.newText === 'AlphaBeta' || change.newText === ''),
      `only the twin's own revisions carry its reason: ${JSON.stringify(withTwinReason.map((change) => change.newText))} (save: ${saved.status})`);
    if (saved.status === 'applied') {
      for (const part of changes.filter((change) => change.author === ASSISTANT && (change.newText === 'Alpha' || change.newText === 'Beta'))) {
        assert.equal(part.reason, '', `the imported part '${part.newText}' has no reason`);
      }
    } else {
      assert.match('reason' in saved ? String(saved.reason) : '', /jednoznacznie/);
    }
  });
}

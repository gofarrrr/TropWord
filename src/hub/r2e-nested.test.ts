/**
 * R2e (items 2 and 3): a proposal inside the still pending insertion of another proposal by the same author. Either
 * it is refused with a sentence, or every later decision leaves the text exactly as the decisions say.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { call, ENGINES, inspect, openCase, reopenCase } from '../../tests/acceptance/helpers';

const nested = (changeId: string, anchorId: string) =>
  `nie zastosowano: zakres nachodzi na wstawienie z nierozstrzygniętej propozycji ${changeId} tego samego autora (sprawdzono zakresy wstawień w tekście kotwicy ${anchorId}); najpierw przyjmij albo odrzuć tamtą propozycję.`;

for (const engine of ENGINES) {
  test(`R2e ${engine} (item 2): an edit inside a pending insertion, then rejecting the first proposal`, async (t) => {
    const c = await openCase(engine, 'a1-lo');
    t.after(c.cleanup);
    const original = (await inspect(c)).anchors.find((a) => a.anchorId === 'p_002')!.visibleText;
    const first = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'kasetce', occurrence: 1, newText: 'ABCDEF', reason: 'Test.' });
    assert.equal(first.status, 'applied', first.reason);
    const second = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'ABC', occurrence: 1, newText: 'ZZ', reason: 'Test.' });
    if (second.status === 'rejected') {
      const ids = [first.changeId!, ...((first as { relatedChangeIds?: string[] }).relatedChangeIds ?? [])];
      assert.ok(ids.some((id) => second.reason === nested(id, 'p_002')), second.reason);
    }
    const { result } = await c.hub.resolveChange(c.docId, first.changeId!, 'reject');
    assert.equal(result.status, 'applied', result.reason);
    if (second.status === 'applied') {
      const left = (await inspect(c)).trackedChanges.filter((change) => change.anchorId === 'p_002' && change.author === 'Asystent');
      for (const change of left) await c.hub.resolveChange(c.docId, change.changeId, 'reject');
    }
    const text = (await inspect(c)).anchors.find((a) => a.anchorId === 'p_002')!.visibleText;
    assert.equal(text, original, 'rejecting every proposal restores the paragraph');
  });

  test(`R2e ${engine} (item 3): an edit in a pending inserted paragraph, rejected after a reopen`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const insert = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'p_003', text: 'Nowy akapit.', reason: 'Test.' });
    assert.equal(insert.status, 'applied', insert.reason);
    const withInsert = (await inspect(c)).anchors.map((a) => a.visibleText);
    const edit = await call(c, 'propose_edit', { anchorId: insert.anchorId!, oldText: 'Nowy', occurrence: 1, newText: 'Stary', reason: 'Test.' });
    if (edit.status === 'rejected') {
      assert.equal(edit.reason, nested(insert.changeId!, insert.anchorId!));
      return;
    }
    const reopened = await reopenCase(c);
    const { result } = await reopened.hub.resolveChange(reopened.docId, edit.changeId!, 'reject');
    assert.equal(result.status, 'applied', result.reason);
    assert.deepEqual((await inspect(reopened)).anchors.map((a) => a.visibleText), withInsert, 'the inserted paragraph is back as proposed');
  });
}

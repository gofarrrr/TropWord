/**
 * R2f (item 1): two adjacent proposals in one paragraph. A decision on one of them resolves exactly the revisions it
 * made — never a revision of the other one, whatever ids the engine gave the revisions in between.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { call, ENGINES, inspect, openCase, reopenCase, type Case } from '../../tests/acceptance/helpers';

const text = async (c: Case) => (await inspect(c)).anchors.find((a) => a.anchorId === 'p_002')!.visibleText;

for (const engine of ENGINES) {
  for (const reopen of [false, true]) {
    for (const order of ['reject first, accept second', 'accept second, reject first'] as const) {
      test(`R2f ${engine} (item 1): adjacent proposals, ${order}${reopen ? ', after a reopen' : ''}`, async (t) => {
        let c = await openCase(engine, 'a1-lo');
        t.after(c.cleanup);
        const first = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'kasetce', occurrence: 1, newText: 'XYZ', reason: 'Test.' });
        assert.equal(first.status, 'applied', first.reason);
        const second = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: ' w ', occurrence: 1, newText: ' pod ', reason: 'Test.' });
        assert.equal(second.status, 'applied', second.reason);
        let firstId = first.changeId!;
        let secondId = second.changeId!;
        if (reopen) {
          // The old engine numbers changes per session: after a reopen each proposal is found by its inserted text.
          c = await reopenCase(c);
          const changes = (await inspect(c)).trackedChanges;
          firstId = changes.find((change) => change.newText === 'XYZ')!.changeId;
          secondId = changes.find((change) => change.newText === ' pod ')!.changeId;
        }
        const steps: Array<[string, 'accept' | 'reject']> = order === 'reject first, accept second'
          ? [[firstId, 'reject'], [secondId, 'accept']]
          : [[secondId, 'accept'], [firstId, 'reject']];
        for (const [changeId, decision] of steps) {
          const { result } = await c.hub.resolveChange(c.docId, changeId, decision);
          assert.equal(result.status, 'applied', `${changeId}: ${result.reason}`);
        }
        assert.equal(await text(c), 'Żetony czekają pod kasetce.');
        assert.deepEqual((await inspect(c)).trackedChanges.filter((change) => change.anchorId === 'p_002'), []);
      });
    }
  }
}

test('R2f folio (item 1): a revision that is not one the proposal recorded is not resolved', async (t) => {
  const c = await openCase('folio', 'a1-lo');
  t.after(c.cleanup);
  const first = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'kasetce', occurrence: 1, newText: 'XYZ', reason: 'Test.' });
  assert.equal(first.status, 'applied', first.reason);
  type Meta = { proposalRevisions?: Array<{ kind: string; text: string }> };
  const session = (c.hub as unknown as { sessions: Map<string, { changeMeta: Map<string, Meta> }> }).sessions.get(c.docId)!;
  const meta = session.changeMeta.get(first.changeId!)!;
  // As if the w:id now named another revision: the record says the deletion removed "skrzynce".
  meta.proposalRevisions = meta.proposalRevisions!.map((revision) => revision.kind === 'deletion' ? { ...revision, text: 'skrzynce' } : revision);
  const textBefore = await text(c);
  const { result } = await c.hub.resolveChange(c.docId, first.changeId!, 'reject');
  assert.match(result.reason ?? '', /^nie zastosowano: w:id \d+ należy teraz do innej rewizji \(deletion „kasetce”\) niż te, które zapisano przy propozycji chg_\d+ \(sprawdzono rodzaj i tekst każdej rewizji z zapisem propozycji\); decyzji nie zapisano\.$/);
  assert.equal(await text(c), textBefore);
});

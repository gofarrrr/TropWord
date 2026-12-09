/**
 * R2g: the post-condition in the folio session. A decision folio carries out wrongly is refused and rolled back; a
 * proposal folio would merge with an existing revision is refused.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { call, inspect, openCase } from '../../tests/acceptance/helpers';
import { anchorText, paragraphsDocument } from '../../tests/acceptance/proposal-model';

test('R2g folio: an acceptance that folio carries out as a rejection is refused and the document is rolled back', async (t) => {
  const c = await openCase('folio', 'a1-lo', undefined, await paragraphsDocument(['Pierwszy akapit.', 'Żetony kotkot.']));
  t.after(c.cleanup);
  const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'kot', occurrence: 1, newText: 'pies', reason: 'Test.' });
  assert.equal(answer.status, 'applied', answer.reason);
  const before = await anchorText(c, 'p_002');
  const session = (c.hub as unknown as { sessions: Map<string, { reviewer: { acceptChange(id: number): boolean; rejectChange(id: number): boolean } }> }).sessions.get(c.docId)!;
  const reviewer = session.reviewer;
  reviewer.acceptChange = (id: number) => reviewer.rejectChange(id); // the mutant
  const { result } = await c.hub.resolveChange(c.docId, answer.changeId!, 'accept');
  assert.match(result.reason ?? '', /^nie zastosowano: po przyjęciu zmiany chg_\d+ tekst oryginalny \(bez nierozstrzygniętych wstawień, z tekstem usuniętym\) nie zgadzałby się z dokumentem sprzed decyzji, w którym rozstrzygnięto dokładnie w:id [\d, ]+ \(oba odczytano własnym parserem z word\/document\.xml\); przywrócono stan sprzed decyzji i decyzji nie zapisano\.$/);
  assert.equal(await anchorText(c, 'p_002'), before);
  assert.equal((await inspect(c)).trackedChanges.filter((change) => change.anchorId === 'p_002').length > 0, true, 'the proposal is still pending');
});

test('R2g folio: a deletion next to a pending deletion that folio would merge is refused, naming the changed revision', async (t) => {
  const c = await openCase('folio', 'a1-lo');
  t.after(c.cleanup);
  const first = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'kasetce', occurrence: 1, newText: 'XYZ', reason: 'Test.' });
  assert.equal(first.status, 'applied', first.reason);
  const before = await anchorText(c, 'p_002');
  const second = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: ' w ', occurrence: 1, newText: '', reason: 'Test.' });
  assert.equal(
    second.reason,
    'nie zastosowano: silnik folio zmieniłby przy tej propozycji istniejącą zmianę (usunięcie „kasetce”, Asystent), np. łącząc ją z nową (porównano rodzaj, autora, tekst i miejsce każdej nierozstrzygniętej zmiany przed operacją i po niej, odczytane własnym parserem z word/document.xml); dokument się nie zmienił — najpierw rozstrzygnij tamtą zmianę.',
  );
  assert.equal(await anchorText(c, 'p_002'), before);
});

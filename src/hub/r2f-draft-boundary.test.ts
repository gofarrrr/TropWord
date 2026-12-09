/**
 * R2f (item 3): draft-mode replacements next to a foreign comment. recenzja-lo p_002: "Strony ustalają, że Wykonawca
 * zapłaci karę<tab>[w wysokości 10% wynagrodzenia]." — the brackets are the foreign comment c_0 (Recenzent Testowy).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { call, ENGINES, inspect, openCase } from '../../tests/acceptance/helpers';

for (const engine of ENGINES) {
  test(`R2f ${engine} (item 3): draft mode, a replacement that adds a tab before the comment is applied`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    await c.hub.setWorkMode(c.docId, 'draft');
    const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'Strony', occurrence: 1, newText: 'Strony\t tak', reason: 'Test.' });
    assert.equal(answer.status, 'applied', answer.reason);
    const text = (await inspect(c)).anchors.find((a) => a.anchorId === 'p_002')!.visibleText;
    assert.ok(text.startsWith('Strony') && text.includes(' tak ustalają'), text);
  });
}

test('R2f folio (item 3): draft mode, replacing the last word of a foreign comment is refused with the place it would land', async (t) => {
  const c = await openCase('folio', 'recenzja-lo');
  t.after(c.cleanup);
  await c.hub.setWorkMode(c.docId, 'draft');
  const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'wynagrodzenia', occurrence: 1, newText: 'kwoty', reason: 'Test.' });
  assert.equal(
    answer.reason,
    'nie zastosowano: w trybie roboczym silnik folio postawiłby nowy tekst po drugiej stronie granicy komentarza innego autora (Recenzent Testowy) w miejscu p_002, więc komentarz objąłby inny tekst (sprawdzono położenie znaczników komentarza na granicy zmienianego zakresu); w trybie recenzji ta sama zmiana jest zapisywana jako śledzona.',
  );
});

test('R2f folio (item 3): review mode, the same replacement at the comment end is applied as a tracked change', async (t) => {
  const c = await openCase('folio', 'recenzja-lo');
  t.after(c.cleanup);
  const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'wynagrodzenia', occurrence: 1, newText: 'kwoty', reason: 'Test.' });
  assert.equal(answer.status, 'applied', answer.reason);
  assert.ok((await inspect(c)).trackedChanges.some((change) => change.author === 'Asystent' && change.newText === 'kwoty'));
});

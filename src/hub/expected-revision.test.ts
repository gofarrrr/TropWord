/**
 * R2b (nit 10): expectedDocRevision that is given but is not a number is refused with a sentence, instead of being
 * ignored as if it were absent.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { call, ENGINES, openCase } from '../../tests/acceptance/helpers';

for (const engine of ENGINES) {
  test(`R2b ${engine}: a non-number expectedDocRevision is refused; a number and no value work as before`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const edit = { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Test.' };
    const text = await call(c, 'propose_edit', { ...edit, expectedDocRevision: '1' });
    assert.equal(text.status, 'rejected');
    assert.equal(text.reason, 'nie zastosowano: expectedDocRevision musi być liczbą, a otrzymano wartość typu string (sprawdzono typ wartości); odczytaj dokument ponownie (inspect_document).');
    const empty = await call(c, 'propose_comment', { anchorId: 'p_003', quote: 'Wykonawca', body: 'Uwaga.', expectedDocRevision: null });
    assert.equal(empty.reason, 'nie zastosowano: expectedDocRevision musi być liczbą, a otrzymano wartość typu null (sprawdzono typ wartości); odczytaj dokument ponownie (inspect_document).');
    const applied = await call(c, 'propose_edit', edit);
    assert.equal(applied.status, 'applied', applied.reason);
  });
}

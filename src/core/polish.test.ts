import test from 'node:test';
import assert from 'node:assert/strict';
import { polishCount, polishPlural } from './polish';

test('polish plural forms cover 0, 1, 2, 5, 12 and 22', () => {
  const counts = [0, 1, 2, 5, 12, 22] as const;
  const occurrence = counts.map((count) => polishCount(count, 'wystąpienie', 'wystąpienia', 'wystąpień'));
  assert.deepEqual(occurrence, [
    '0 wystąpień', '1 wystąpienie', '2 wystąpienia', '5 wystąpień', '12 wystąpień', '22 wystąpienia',
  ]);
  const files = counts.map((count) => polishPlural(count, 'plik', 'pliki', 'plików'));
  assert.deepEqual(files, ['plików', 'plik', 'pliki', 'plików', 'plików', 'pliki']);
  const open = counts.map((count) => polishPlural(count, 'otwarty', 'otwarte', 'otwartych'));
  assert.deepEqual(open, ['otwartych', 'otwarty', 'otwarte', 'otwartych', 'otwartych', 'otwarte']);
});

test('polish plural uses one only for 1, few for 2–4 except 12–14, and many otherwise', () => {
  const files = [0, 1, 2, 4, 5, 11, 12, 14, 21, 22, 25, 101, 102, 112].map((count) =>
    polishCount(count, 'plik', 'pliki', 'plików'),
  );
  assert.deepEqual(files, [
    '0 plików', '1 plik', '2 pliki', '4 pliki', '5 plików', '11 plików', '12 plików', '14 plików',
    '21 plików', '22 pliki', '25 plików', '101 plików', '102 pliki', '112 plików',
  ]);
  assert.equal(polishPlural(31, 'wystąpienie', 'wystąpienia', 'wystąpień'), 'wystąpień');
  assert.equal(polishPlural(101, 'otwarty', 'otwarte', 'otwartych'), 'otwartych');
});

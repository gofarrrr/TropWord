import assert from 'node:assert/strict';
import test from 'node:test';
import { applyHunks, textHunks } from './text-hunks';
import { applyPolishTypographyToText } from './legal-audit';

test('R5b textHunks: typography becomes small replacements that rebuild the new text', () => {
  const before = 'Strony "Umowy" w domu - zgodnie z § 5 płacą 10  PLN.';
  const after = applyPolishTypographyToText(before);
  const hunks = textHunks(before, after);
  assert.equal(applyHunks(before, hunks), after);
  assert.ok(hunks.every((hunk) => hunk.end - hunk.start <= 2 && hunk.text.length === 1), JSON.stringify(hunks));
  assert.deepEqual(textHunks('abc', 'abc'), []);
});

test('R5b textHunks: any two strings (seeded random)', () => {
  let seed = 7;
  const rnd = () => (seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648;
  const word = () => Array.from({ length: Math.floor(rnd() * 12) }, () => 'ab "-  w'[Math.floor(rnd() * 8)]).join('');
  for (let i = 0; i < 500; i++) {
    const a = word();
    const b = rnd() < 0.5 ? word() : applyPolishTypographyToText(a);
    const hunks = textHunks(a, b);
    assert.equal(applyHunks(a, hunks), b, JSON.stringify({ a, b, hunks }));
    for (let h = 1; h < hunks.length; h++) assert.ok(hunks[h].start > hunks[h - 1].end, 'hunks are apart');
  }
});

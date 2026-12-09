import assert from 'node:assert/strict';
import test from 'node:test';
import { withUnplaced } from './held-replay';

// R3p-B1b (review of R3p): held text shown for copying must not depend on sessionStorage. Before the fix the window
// re-read its list from storage after writing it, so a refused write (private window, quota) showed nothing.
test('R3p-B1b storage refused: the held text stays in the window list', () => {
  assert.deepEqual(withUnplaced(['pierwszy'], [], ['drugi']), ['pierwszy', 'drugi']);
  assert.deepEqual(withUnplaced([], [], ['30 dni']), ['30 dni']);
});

test('R3p-B1b text stored at page hide that the window list does not show yet is kept', () => {
  assert.deepEqual(withUnplaced(['a'], ['a', 'b'], ['c']), ['a', 'b', 'c']);
});

test('R3p-B1b the same text is not doubled when storage mirrors the list', () => {
  assert.deepEqual(withUnplaced(['a', 'b'], ['a', 'b'], ['c']), ['a', 'b', 'c']);
});

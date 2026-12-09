/**
 * R5b-G (G1): an insertion that only lost text keeps its w:id only when that is unambiguous: no paragraph joined or
 * split by the decision, exactly one such insertion before in the same paragraph, not decided by this operation.
 * The reviewer's case: P1 joins P2 (its deleted mark accepted) while P2's insertion is accepted; P1's shortened
 * insertion must not take the w:id of P2's decided one. Synthetic data only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { stableRevisionIds, type RevisionSignature, type Shortened } from './folio-revision-ids';

const ins = (id: number, text: string, blockId: string): RevisionSignature => ({ id, type: 'insertion', text, blockId, author: 'Asystent' });
const del = (id: number, text: string, blockId: string): RevisionSignature => ({ id, type: 'deletion', text, blockId, author: 'Mecenas Testowy' });

test('R5b-G (G1): after a paragraph join, a shortened insertion does not take the w:id of a decided one', () => {
  const before = [ins(2, ' kara umowna 20% brutto', 'P1'), del(7, ' brutto', 'P1'), ins(3, ' kara umowna 20% brutto i 10%', 'P2')];
  const after = [ins(2, ' kara umowna 20%', 'P2')];
  const map = stableRevisionIds(before, after, new Set([2, 3, 7]), { decided: new Set([3, 7]), sameParagraphs: false });
  assert.notEqual(map?.get(2) ?? 2, 3);
});

test('R5b-G (G1): no remap onto an insertion this decision decides, even in the same paragraph', () => {
  const before = [ins(2, ' kara umowna', 'P1'), del(7, ' umowna', 'P1')];
  const after = [ins(5, ' kara', 'P1')];
  const map = stableRevisionIds(before, after, new Set([2, 5, 7]), { decided: new Set([2, 7]), sameParagraphs: true });
  assert.notEqual(map?.get(5) ?? 5, 2);
});

test('R5b-G (G1): two insertions it could come from: no remap', () => {
  const before = [ins(2, ' kara umowna', 'P1'), ins(4, ' kara umowna', 'P1'), del(7, ' umowna', 'P1')];
  const after = [ins(2, ' kara', 'P1'), ins(4, ' kara umowna', 'P1')];
  const shortened: Shortened[] = [];
  stableRevisionIds(before, after, new Set([2, 4, 7]), { decided: new Set([7]), sameParagraphs: true }, shortened);
  // 4 is matched by its unchanged text; 2 has one candidate left by text but two by the rule: not remapped.
  assert.deepEqual(shortened, []);
});

test('R5b-G: the unambiguous case keeps the w:id and reports the new text (F2)', () => {
  const before = [ins(2, 'nowa stara treść', 'P1'), del(6, 'stara ', 'P1')];
  const after = [ins(7, 'nowa treść', 'P1')];
  const shortened: Shortened[] = [];
  const map = stableRevisionIds(before, after, new Set([2, 6]), { decided: new Set([6]), sameParagraphs: true }, shortened);
  assert.equal(map?.get(7), 2);
  assert.deepEqual(shortened, [{ id: 2, type: 'insertion', before: 'nowa stara treść', after: 'nowa treść' }]);
});

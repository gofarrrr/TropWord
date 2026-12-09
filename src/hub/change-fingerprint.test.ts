import test from 'node:test';
import assert from 'node:assert/strict';
import { changeFingerprint } from './change-fingerprint';

const base = { changeId: 'chg_1', author: 'Asystent', kind: 'edit' as 'edit' | 'insert_paragraph' | 'delete', date: '2026-01-01T00:00:00Z', oldText: 'strony', newText: 'Strony, zgodnie z art. 999 k.c.,', anchorId: 'p_001', partName: 'word/document.xml' };

test('R4c-C the fingerprint of a change is a SHA-256 of its id, author, type, date, texts, anchor and part', () => {
  const fingerprint = changeFingerprint(base);
  assert.match(fingerprint, /^[0-9a-f]{64}$/);
  assert.equal(changeFingerprint({ ...base }), fingerprint, 'the same content, the same fingerprint');
  const changed: Array<Partial<typeof base>> = [
    { changeId: 'chg_2' }, { author: 'Anna Nowak' }, { kind: 'delete' }, { date: '2026-01-02T00:00:00Z' },
    { oldText: 'Strony' }, { newText: 'Strony, zgodnie z art. 777 k.c.,' }, { anchorId: 'p_002' }, { partName: 'word/footer1.xml' },
  ];
  for (const change of changed) assert.notEqual(changeFingerprint({ ...base, ...change }), fingerprint, `differs when ${Object.keys(change)[0]} differs`);
});

test('R4c-C two different contents never share a fingerprint through the way the fields are joined', () => {
  assert.notEqual(
    changeFingerprint({ ...base, oldText: 'ab', newText: 'c' }),
    changeFingerprint({ ...base, oldText: 'a', newText: 'bc' }),
  );
});

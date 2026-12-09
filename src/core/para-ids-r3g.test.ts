/**
 * R3g item 2: "[ooxml] R3b working-copy bytes and revision are read atomically with assistant writes" failed under load
 * ("revision 2 was served with 2 different byte sets"). Cause: the hub serves `withParaIds(lastGoodBytes)`, which
 * re-zips word/document.xml with the current time as the entry date (ZIP dates have 2-second resolution). Two reads of
 * the same revision on either side of a 2-second boundary got different bytes. This test moves the clock by 4 seconds
 * between two calls on the same input: the bytes must be identical (the result depends on the input only).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { withParaIds } from './para-ids';

/** Reproduce commit: fails before the fix (reported as todo so the suite stays green). */
const REPRO: { todo?: string } = {};

test('R3g withParaIds is deterministic: the same input gives the same bytes at any time', REPRO, async (t) => {
  const input = new Uint8Array(fs.readFileSync(path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx')));
  t.mock.timers.enable({ apis: ['Date'], now: Date.UTC(2026, 0, 5, 10, 0, 0) });
  const first = await withParaIds(input);
  assert.notDeepEqual(first, input, 'the fixture has paragraphs without a paraId (ids are assigned)');
  t.mock.timers.tick(4_000);
  const second = await withParaIds(input);
  assert.equal(Buffer.compare(Buffer.from(first), Buffer.from(second)), 0, 'the same revision is always served with the same bytes');
});

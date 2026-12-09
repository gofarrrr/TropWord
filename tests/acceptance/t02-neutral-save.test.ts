/**
 * T-02 (DOC-02, DOC-03, DOC-12): zapis bez edycji nie zmienia zadnej czesci ZIP, a jedna edycja zmienia tylko
 * dotkniety akapit w word/document.xml i zadna inna czesc. Fikstury z LibreOffice (tests/fixtures/edytor):
 * a1-lo, umowa-lo (FX-1/FX-3), recenzja-lo (FX-2), fx5-lo (FX-5).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { canonicalizeBlocks, diffCanonical, diffPackages } from '../../src/core/canon-xml';
import { ENGINES, call, inspect, loadParts, occurrenceOf, openCase, partText, workingParts } from './helpers';

const FIXTURES = ['a1-lo', 'umowa-lo', 'recenzja-lo', 'fx5-lo'] as const;

for (const engine of ENGINES) {
  for (const fixture of FIXTURES) {
    test(`[${engine}] T-02a open and save without edits leaves every part of ${fixture} unchanged`, async (t) => {
      const c = await openCase(engine, fixture);
      t.after(c.cleanup);
      const original = await loadParts(c.original);
      const saved = await c.hub.saveWorkingCopy(c.docId);
      assert.equal(saved.verified, true);
      const diff = diffPackages(original, await workingParts(c));
      assert.deepEqual(diff.missing, []);
      assert.deepEqual(diff.added, []);
      assert.deepEqual(diff.canonDiff, [], 'no part has other content');
      assert.deepEqual(diff.byteDiff, [], 'no part differs by a single byte');
      assert.equal(c.original.equals(fs.readFileSync(`${c.dir}/${c.fileName}`)), true, 'the original file is untouched');
    });

    test(`[${engine}] T-02b one edit in paragraph 3 of ${fixture} changes only that paragraph and no other part`, async (t) => {
      const c = await openCase(engine, fixture);
      t.after(c.cleanup);
      const original = await loadParts(c.original);
      const { anchors } = await inspect(c);
      const target = anchors[Math.min(2, anchors.length - 1)];
      const wordMatch = /[A-Za-zĄąĆćĘęŁłŃńÓóŚśŹźŻż]{4,}/.exec(target.visibleText)!;
      const edit = occurrenceOf(target.visibleText, wordMatch.index, wordMatch[0].length);
      const answer = await call(c, 'propose_edit', {
        anchorId: target.anchorId, ...edit, newText: 'zmieniony', reason: 'Zmiana testowa.',
      });
      assert.equal(answer.status, 'applied', answer.reason);

      const edited = await workingParts(c);
      const diff = diffPackages(original, edited);
      assert.deepEqual(diff.missing, []);
      assert.deepEqual(diff.added, []);
      assert.deepEqual(diff.byteDiff, ['word/document.xml'], 'every other part is byte for byte the same');

      const before = canonicalizeBlocks(partText(original, 'word/document.xml'));
      const after = canonicalizeBlocks(partText(edited, 'word/document.xml'));
      const blocks = diffCanonical(before, after, 1000);
      assert.equal(blocks.equal, false);
      const touched = new Set(blocks.diffs.map((d) => d.where.split(':')[0]));
      assert.equal(touched.size, 1, `only one paragraph differs, got ${[...touched].join(', ')}`);
    });
  }
}

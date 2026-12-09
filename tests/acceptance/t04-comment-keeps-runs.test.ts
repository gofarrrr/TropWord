/**
 * T-04 (DOC-06): propose_comment nie zmienia przebiegow. Na kazdym akapicie fikstur a1-lo (przypis, pogrubienie,
 * tabulator) i umowa-lo (lista, tabela, przypis, pola) dodajemy komentarz; przebiegi i elementy nietekstowe
 * zostaja, roznia sie tylko znaczniki komentarza w document.xml i czesci comments*.xml (oraz spis czesci).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { canonicalizeBlocks, diffCanonical, diffPackages, listComments, nonTextInventory } from '../../src/core/canon-xml';
import { ENGINES, call, inspect, loadParts, openCase, partText, workingParts } from './helpers';

const FIXTURES = ['a1-lo', 'umowa-lo'] as const;
/** Parts a comment may add or touch: the comment parts themselves, the package list and the relationships. */
const COMMENT_PARTS = /^(?:word\/comments[^/]*\.xml|word\/people\.xml|\[Content_Types\]\.xml|word\/_rels\/document\.xml\.rels)$/;

for (const engine of ENGINES) {
  for (const fixture of FIXTURES) {
    test(`[${engine}] T-04 a comment on every paragraph of ${fixture} leaves the runs and the other parts unchanged`, async (t) => {
      const c = await openCase(engine, fixture);
      t.after(c.cleanup);
      const original = await loadParts(c.original);
      const originalXml = partText(original, 'word/document.xml');
      const anchors = (await inspect(c)).anchors.filter((anchor) => !anchor.hasTrackedChanges && anchor.visibleText.trim().length >= 3);
      assert.ok(anchors.length >= 2);
      let applied = 0;

      for (const anchor of anchors) {
        const quote = anchor.visibleText.slice(0, Math.min(8, anchor.visibleText.length));
        const answer = await call(c, 'propose_comment', {
          anchorId: anchor.anchorId, quote, body: `Uwaga testowa do ${anchor.anchorId}.`, category: 'question',
        });
        assert.equal(answer.status, 'applied', `${fixture} ${anchor.anchorId}: ${answer.reason}`);
        applied += 1;

        const parts = await workingParts(c);
        const xml = partText(parts, 'word/document.xml');
        const diff = diffCanonical(canonicalizeBlocks(originalXml, { ignoreComments: true }), canonicalizeBlocks(xml, { ignoreComments: true }));
        assert.equal(diff.equal, true, `${fixture} ${anchor.anchorId}: ${JSON.stringify(diff.diffs[0])}`);
        // Run properties (w:b, w:i, w:u) are counted per run, and splitting a run into neighbours with equal
        // properties (canonical rule N5) changes their count without changing the formatting; the canonical
        // comparison above proves the formatting of every character, so they are left out of the inventory.
        const inventory = (text: string) => {
          const { 'w:commentRangeStart': _s, 'w:commentReference': _r, 'w:b': _b, 'w:i': _i, 'w:u': _u, ...rest } = nonTextInventory(text);
          return rest;
        };
        assert.deepEqual(inventory(xml), inventory(originalXml), `${fixture} ${anchor.anchorId}: no element lost or added besides comment markers`);
        const changed = diffPackages(original, parts);
        assert.deepEqual(changed.missing, []);
        const unexpected = changed.byteDiff.filter((part) => part !== 'word/document.xml' && !COMMENT_PARTS.test(part));
        assert.deepEqual(unexpected, [], `${fixture} ${anchor.anchorId}: parts outside the comment parts changed`);
        assert.equal(listComments(parts).length, applied, `${fixture}: one comment per proposal in comments.xml`);
      }
    });
  }
}

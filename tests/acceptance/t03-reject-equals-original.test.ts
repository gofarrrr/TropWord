/**
 * T-03 (DOC-04, DOC-05): dla kazdego akapitu, ktory system zgodzil sie edytowac: losowy zakres -> propose_edit ->
 * (i) odrzuc: kanonicznie = oryginal; (ii) przyjmij: oryginal z podmieniona trescia, bez utraty elementow
 * nietekstowych; (iii) zapisz, otworz ponownie, odrzuc: kanonicznie = oryginal. Fikstury LibreOffice:
 * a1-lo, umowa-lo (FX-1/FX-3), fx5-lo (FX-5). Zakres losowany deterministycznie (ziarno z nazwy fikstury).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import {
  canonicalizeBlocks,
  diffCanonical,
  diffPackages,
  listRevisions,
  nonTextInventory,
  replaceTextInBlocks,
  visibleParagraphTexts,
  type PackageParts,
} from '../../src/core/canon-xml';
import { ENGINES, call, inspect, loadParts, occurrenceOf, openCase, partText, reopenCase, seeded, workingParts, type Case } from './helpers';

const FIXTURES = ['a1-lo', 'umowa-lo', 'fx5-lo'] as const;
const NEW_TEXT = 'ZMIANA';

function seedOf(name: string): number {
  return [...name].reduce((sum, char) => (sum * 31 + char.charCodeAt(0)) >>> 0, 7);
}

/**
 * Count of the non-text elements (tabs, breaks, notes, drawings, fields, bookmarks, lists, tables). Bold, italic
 * and underline are left out: joining neighbouring runs of equal properties is allowed (canonical rule N5) and
 * changes how many times they are written, which the canonical comparison of the paragraph already covers.
 */
function structuralInventory(xml: string): Record<string, number> {
  const { 'w:b': _b, 'w:i': _i, 'w:u': _u, ...rest } = nonTextInventory(xml);
  return rest;
}

/** The paragraph text is the same as the original, canonically, and nothing else in the package moved. */
function assertCanonicallyOriginal(original: PackageParts, current: PackageParts, label: string): void {
  const doc = diffCanonical(canonicalizeBlocks(partText(original, 'word/document.xml')), canonicalizeBlocks(partText(current, 'word/document.xml')));
  assert.equal(doc.equal, true, `${label}: ${JSON.stringify(doc.diffs[0])}`);
  assert.deepEqual(structuralInventory(partText(original, 'word/document.xml')), structuralInventory(partText(current, 'word/document.xml')), `${label}: lost non-text elements`);
  assert.equal(listRevisions(current).filter((revision) => revision.author === 'Asystent').length, 0, `${label}: assistant revisions left`);
  const others = diffPackages(original, current).canonDiff.filter((part) => part !== 'word/document.xml');
  assert.deepEqual(others, [], `${label}: other parts changed`);
}

async function proposeRange(c: Case, anchorId: string, visibleText: string, start: number, length: number) {
  const range = occurrenceOf(visibleText, start, length);
  return { range, answer: await call(c, 'propose_edit', { anchorId, ...range, newText: NEW_TEXT, reason: 'Zmiana testowa.' }) };
}

for (const engine of ENGINES) {
  for (const fixture of FIXTURES) {
    test(`[${engine}] T-03 propose then reject / accept / save-reopen-reject on every editable paragraph of ${fixture}`, async (t) => {
      const c = await openCase(engine, fixture);
      t.after(c.cleanup);
      const original = await loadParts(c.original);
      const originalDocument = partText(original, 'word/document.xml');
      const originalTexts = visibleParagraphTexts(originalDocument, 'after');
      const random = seeded(seedOf(fixture));
      const anchors = (await inspect(c)).anchors.filter((anchor) => !anchor.hasTrackedChanges && anchor.visibleText.trim().length >= 4);
      let tried = 0;
      let refused = 0;
      let exactChecks = 0;

      for (const anchor of anchors) {
        const text = anchor.visibleText;
        const start = Math.floor(random() * Math.max(1, text.length - 2));
        const length = 1 + Math.floor(random() * Math.min(12, text.length - start));
        const label = `${fixture} ${anchor.anchorId} [${start},${start + length})`;
        tried += 1;

        // (i) propose, reject
        const proposed = await proposeRange(c, anchor.anchorId, text, start, length);
        if (proposed.answer.status !== 'applied') {
          refused += 1;
          assert.ok((proposed.answer.reason ?? '').length > 10, `${label}: a refusal carries a sentence`);
          continue;
        }
        const rejected = await c.hub.resolveChange(c.docId, proposed.answer.changeId!, 'reject');
        assert.equal(rejected.result.status, 'applied', `${label}: ${rejected.result.reason}`);
        assertCanonicallyOriginal(original, await workingParts(c), `${label} (i) reject`);

        // (ii) propose, accept
        const again = await proposeRange(c, anchor.anchorId, text, start, length);
        assert.equal(again.answer.status, 'applied', `${label}: ${again.answer.reason}`);
        const accepted = await c.hub.resolveChange(c.docId, again.answer.changeId!, 'accept');
        assert.equal(accepted.result.status, 'applied', `${label}: ${accepted.result.reason}`);
        const acceptedParts = await workingParts(c);
        const acceptedXml = partText(acceptedParts, 'word/document.xml');
        assert.deepEqual(structuralInventory(acceptedXml), structuralInventory(originalDocument), `${label} (ii): lost non-text elements`);
        assert.equal(listRevisions(acceptedParts).filter((revision) => revision.author === 'Asystent').length, 0);
        const expectedText = text.slice(0, start) + NEW_TEXT + text.slice(start + length);
        const live = (await inspect(c)).anchors.find((candidate) => candidate.anchorId === anchor.anchorId)!;
        assert.equal(live.visibleText, expectedText, `${label} (ii): text after accept`);
        const acceptedTexts = visibleParagraphTexts(acceptedXml, 'after');
        if (acceptedTexts.length === originalTexts.length) {
          const differing = acceptedTexts.flatMap((value, index) => (value === originalTexts[index] ? [] : [index]));
          assert.equal(differing.length, 1, `${label} (ii): exactly one paragraph differs`);
        }
        // Where the replaced text is unique in the document and sits in one canonical text item, compare canonically.
        const occurrences = originalTexts.join('\n').split(proposed.range.oldText).length - 1;
        if (occurrences === 1) {
          try {
            const expected = replaceTextInBlocks(canonicalizeBlocks(originalDocument), proposed.range.oldText, NEW_TEXT);
            const diff = diffCanonical(expected, canonicalizeBlocks(acceptedXml));
            assert.equal(diff.equal, true, `${label} (ii): ${JSON.stringify(diff.diffs[0])}`);
            exactChecks += 1;
          } catch (error) {
            if (!/nie znaleziono tekstu do zamiany w jednej pozycji/.test((error as Error).message)) throw error;
          }
        }
        await c.hub.resetToOriginal(c.docId);

        // (iii) propose, save, open again, reject
        const third = await proposeRange(c, anchor.anchorId, text, start, length);
        assert.equal(third.answer.status, 'applied', `${label}: ${third.answer.reason}`);
        await c.hub.saveWorkingCopy(c.docId);
        const reopened = await reopenCase(c);
        const open = (await inspect(reopened)).trackedChanges.filter((change) => change.author === 'Asystent');
        assert.ok(open.length >= 1, `${label} (iii): the proposal survived the restart`);
        const done = await reopened.hub.resolveChange(reopened.docId, open[0].changeId, 'reject');
        assert.equal(done.result.status, 'applied', `${label} (iii): ${done.result.reason}`);
        assertCanonicallyOriginal(original, await workingParts(reopened), `${label} (iii) reopen+reject`);
        // R-WC1: reopened.hub wrote the latest working copy, so reset through it and reload c.hub from disk.
        await reopened.hub.resetToOriginal(reopened.docId);
        await c.hub.reloadDocument(c.docId, { confirm: true });
      }
      assert.ok(tried >= 2, 'the fixture has paragraphs to try');
      assert.ok(tried - refused >= Math.ceil(tried / 2), `most paragraphs are editable (refused ${refused} of ${tried})`);
      if (fixture === 'umowa-lo') assert.ok(exactChecks >= 1, 'at least one range was compared canonically against the expected replacement');
    });
  }
}

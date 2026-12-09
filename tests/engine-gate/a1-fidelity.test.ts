/**
 * Bramka silnika, scenariusze T01-T04, T08 i T10 sondy porownawczej na @stll/folio-core (FolioDocxReviewer).
 * Wejscia: fikstury zapisane w LibreOffice (tests/fixtures/edytor). Porownania kanoniczne wg src/core/canon-xml.ts.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { canonicalizeBlocks, diffCanonical, diffPackages, listComments, replaceTextInBlocks } from '../../src/core/canon-xml';
import { AI, FolioSession, canonOf, compareDocument, fixture, inventoryLost, record, revisionsBy, partText } from './helpers';

const FIXTURES = ['a1-lo', 'umowa-lo'] as const;

test('T01 save without edits is canonically neutral (0 canonical part diffs) [LO a1, umowa]', async () => {
  const summary: Record<string, unknown> = {};
  for (const name of FIXTURES) {
    const original = await canonOf(fixture(name));
    const session = await FolioSession.open(fixture(name));
    const saved = await canonOf(await session.save());
    const diff = diffPackages(original.parts, saved.parts);
    summary[name] = { saveKind: session.lastSave, partsByteDiff: diff.byteDiff.length, partsTotal: diff.same + diff.byteDiff.length, canonDiff: diff.canonDiff, missing: diff.missing, added: diff.added };
    assert.deepEqual(diff.canonDiff, [], `${name}: canonical part differences`);
    assert.deepEqual(diff.missing, [], `${name}: missing parts`);
    assert.equal(compareDocument(original, saved).equal, true, `${name}: document.xml canonical`);
  }
  record('T01', summary);
});

for (const name of FIXTURES) {
  test(`T02 proposal + reject equals the original, in session and after reopen (${name})`, async () => {
    const original = await canonOf(fixture(name));
    // w sesji
    const session = await FolioSession.open(fixture(name));
    assert.equal(session.propose('10%', '20%').ok, true);
    const proposed = await canonOf(await session.save());
    assert.ok(revisionsBy(proposed.parts, AI).length >= 2, 'proposal is a tracked ins+del by the assistant');
    const proposedDiff = diffPackages(original.parts, proposed.parts);
    const rejectResult = session.resolve({ author: AI }, 'reject');
    assert.equal(rejectResult.left, 0);
    const inSession = await canonOf(await session.save());
    // po ponownym otwarciu
    const second = await FolioSession.open(fixture(name));
    assert.equal(second.propose('10%', '20%').ok, true);
    const reopened = await second.reopen();
    reopened.resolve({ author: AI }, 'reject');
    const afterReopen = await canonOf(await reopened.save());
    const numbers: Record<string, unknown> = {
      docPartsByteDiffAfterProposal: `${proposedDiff.byteDiff.length}/${proposedDiff.same + proposedDiff.byteDiff.length}`,
      docPartsCanonDiffAfterProposal: proposedDiff.canonDiff,
    };
    for (const [label, saved] of [['inSession', inSession], ['afterReopen', afterReopen]] as const) {
      const diff = compareDocument(original, saved);
      const lost = inventoryLost(original, saved);
      const left = revisionsBy(saved.parts, AI).length;
      const otherParts = diffPackages(original.parts, saved.parts).canonDiff.filter((part) => part !== 'word/document.xml');
      numbers[label] = { canonicalDiffs: diff.nDiffs, lostElements: lost, assistantRevisionsLeft: left, otherPartsChanged: otherParts };
      assert.equal(diff.equal, true, `${name} ${label}: ${JSON.stringify(diff.diffs[0])}`);
      assert.deepEqual(lost, {});
      assert.equal(left, 0);
      assert.deepEqual(otherParts, []);
    }
    record(`T02-${name}`, numbers);
  });
}

for (const name of FIXTURES) {
  test(`T03 proposal + accept changes only the text (${name})`, async () => {
    const original = await canonOf(fixture(name));
    const session = await FolioSession.open(fixture(name));
    assert.equal(session.propose('10%', '20%').ok, true);
    const reopened = await session.reopen();
    const result = reopened.resolve({ author: AI }, 'accept');
    assert.equal(result.left, 0);
    assert.ok(result.resolved >= 1);
    const accepted = await canonOf(await reopened.save());
    const expected = replaceTextInBlocks(canonicalizeBlocks(original.documentXml), '10%', '20%');
    const diff = diffCanonical(expected, canonicalizeBlocks(accepted.documentXml));
    const lost = inventoryLost(original, accepted);
    const left = revisionsBy(accepted.parts, AI).length;
    record(`T03-${name}`, { canonicalDiffsAgainstExpected: diff.nDiffs, lostElements: lost, remainingRevisions: left });
    assert.equal(diff.equal, true, JSON.stringify(diff.diffs[0]));
    assert.deepEqual(lost, {});
    assert.equal(left, 0);
  });
}

for (const name of FIXTURES) {
  test(`T04 a comment alone does not change paragraph content (${name})`, async () => {
    const original = await canonOf(fixture(name));
    const session = await FolioSession.open(fixture(name));
    assert.equal(session.comment('10%', 'Komentarz syntetyczny: sprawdzić wysokość kary.').ok, true);
    const saved = await canonOf(await session.save());
    const diff = compareDocument(original, saved, { ignoreComments: true });
    const mine = listComments(saved.parts).filter((c) => c.author === AI);
    const changedParts = diffPackages(original.parts, saved.parts).canonDiff.filter((part) => !['word/document.xml', '[Content_Types].xml', 'word/_rels/document.xml.rels'].includes(part) && !part.includes('comments') && !part.includes('people'));
    record(`T04-${name}`, { paragraphDiffsIgnoringCommentMarks: diff.nDiffs, assistantComments: mine.length, anchors: mine[0]?.anchors, otherPartsChanged: changedParts });
    assert.equal(diff.equal, true, JSON.stringify(diff.diffs[0]));
    assert.equal(mine.length, 1);
    assert.deepEqual(mine[0].anchors, { rangeStart: 1, rangeEnd: 1, reference: 1 });
    assert.deepEqual(changedParts, []);
  });
}

test('T08 automatic numbering and table survive proposal + reject/accept (umowa-lo)', async () => {
  const original = await canonOf(fixture('umowa-lo'));
  const numbers: Record<string, unknown> = {};
  for (const action of ['reject', 'accept'] as const) {
    const session = await FolioSession.open(fixture('umowa-lo'));
    assert.equal(session.propose('14 dni roboczych', '21 dni roboczych').ok, true, 'numbered paragraph');
    assert.equal(session.propose('30 dni od zawarcia', '45 dni od zawarcia').ok, true, 'table cell');
    const reopened = await session.reopen();
    reopened.resolve({ author: AI }, action);
    const saved = await canonOf(await reopened.save());
    const lost = inventoryLost(original, saved);
    if (action === 'reject') {
      const diff = compareDocument(original, saved);
      const numberingSame = Buffer.from(original.parts.get('word/numbering.xml')!).equals(Buffer.from(saved.parts.get('word/numbering.xml')!));
      numbers.reject = { canonicalDiffs: diff.nDiffs, lostElements: lost, numberingXmlByteIdentical: numberingSame };
      assert.equal(diff.equal, true, JSON.stringify(diff.diffs[0]));
      assert.deepEqual(lost, {});
    } else {
      const expected = replaceTextInBlocks(replaceTextInBlocks(canonicalizeBlocks(original.documentXml), '14 dni roboczych', '21 dni roboczych'), '30 dni od zawarcia', '45 dni od zawarcia');
      const diff = diffCanonical(expected, canonicalizeBlocks(saved.documentXml));
      numbers.accept = { canonicalDiffsAgainstExpected: diff.nDiffs, lostElements: lost };
      assert.equal(diff.equal, true, JSON.stringify(diff.diffs[0]));
      assert.deepEqual(lost, {});
    }
  }
  record('T08', numbers);
});

test('T10 Polish characters, quotes, dash, section sign and non-breaking space are written exactly (umowa-lo)', async () => {
  const original = await canonOf(fixture('umowa-lo'));
  const newText = 'Pchnąć w tę łódź jeża — „ŹDŹBŁO” § 7';
  const newAmount = '2 500 zł';
  const session = await FolioSession.open(fixture('umowa-lo'));
  assert.equal(session.propose('Zażółć gęślą jaźń', newText).ok, true, 'diacritics');
  assert.equal(session.propose('1 000 zł', newAmount).ok, true, 'non-breaking spaces');
  const proposed = await canonOf(await session.save());
  assert.ok(partText(proposed.parts, 'word/document.xml').includes('ŹDŹBŁO'));
  const reopened = await session.reopen();
  reopened.resolve({ author: AI }, 'accept');
  const accepted = await canonOf(await reopened.save());
  const expected = replaceTextInBlocks(replaceTextInBlocks(canonicalizeBlocks(original.documentXml), 'Zażółć gęślą jaźń', newText), '1 000 zł', newAmount);
  const diff = diffCanonical(expected, canonicalizeBlocks(accepted.documentXml));
  record('T10', { canonicalDiffsAgainstExpected: diff.nDiffs, exactTextKeptWithoutTypographyChanges: diff.equal });
  assert.equal(diff.equal, true, JSON.stringify(diff.diffs[0]));
});

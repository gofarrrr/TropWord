/**
 * Bramka silnika, scenariusze T07 (odpowiedz w watku komentarzy jako prawdziwy watek Worda) i T09 (naglowek i stopka).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { diffPackages, listComments, parseXml, type CommentInfo } from '../../src/core/canon-xml';
import { AI, FolioSession, canonOf, fixture, partText, record, revisionsBy } from './helpers';

const sameComment = (a: CommentInfo, b: CommentInfo): boolean =>
  a.id === b.id && a.author === b.author && a.text === b.text && a.date === b.date && a.parent === b.parent;

for (const [name, parentQuote] of [['recenzja-lo', 'Czy 10%'], ['genb-gen', 'Czy 10%']] as const) {
  test(`T07 a reply becomes a real Word thread: paraIdParent, no [reply: marker, foreign comments kept (${name})`, async () => {
    const original = await canonOf(fixture(name));
    const originalComments = listComments(original.parts);
    const session = await FolioSession.open(fixture(name));
    const threadsBefore = session.comments().map((c) => ({ author: c.author, replies: c.replies.length }));
    const reply = session.reply(parentQuote, 'Odpowiedź: stawka zgodna z § 5 umowy.');
    const saved = await canonOf(await session.save());
    const comments = listComments(saved.parts);
    const mine = comments.filter((c) => c.author === AI);
    const root = originalComments.find((c) => c.parent === null)!;
    const kept = originalComments.filter((c) => comments.some((x) => sameComment(c, x))).length;
    // wszystkie czesci XML musza byc poprawne skladniowo
    const broken: string[] = [];
    for (const [part, bytes] of saved.parts) {
      if (!/\.(xml|rels)$/.test(part)) continue;
      try {
        parseXml(new TextDecoder().decode(bytes));
      } catch {
        broken.push(part);
      }
    }
    record(`T07-${name}`, {
      threadsBefore,
      replyApplied: reply.ok,
      assistantCommentsAfter: mine.length,
      replyParentIsRoot: mine[0]?.parent === root.id,
      markerReplyFound: comments.some((c) => c.text.includes('[reply:')),
      foreignCommentsKept: `${kept}/${originalComments.length}`,
      replyCommentReferenceCount: mine[0]?.anchors.reference,
      brokenXmlParts: broken,
    });
    assert.deepEqual(threadsBefore, [{ author: originalComments.find((c) => c.parent === null)!.author, replies: 1 }]);
    assert.equal(reply.ok, true);
    assert.equal(mine.length, 1);
    assert.equal(mine[0].parent, root.id);
    assert.equal(comments.some((c) => c.text.includes('[reply:')), false);
    assert.equal(kept, originalComments.length);
    assert.deepEqual(broken, []);
  });
}

test('T07 a comment without a reply target is refused by the adapter (no silent new thread)', async () => {
  const session = await FolioSession.open(fixture('umowa-lo'));
  assert.equal(session.reply('nie ma takiego komentarza', 'x').ok, false);
});

test('T09a editing body text leaves all header and footer parts canonically unchanged (umowa-lo)', async () => {
  const original = await canonOf(fixture('umowa-lo'));
  const session = await FolioSession.open(fixture('umowa-lo'));
  assert.equal(session.propose('5%', '6%').ok, true);
  const saved = await canonOf(await session.save());
  const diff = diffPackages(original.parts, saved.parts);
  const hf = (list: string[]) => list.filter((part) => /(header|footer)/.test(part));
  record('T09a', { headerFooterPartsByteDiff: `${hf(diff.byteDiff).length}/6`, canonDiff: hf(diff.canonDiff), missing: hf(diff.missing) });
  assert.deepEqual(hf(diff.canonDiff), []);
  assert.deepEqual(hf(diff.missing), []);
});

test('T09b a tracked change in the header is written and rejecting restores header and footer (umowa-lo)', async () => {
  const original = await canonOf(fixture('umowa-lo'));
  const session = await FolioSession.open(fixture('umowa-lo'));
  const proposal = session.propose('nr 7/2026', 'nr 8/2026', { story: 'header' });
  assert.equal(proposal.ok, true, proposal.reason);
  const proposedBytes = await session.save();
  const proposed = await canonOf(proposedBytes);
  const inHeader = revisionsBy(proposed.parts, AI).filter((r) => r.part.includes('header'));
  const reopened = await FolioSession.open(proposedBytes);
  const outcome = reopened.resolveHeadersFooters(AI, 'reject');
  const rejected = await canonOf(await reopened.save());
  const diff = diffPackages(original.parts, rejected.parts);
  const headerParts = diff.canonDiff.filter((part) => /(header|footer)/.test(part));
  const left = revisionsBy(rejected.parts, AI).length;
  record('T09b', {
    assistantRevisionsInHeaderPart: inHeader.length,
    decision: outcome,
    headerFooterPartsCanonDiffAfterReject: headerParts,
    assistantRevisionsLeft: left,
    headerText: partText(rejected.parts, 'word/header2.xml').includes('nr 7/2026') || partText(rejected.parts, 'word/header3.xml').includes('nr 7/2026'),
  });
  assert.ok(inHeader.length > 0, 'tracked ins/del by the assistant exists in a header part');
  assert.deepEqual(headerParts, []);
  assert.equal(left, 0);
});

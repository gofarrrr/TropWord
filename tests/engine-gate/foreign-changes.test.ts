/**
 * Bramka silnika, scenariusze T05, T06 i T06b: cudze zmiany (Jan Kowalski) w pliku zapisanym przez LibreOffice,
 * decyzje selektywne i odmowa edycji wewnatrz cudzej zmiany (existingRevisions: "refuse-cross-author").
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { visibleParagraphTexts } from '../../src/core/canon-xml';
import { AI, JAN, FolioSession, authorSignature, canonOf, compareDocument, fixture, record, revisionsBy } from './helpers';

test('T05 the foreign change by Jan Kowalski stays untouched, also in the same paragraph, after proposal and after reject', async () => {
  const original = await canonOf(fixture('recenzja-lo'));
  const janBefore = authorSignature(original.parts, JAN);
  assert.equal(janBefore.length, 3);
  const session = await FolioSession.open(fixture('recenzja-lo'));
  const applied = [
    session.propose('5%', '3%').ok, // ten sam akapit co wstawka Jana
    session.propose('7 dni', '10 dni').ok, // inny akapit
    session.propose('doręczenia faktury', 'otrzymania faktury').ok, // akapit z usunieciem + wstawka Jana
  ];
  assert.deepEqual(applied, [true, true, true]);
  const proposedBytes = await session.save();
  const proposed = await canonOf(proposedBytes);
  const janProposed = authorSignature(proposed.parts, JAN);
  const reopened = await FolioSession.open(proposedBytes);
  reopened.resolve({ author: AI }, 'reject');
  const rejected = await canonOf(await reopened.save());
  const janRejected = authorSignature(rejected.parts, JAN);
  const diff = compareDocument(original, rejected);
  const identical = (after: string[]) => janBefore.filter((signature) => after.includes(signature)).length;
  record('T05', {
    proposalsApplied: applied.filter(Boolean).length,
    janChangesIdenticalAfterProposal: `${identical(janProposed)}/${janBefore.length}`,
    janChangesIdenticalAfterReject: `${identical(janRejected)}/${janBefore.length}`,
    canonicalDiffsAfterReject: diff.nDiffs,
    assistantRevisionsLeft: revisionsBy(rejected.parts, AI).length,
  });
  assert.equal(identical(janProposed), 3);
  assert.equal(identical(janRejected), 3);
  assert.equal(diff.equal, true, JSON.stringify(diff.diffs[0]));
  assert.equal(revisionsBy(rejected.parts, AI).length, 0);
});

test('T06 selective decision: accept change A only, reject change B only, Jan untouched', async () => {
  const original = await canonOf(fixture('recenzja-lo'));
  const session = await FolioSession.open(fixture('recenzja-lo'));
  assert.equal(session.propose('5%', '3%').ok, true);
  assert.equal(session.propose('7 dni', '10 dni').ok, true);
  const reopened = await session.reopen();
  const acceptA = reopened.resolve({ author: AI, texts: ['5%', '3%', '5', '3'] }, 'accept');
  const rejectB = reopened.resolve({ author: AI, texts: ['7 dni', '10 dni', '7', '10'] }, 'reject');
  const saved = await canonOf(await reopened.save());
  const text = visibleParagraphTexts(saved.documentXml, 'after').join('\n');
  const janBefore = authorSignature(original.parts, JAN);
  const janAfter = authorSignature(saved.parts, JAN);
  const left = revisionsBy(saved.parts, AI).length;
  record('T06', {
    acceptedA: acceptA,
    rejectedB: rejectB,
    textShowsA: text.includes('wynosi 3% za'),
    textKeepsB: text.includes('terminie 7 dni od zgłoszenia'),
    assistantRevisionsLeft: left,
    janIdentical: `${janBefore.filter((s) => janAfter.includes(s)).length}/${janBefore.length}`,
  });
  assert.ok(acceptA.resolved >= 1 && acceptA.left === 0);
  assert.ok(rejectB.resolved >= 1 && rejectB.left === 0);
  assert.ok(text.includes('wynosi 3% za'));
  assert.ok(text.includes('terminie 7 dni od zgłoszenia'));
  assert.equal(left, 0);
  assert.deepEqual(janAfter, janBefore);
});

test('T06b editing inside a foreign insertion is refused with refuse-cross-author and the file stays unchanged', async () => {
  const original = await canonOf(fixture('recenzja-lo'));
  const janBefore = authorSignature(original.parts, JAN);
  // domyslnie (bez straznika) - obserwacja, nie wymog
  const unguarded = await FolioSession.open(fixture('recenzja-lo'));
  const unguardedResult = unguarded.propose('łącznie', 'razem');
  const unguardedSaved = await canonOf(await unguarded.save());
  const janUnguarded = authorSignature(unguardedSaved.parts, JAN);
  // ze straznikiem
  const guarded = await FolioSession.open(fixture('recenzja-lo'));
  const guardedResult = guarded.propose('łącznie', 'razem', { refuseCrossAuthor: true });
  const guardedSaved = await canonOf(await guarded.save());
  const guardedDiff = compareDocument(original, guardedSaved);
  const janGuarded = authorSignature(guardedSaved.parts, JAN);
  // sasiedni tekst poza cudza zmiana ze straznikiem: ma przejsc
  const neighbour = await FolioSession.open(fixture('recenzja-lo'));
  const neighbourResult = neighbour.propose('nie więcej niż', 'nie więcej, niż', { refuseCrossAuthor: true });
  record('T06b', {
    unguarded: { applied: unguardedResult.ok, janChangesIdentical: `${janBefore.filter((s) => janUnguarded.includes(s)).length}/${janBefore.length}` },
    guarded: { refused: !guardedResult.ok, reason: guardedResult.reason?.slice(0, 160), canonicalDiffsVsOriginal: guardedDiff.nDiffs, janChangesIdentical: `${janBefore.filter((s) => janGuarded.includes(s)).length}/${janBefore.length}` },
    guardedNeighbouringTextApplied: neighbourResult.ok,
  });
  assert.equal(guardedResult.ok, false, 'refuse-cross-author refuses an edit inside Jan\'s insertion');
  assert.equal(guardedDiff.equal, true, 'a refused edit leaves the document canonically unchanged');
  assert.deepEqual(janGuarded, janBefore);
  assert.equal(neighbourResult.ok, true, 'text next to (not inside) a foreign change is still editable');
});

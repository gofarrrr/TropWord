/**
 * Bramka silnika: redline (generateRedlineDocx) przy otwartych cudzych zmianach. WYLACZNIE obserwacja zachowania folio:
 * blokade LexDocx (odmowa, gdy w ktoryms pliku sa otwarte zmiany) dopiero zbuduje runda R6. Test przypina znane
 * zachowanie (domyslny widok `final` po cichu przyjmuje cudze zmiany), bo od niego zalezy projekt blokady.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { generateRedlineDocx } from '@stll/folio-core/server';
import { listRevisions } from '../../src/core/canon-xml';
import { AI, JAN, FolioSession, fixture, loadParts, record, toArrayBuffer } from './helpers';

const openChanges = async (bytes: Uint8Array) => {
  const revisions = listRevisions(await loadParts(bytes));
  const byAuthor: Record<string, number> = {};
  for (const revision of revisions) if (revision.kind === 'w:ins' || revision.kind === 'w:del') byAuthor[revision.author ?? '(brak)'] = (byAuthor[revision.author ?? '(brak)'] ?? 0) + 1;
  return { total: revisions.length, byAuthor };
};

test('OBSERVATION redline of two versions with open foreign changes: default views accept them silently (pins current folio behaviour)', async () => {
  // wersja bazowa: recenzja z 3 otwartymi zmianami Jana; wersja nowa: to samo + jedno slowo zmienione i przyjete
  const base = fixture('recenzja-lo');
  const session = await FolioSession.open(base);
  assert.equal(session.propose('wynosi 5%', 'wynosi 4%').ok, true);
  session.resolve({ author: AI }, 'accept');
  const revised = await session.save();
  const baseOpen = await openChanges(base);
  const revisedOpen = await openChanges(revised);
  assert.equal(baseOpen.byAuthor[JAN], 3, 'the base really has open foreign changes (what the R6 guard must detect)');
  assert.equal(revisedOpen.byAuthor[JAN], 3);

  const lawyer = 'mec. Anna Nowak';
  const started = performance.now();
  const byDefault = await generateRedlineDocx(toArrayBuffer(base), toArrayBuffer(revised), { author: lawyer, timestamp: '2026-12-03T10:00:00Z' });
  const defaultMs = Math.round(performance.now() - started);
  const defaultOut = await openChanges(Buffer.from(byDefault.buffer));
  const original = await generateRedlineDocx(toArrayBuffer(base), toArrayBuffer(revised), { author: lawyer, timestamp: '2026-12-03T10:00:00Z', baseView: 'original', revisedView: 'original' });
  const originalOut = await openChanges(Buffer.from(original.buffer));
  record('REDLINE', {
    inputOpenChanges: { base: baseOpen.byAuthor, revised: revisedOpen.byAuthor },
    defaultViews: {
      ms: defaultMs,
      applied: byDefault.applied.length,
      skipped: byDefault.skipped.length,
      changes: byDefault.changes.length,
      verification: byDefault.verification,
      unprocessedStories: byDefault.unprocessedStories.length,
      outputRevisionsByAuthor: defaultOut.byAuthor,
      foreignChangesSilentlyAccepted: (defaultOut.byAuthor[JAN] ?? 0) === 0,
    },
    originalViews: {
      applied: original.applied.length,
      skipped: original.skipped.length,
      changes: original.changes.length,
      verification: original.verification,
      outputRevisionsByAuthor: originalOut.byAuthor,
    },
  });
  assert.ok(byDefault.applied.length >= 1, 'the one-word difference is carried as a tracked change');
  assert.ok((defaultOut.byAuthor[lawyer] ?? 0) >= 1, 'generated changes carry the author we pass');
  assert.equal(defaultOut.byAuthor[JAN] ?? 0, 0, 'known behaviour: foreign open changes are resolved (accepted) without a trace in the default views');
});

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { engineFromEnvironment, openEngineSession } from './engine-registry';
import type { EngineOpenMeta, EngineSession } from './engine-session';
import { validateProposeEdit } from './anchor-validator';

const fixture = path.join(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx');

const meta: EngineOpenMeta = {
  docId: 'doc_session',
  fileName: 'umowa-lo.docx',
  originalPath: '',
  workingPath: '',
  sessionPath: '',
  originalSha256: '',
  mode: 'review',
  docRevision: 1,
  lastCheckpointAt: null,
};

async function open(): Promise<{ session: EngineSession; bytes: Uint8Array }> {
  const bytes = new Uint8Array(fs.readFileSync(fixture));
  return { session: await openEngineSession('ooxml', bytes, meta), bytes };
}

/** Edits the first word of the n-th longer paragraph (R2e: a second edit must not land in the first one's insertion). */
async function editFirstWord(session: EngineSession, newText: string, nth = 0) {
  const anchor = (await session.snapshot('Jan Kowalski')).anchors.filter((a) => a.visibleText.length > 20)[nth]!;
  const oldText = anchor.visibleText.split(' ')[0];
  const validation = validateProposeEdit(session.projection, {
    docId: meta.docId, anchorId: anchor.anchorId, oldText, newText, reason: 'test',
    occurrence: 1, author: 'Asystent',
  });
  if (!validation.ok) throw new Error(validation.reason);
  return session.proposeEdit(validation.command);
}

test('R1-3 the engine is chosen by name and an unknown name is refused', () => {
  assert.equal(engineFromEnvironment(''), 'folio', 'R5: folio is the default (an empty flag is no flag)');
  assert.equal(engineFromEnvironment(' ooxml '), 'ooxml', 'R5: the old engine stays selectable by the flag');
  assert.equal(engineFromEnvironment('folio'), 'folio', 'folio can be named explicitly');
  assert.throws(() => engineFromEnvironment('word'), /Nieznany silnik „word” w LEXDOCX_ENGINE\. Dostępne: ooxml, folio\./);
});

test('R1-3 a session opens from bytes, shows a projection and serialises without changing', async () => {
  const { session, bytes } = await open();
  assert.equal(session.engine, 'ooxml');
  assert.equal(session.lastGoodBytes, bytes);
  assert.ok(session.projection.blocks.length > 0);
  const snapshot = await session.snapshot('Jan Kowalski');
  assert.ok(snapshot.anchors.length > 0);
  const serialized = await session.serialize();
  assert.ok(serialized.byteLength > 0);
  assert.equal(session.lastGoodBytes, bytes, 'serialising does not move the last good bytes');
});

test('R1-3 rollback returns to the last good state and markSaved moves it', async () => {
  const { session, bytes } = await open();
  const before = JSON.stringify((await session.snapshot('Jan Kowalski')).anchors);

  const applied = await editFirstWord(session, 'ZMIENIONE');
  assert.equal(applied.status, 'applied');
  assert.notEqual(JSON.stringify((await session.snapshot('Jan Kowalski')).anchors), before);
  await session.rollback();
  assert.equal(JSON.stringify((await session.snapshot('Jan Kowalski')).anchors), before);
  assert.equal(session.projection.docRevision, 1);
  assert.equal(session.lastGoodBytes, bytes);

  assert.equal((await editFirstWord(session, 'ZAPISANE')).status, 'applied');
  const written = await session.serialize();
  const verified = await session.verify(written);
  session.markSaved(verified, '2026-12-03T10:00:00.000Z');
  assert.equal(session.lastGoodBytes, written);
  assert.equal(session.projection.lastCheckpointAt, '2026-12-03T10:00:00.000Z');
  const saved = JSON.stringify((await session.snapshot('Jan Kowalski')).anchors);

  assert.equal((await editFirstWord(session, 'ODRZUCONE', 1)).status, 'applied');
  await session.rollback();
  assert.equal(JSON.stringify((await session.snapshot('Jan Kowalski')).anchors), saved, 'rollback goes to the saved state, not to the opened one');
});

test('R1-3 verify refuses bytes that do not describe the document', async () => {
  const { session } = await open();
  await assert.rejects(() => session.verify(new Uint8Array([1, 2, 3])));
});

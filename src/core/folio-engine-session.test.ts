/**
 * R2: guards of the folio engine against a broken save (a mutant of folio's output). A save that changes a
 * paragraph outside the operation is refused by the scope guard; a save that changes a foreign change inside the
 * operation's paragraph is refused by the canonical foreign-change guard. Both leave the working copy and the
 * session on the last good bytes, and the next valid edit applies.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { call, inspect, openCase, reopenCase } from '../../tests/acceptance/helpers';
import type { EngineSession } from './engine-session';

type Reviewer = { save: (options: { repack: 'allow' | 'refuse' }) => Promise<{ type: string; buffer: ArrayBuffer }> };

function sessionOf(c: Awaited<ReturnType<typeof openCase>>): EngineSession & { reviewer: Reviewer } {
  return (c.hub as unknown as { sessions: Map<string, EngineSession & { reviewer: Reviewer }> }).sessions.get(c.docId)!;
}

/** Makes the next save of the session's reviewer return its bytes with `from` replaced by `to` in document.xml. */
function mutateNextSave(session: { reviewer: Reviewer }, from: string, to: string): void {
  const reviewer = session.reviewer;
  const save = reviewer.save.bind(reviewer);
  reviewer.save = async (options) => {
    const result = await save(options);
    const zip = await JSZip.loadAsync(result.buffer);
    const xml = await zip.file('word/document.xml')!.async('string');
    assert.ok(xml.includes(from), `the mutant finds ${from}`);
    zip.file('word/document.xml', xml.replace(from, to));
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    return { ...result, buffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer };
  };
}

test('R2 folio: a save that changes another paragraph is refused by the scope guard and changes nothing', async (t) => {
  const c = await openCase('folio', 'umowa-lo');
  t.after(c.cleanup);
  await c.hub.saveWorkingCopy(c.docId);
  const before = fs.readFileSync(c.workingPath);
  const { anchors, docRevision } = await inspect(c);
  mutateNextSave(sessionOf(c), 'UMOWA O ŚWIADCZENIE', 'UMOWA O DZIEŁO');
  const answer = await call(c, 'propose_edit', { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Test.' });
  assert.equal(answer.status, 'rejected');
  assert.equal(answer.reason, 'nie zastosowano: zapis zmieniłby akapit spoza zakresu operacji („UMOWA O DZIEŁO USŁUG”) (sprawdzono kanonicznie każdy akapit word/document.xml i miejsce, w którym stoi: treść główna, komórka tabeli albo pole tekstowe).');
  assert.equal(fs.readFileSync(c.workingPath).equals(before), true, 'the working copy did not change');
  const after = await inspect(c);
  assert.equal(after.docRevision, docRevision);
  assert.deepEqual(after.anchors.map((a) => a.visibleText), anchors.map((a) => a.visibleText), 'memory is back on the last good bytes');
  const next = await call(c, 'propose_edit', { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Test.' });
  assert.equal(next.status, 'applied', next.reason);
});

test('R2 folio: a save that changes a foreign change in the edited paragraph is refused by the canonical foreign guard', async (t) => {
  const c = await openCase('folio', 'recenzja-lo');
  t.after(c.cleanup);
  await c.hub.saveWorkingCopy(c.docId);
  const before = fs.readFileSync(c.workingPath);
  const { anchors, trackedChanges } = await inspect(c);
  const jan = trackedChanges.find((change) => change.author === 'Jan Kowalski' && change.newText === 'łącznie ')!;
  const text = anchors.find((a) => a.anchorId === jan.anchorId)!.visibleText;
  const first = /^[^\s,.:;]+/.exec(text)![0];
  mutateNextSave(sessionOf(c), '>łącznie </w:t>', '>razem </w:t>');
  const answer = await call(c, 'propose_edit', { anchorId: jan.anchorId, oldText: first, occurrence: 1, newText: 'Zmieniona', reason: 'Test.' });
  assert.equal(answer.status, 'rejected');
  // R2g: the session's post-condition (every pending revision kept) sees the mutant first; the foreign guard behind it
  // would say the same about Jan Kowalski's change.
  assert.ok([
    `nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (Jan Kowalski) w miejscu ${jan.anchorId}.`,
    'nie zastosowano: silnik folio zmieniłby przy tej propozycji istniejącą zmianę (wstawienie „łącznie ”, Jan Kowalski), np. łącząc ją z nową (porównano rodzaj, autora, tekst i miejsce każdej nierozstrzygniętej zmiany przed operacją i po niej, odczytane własnym parserem z word/document.xml); dokument się nie zmienił — najpierw rozstrzygnij tamtą zmianę.',
  ].includes(answer.reason ?? ''), answer.reason);
  assert.equal(fs.readFileSync(c.workingPath).equals(before), true, 'the working copy did not change');
  const next = await call(c, 'propose_edit', { anchorId: jan.anchorId, oldText: first, occurrence: 1, newText: 'Zmieniona', reason: 'Test.' });
  assert.equal(next.status, 'applied', next.reason);
});

test('R2b folio (finding 4): the save after resolving a comment thread goes through the scope guard', async (t) => {
  const c = await openCase('folio', 'recenzja-lo');
  t.after(c.cleanup);
  await c.hub.saveWorkingCopy(c.docId);
  const before = fs.readFileSync(c.workingPath);
  const thread = (await inspect(c)).comments[0];
  mutateNextSave(sessionOf(c), 'UMOWA O ŚWIADCZENIE', 'UMOWA O DZIEŁO');
  await assert.rejects(
    () => c.hub.resolveCommentThread(c.docId, thread.id, true),
    { message: 'nie zastosowano: zapis zmieniłby akapit spoza zakresu operacji („UMOWA O DZIEŁO USŁUG”) (sprawdzono kanonicznie każdy akapit word/document.xml i miejsce, w którym stoi: treść główna, komórka tabeli albo pole tekstowe).' },
  );
  assert.equal(fs.readFileSync(c.workingPath).equals(before), true, 'the working copy did not change');
  const resolved = await c.hub.resolveCommentThread(c.docId, thread.id, true);
  assert.equal(resolved.snapshot.comments.find((comment) => comment.id === thread.id)?.resolved, true);
});

test('R2b folio (finding 6): a range whose folio text differs from oldText or quote is refused, not misplaced', async (t) => {
  const c = await openCase('folio', 'umowa-lo');
  t.after(c.cleanup);
  // The projection drifts from folio's paragraph (as when folio sees text the read model does not): the word
  // "zobowiązuje" is missing from p_003 in the projection, so the greedy mapping spreads "Wykonawca się" over it.
  const session = sessionOf(c) as unknown as { projection: { blocks: Array<{ kind: string; segments?: Array<{ text: string }> }> }; reviewer: { snapshot(): { blocks: Array<{ text: string }> } } };
  const segment = session.projection.blocks.flatMap((b) => b.segments ?? []).find((s) => s.text.includes('zobowiązuje '))!;
  segment.text = segment.text.replace('zobowiązuje ', '');
  const folioText = () => session.reviewer.snapshot().blocks.map((b) => b.text);
  const before = folioText();
  const edit = await call(c, 'propose_edit', { anchorId: 'p_003', oldText: 'Wykonawca się', occurrence: 1, newText: 'Zleceniobiorca się', reason: 'Test.' });
  assert.equal(edit.reason, 'nie zastosowano: w akapicie silnika folio dla kotwicy p_003 w miejscu wyliczonym z inspect_document stoi „Wykonawca zobowiązuje się”, a nie oldText „Wykonawca się” (porównano znak po znaku; spacja niełamliwa = spacja, bez łącznika niełamliwego i miękkiego); dokument się nie zmienił.');
  const comment = await call(c, 'propose_comment', { anchorId: 'p_003', quote: 'Wykonawca się', body: 'Uwaga.' });
  assert.equal(comment.reason, 'nie zastosowano: w akapicie silnika folio dla kotwicy p_003 w miejscu wyliczonym z inspect_document stoi „Wykonawca zobowiązuje się”, a nie quote „Wykonawca się” (porównano znak po znaku; spacja niełamliwa = spacja, bez łącznika niełamliwego i miękkiego); dokument się nie zmienił.');
  assert.deepEqual(folioText(), before, 'folio\'s document did not change');
  const exact = await call(c, 'propose_edit', { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Test.' });
  assert.equal(exact.status, 'applied', exact.reason);
});

test('R2b folio: when the save throws, the session returns to the last good bytes and the next edit applies', async (t) => {
  const c = await openCase('folio', 'umowa-lo');
  t.after(c.cleanup);
  // No save before: the session still stands on the bytes it was opened from (the case the review found).
  const reviewer = sessionOf(c).reviewer;
  const save = reviewer.save.bind(reviewer);
  let thrown = 0;
  reviewer.save = async (options) => {
    if (thrown === 0) {
      thrown += 1;
      await save(options); // folio got as far as writing; the failure comes after it
      throw new Error('awaria zapisu (test)');
    }
    return save(options);
  };
  const failed = await call(c, 'propose_edit', { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Test.' });
  assert.equal(failed.status, 'rejected');
  assert.equal(thrown, 1);
  const live = (sessionOf(c) as unknown as { reviewer: { getChanges(): Array<{ author: string }> } }).reviewer.getChanges();
  assert.deepEqual(live.filter((change) => change.author === 'Asystent'), [], 'the engine holds no trace of the failed edit');
  assert.equal(fs.existsSync(c.workingPath), false, 'no working copy was written');
  const next = await call(c, 'propose_edit', { anchorId: 'p_004', oldText: 'wykonania', occurrence: 1, newText: 'realizacji', reason: 'Test.' });
  assert.equal(next.status, 'applied', next.reason);
  const memory = (await inspect(c)).anchors.map((a) => a.visibleText);
  assert.ok(memory.some((text) => text.startsWith('Wykonawca zobowiązuje')), 'the failed edit left no trace in memory');
  const reopened = await reopenCase(c);
  assert.deepEqual((await inspect(reopened)).anchors.map((a) => a.visibleText), memory, 'memory equals the file');
});

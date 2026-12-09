/**
 * R4i: dwa komentarze o tej samej tresci. Po przenumerowaniu w:id i zmianie tresci jednego z nich tozsamosc (oznaczenie
 * wewnetrzne, wybor watku, usuniecie watku) nie moze przejsc na drugi komentarz. Krok rozpoznawania dopasowuje tylko wtedy,
 * gdy dopasowanie jest jednoznaczne w obie strony; inaczej eksport odmawia zdaniem, a wybor i usuniecie sa odrzucone.
 * Powtorzony w pakiecie paraId (takze poza komentarzami) nie sluzy do rozpoznawania.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import fs from 'node:fs';
import { listCommentRecords } from '../../src/core/assistant-comments';
import { ENGINES, call, inspect, loadParts, openCase, partText, type Case } from './helpers';

const NAME = 'mec. Anna Nowak';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const SAME = 'Notatka identyczna.';
const EDITED = 'Notatka zmieniona w oknie.';
interface Thread { id: string; stableId?: string; fingerprint?: string; anchorId: string; body: string; internal?: boolean }
const threadsOf = async (c: Case): Promise<Thread[]> => (await inspect(c)).comments as unknown as Thread[];
const keyOf = (thread: Thread): string => thread.stableId ?? thread.id;

async function twoIdentical(c: Case, author: 'lawyer' | 'assistant'): Promise<string[]> {
  const { anchors } = await inspect(c);
  for (const index of [0, 1]) {
    const anchor = anchors[index];
    if (author === 'lawyer') {
      await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body: SAME, category: 'risk' });
    } else {
      const answer = await call(c, 'propose_comment', { anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body: SAME, category: 'risk' });
      assert.equal(answer.status, 'applied', answer.reason);
    }
  }
  return [anchors[0].anchorId, anchors[1].anchorId];
}

/** The window saves: every comment number moved, the text of the first comment in the file changed, optionally a paraId given. */
async function windowSave(c: Case, options: { paraIdOfFirst?: string; repeatInBody?: boolean; keepText?: boolean; swapOrder?: boolean; keepParaIds?: boolean } = {}): Promise<{ status: string; reason?: string }> {
  const { bytes, docRevision } = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(bytes);
  let comments = await zip.file('word/comments.xml')!.async('string');
  let document = await zip.file('word/document.xml')!.async('string');
  // A window that rewrites the comments does not keep the paraIds the engine wrote (folio writes them), unless a case wants them.
  if (!options.keepParaIds && !options.paraIdOfFirst) comments = comments.replace(/\sw14:paraId="[^"]*"/g, '');
  if (options.paraIdOfFirst) {
    if (!comments.includes(`xmlns:w14="${W14}"`)) comments = comments.replace(/<w:comments\b/, `<w:comments xmlns:w14="${W14}"`);
    comments = comments.replace(/<w:comment\b[\s\S]*?<\/w:comment>/, (comment) => comment.replace(/\sw14:paraId="[^"]*"/g, '').replace(/<w:p(?=[\s>])/, `<w:p w14:paraId="${options.paraIdOfFirst}"`));
  }
  if (options.repeatInBody && options.paraIdOfFirst) {
    if (!document.includes(`xmlns:w14="${W14}"`)) document = document.replace(/<w:document\b/, `<w:document xmlns:w14="${W14}"`);
    document = document.replace(/<w:p(?=[\s>])(?![^>]*paraId)/, `<w:p w14:paraId="${options.paraIdOfFirst}"`);
  }
  const move = (xml: string): string => xml.replace(/(<w:comment(?:RangeStart|RangeEnd|Reference)?\b[^>]*?\sw:id=")(\d+)(")/g, (_m, a: string, n: string, z: string) => `${a}${Number(n) + 40}${z}`);
  let moved = move(comments);
  if (options.swapOrder) {
    // The comments of the assistant cannot be edited in the window, but the window may write them in another order.
    const parts = moved.match(/<w:comment\b[\s\S]*?<\/w:comment>/g) ?? [];
    assert.equal(parts.length, 2);
    moved = moved.replace(parts[0], '\u0000A').replace(parts[1], parts[0]).replace('\u0000A', parts[1]);
  }
  zip.file('word/comments.xml', options.keepText ? moved : moved.replace(SAME, EDITED));
  zip.file('word/document.xml', move(document));
  return c.hub.editorSave(c.docId, docRevision, await zip.generateAsync({ type: 'uint8array' })) as Promise<{ status: string; reason?: string }>;
}

/** Gives the first comment of the file a paraId without moving anything, so the hub learns it. */
async function givePlainParaId(c: Case, paraId: string): Promise<void> {
  const { bytes, docRevision } = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(bytes);
  let comments = await zip.file('word/comments.xml')!.async('string');
  if (!comments.includes(`xmlns:w14="${W14}"`)) comments = comments.replace(/<w:comments\b/, `<w:comments xmlns:w14="${W14}"`);
  comments = comments.replace(/<w:comment\b[\s\S]*?<\/w:comment>/, (comment) => comment.replace(/\sw14:paraId="[^"]*"/g, '').replace(/<w:p(?=[\s>])/, `<w:p w14:paraId="${paraId}"`));
  zip.file('word/comments.xml', comments);
  const saved = await c.hub.editorSave(c.docId, docRevision, await zip.generateAsync({ type: 'uint8array' }));
  assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
}

const LOST = /Komentarz oznaczony jako wewnętrzny nie został odnaleziony w pliku/;

// R4j: marks and thread selections need the paraId identity, which only the folio engine writes (the refusal on ooxml is tested in r4j-explicit-identity).
for (const engine of ENGINES.filter((candidate) => candidate === 'folio')) {
  test(`[${engine}] R4i an internal mark of one of two identical comments does not move to the other when the numbers change and its text is edited`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const [firstAnchor] = await twoIdentical(c, 'lawyer');
    const marked = (await threadsOf(c)).find((thread) => thread.anchorId === firstAnchor)!;
    await c.hub.setCommentInternal(c.docId, keyOf(marked), true);
    // R4j: the window drops the paraIds and swaps nothing it can be trusted with: the save itself is refused, nothing changes.
    const saved = await windowSave(c);
    assert.equal(saved.status, 'rejected');
    assert.match(saved.reason ?? '', /w14:paraId/);
    const after = await threadsOf(c);
    assert.equal(after.find((thread) => thread.anchorId === firstAnchor)?.internal, true, 'the mark stays with its comment');
    assert.equal(after.find((thread) => thread.anchorId !== firstAnchor)?.internal, undefined);
    await c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' });
  });

  test(`[${engine}] R4i a mark whose comment was rewritten (no paraId, other text) is listed as lost, blocks the export with the start of the comment and is taken off by the lawyer`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, anchorId: (await inspect(c)).anchors[0].anchorId, quote: 'UMOWA', body: SAME, category: 'risk' });
    const marked = (await threadsOf(c))[0];
    await c.hub.setCommentInternal(c.docId, keyOf(marked), true);
    const { bytes, docRevision } = await c.hub.getWorkingCopy(c.docId);
    const zip = await JSZip.loadAsync(bytes);
    zip.file('word/comments.xml', (await zip.file('word/comments.xml')!.async('string')).replace(/\sw14:paraId="[^"]*"/g, '').replace(SAME, EDITED));
    assert.equal((await c.hub.editorSave(c.docId, docRevision, await zip.generateAsync({ type: 'uint8array' }))).status, 'applied');
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' }), LOST);
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' }), /„Notatka/, 'the sentence names the start of the comment');
    const lost = ((await inspect(c)) as unknown as { lostInternalMarks?: Array<{ stableId: string; preview: string }> }).lostInternalMarks ?? [];
    assert.equal(lost.length, 1);
    assert.match(lost[0].preview, /^Notatka/);
    await c.hub.setCommentInternal(c.docId, lost[0].stableId, false);
    assert.equal(((await inspect(c)) as unknown as { lostInternalMarks?: unknown[] }).lostInternalMarks, undefined);
    await c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' });
  });

  test(`[${engine}] R4i the selection of an assistant thread among two identical ones is refused after the numbers change and the order swaps, not moved to the other thread`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const [firstAnchor] = await twoIdentical(c, 'assistant');
    const first = (await threadsOf(c)).find((thread) => thread.anchorId === firstAnchor)!;
    assert.ok(first.fingerprint);
    assert.equal((await windowSave(c, { keepText: true, swapOrder: true })).status, 'rejected', 'the window that drops the paraIds is refused');
    await c.hub.exportForClient(c.docId, 'redline', NAME, {
      includeAssistantCommentIds: [keyOf(first)], includeAssistantCommentFingerprints: { [keyOf(first)]: first.fingerprint! },
    } as never);
  });

  test(`[${engine}] R4i deleting a thread among two identical ones is refused after the numbers change and the order swaps, and removes nothing`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const [firstAnchor] = await twoIdentical(c, 'assistant');
    const first = (await threadsOf(c)).find((thread) => thread.anchorId === firstAnchor)!;
    assert.equal((await windowSave(c, { keepText: true, swapOrder: true })).status, 'rejected');
    const before = (await threadsOf(c)).length;
    await assert.rejects(() => c.hub.deleteAssistantCommentThread(c.docId, 'cm_nieznany', true), /Nie ma komentarza Asystenta/);
    assert.equal((await threadsOf(c)).length, before, 'no comment was removed');
    await c.hub.deleteAssistantCommentThread(c.docId, keyOf(first), true);
    assert.equal((await threadsOf(c)).find((thread) => thread.anchorId === firstAnchor), undefined, 'only the chosen thread is gone');
    assert.equal((await threadsOf(c)).length, before - 1);
  });

  test(`[${engine}] R4i a paraId of a comment that is repeated elsewhere in the package (a paragraph of the body) is not used to recognise the comment`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await twoIdentical(c, 'lawyer');
    const { bytes } = await c.hub.getWorkingCopy(c.docId);
    const own = (await listCommentRecords(bytes))[0].paraIds;
    assert.equal(own.length, 1, 'unique in the package: usable');
    // The engines renumber a repeated paraId of the body when they save, so the repetition is made in the bytes the hub reads.
    const zip = await JSZip.loadAsync(bytes);
    let document = await zip.file('word/document.xml')!.async('string');
    if (!document.includes(`xmlns:w14="${W14}"`)) document = document.replace(/<w:document\b/, `<w:document xmlns:w14="${W14}"`);
    document = document.replace(/(<w:p\b[^>]*?w14:paraId=")[0-9A-Fa-f]+(")/, (_m, a: string, z: string) => `${a}${own[0]}${z}`);
    assert.ok(document.includes(own[0]), 'a paragraph of the body now has the paraId of the comment');
    zip.file('word/document.xml', document);
    const repeated = await zip.generateAsync({ type: 'uint8array' });
    assert.deepEqual((await listCommentRecords(repeated))[0].paraIds, [], 'repeated elsewhere in the package: not usable');
  });
}

/**
 * R3n: the lawyer's own comments in the folio window. A window save that adds, edits or deletes a comment of the lawyer
 * (or a reply of the lawyer to any thread) is saved by the hub; a change to the comment of another author or of the
 * assistant, or its removal, is refused with a Polish sentence; the D9 deletion of an assistant thread keeps working.
 * Real hub (both engines) and the window's state machine (FolioSync) over folio-core bytes; synthetic fixtures only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { FolioSync, type EditorPort, type SyncView } from '../../src/components/folio-sync';
import { ENGINES, LAWYER, call, inspect, openCase, type Case } from './helpers';
import { windowComment } from './window-sim';


const exactBuffer = (bytes: Uint8Array): ArrayBuffer => {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
};

/** The window over the real hub: `bytes` is what its editor holds; `view()` is what it shows. */
async function windowOver(c: Case) {
  let bytes: Uint8Array = new Uint8Array();
  const editor: EditorPort = {
    save: async () => exactBuffer(bytes),
    load: async (next) => { bytes = new Uint8Array(next.slice(0)); return bytes; },
    snapshot: () => bytes,
    same: (a, b) => a === b || Buffer.compare(Buffer.from(a as Uint8Array), Buffer.from(b as Uint8Array)) === 0,
  };
  let view: SyncView = { status: 'saved', conflict: null, revision: 0 };
  const sync = new FolioSync({
    getWorkingCopy: async () => {
      const wc = await c.hub.getWorkingCopy(c.docId);
      return { bytes: exactBuffer(wc.bytes), docRevision: wc.docRevision };
    },
    editorSave: (base, out) => c.hub.editorSave(c.docId, base, new Uint8Array(out)),
    ack: () => undefined,
  }, { set: () => 0, clear: () => undefined }, (v) => { view = v; }, undefined, undefined, undefined, LAWYER);
  bytes = new Uint8Array(await sync.initialLoad());
  sync.attach(editor);
  return {
    view: () => view,
    bytes: () => bytes,
    /** The window's content becomes `next` (what the lawyer did), and the window saves. */
    async type(next: Uint8Array): Promise<void> {
      bytes = next;
      sync.onEdit();
      await sync.save();
    },
  };
}

const commentsOf = async (c: Case): Promise<string> => commentsIn((await c.hub.getWorkingCopy(c.docId)).bytes);
const commentsIn = async (bytes: Uint8Array): Promise<string> => (await (await JSZip.loadAsync(bytes)).file('word/comments.xml')?.async('string')) ?? '';

/** The window's bytes with one part rewritten (what an editor that changed that part would send). */
async function mutate(bytes: Uint8Array, part: string, change: (xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file(part)!.async('string');
  const next = change(xml);
  assert.notEqual(next, xml, `${part} changed`);
  zip.file(part, next);
  return zip.generateAsync({ type: 'uint8array' });
}

async function firstAnchor(c: Case) {
  const anchor = (await inspect(c)).anchors[0];
  return { anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6) };
}

/** A comment of the assistant on the first paragraph; returns its id. */
async function assistantComment(c: Case, body: string): Promise<string> {
  const answer = await call(c, 'propose_comment', { ...(await firstAnchor(c)), body, category: 'risk' });
  assert.equal(answer.status, 'applied', answer.reason);
  return answer.commentId as string;
}

for (const engine of ENGINES) {
  test(`[${engine}] R3n a window save that adds a comment of the lawyer reaches the hub`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const w = await windowOver(c);
    await w.type(await windowComment(w.bytes(), { ...(await firstAnchor(c)), body: 'Nowa uwaga prawnika.' }, LAWYER));
    assert.equal(w.view().conflict, null, w.view().conflict?.reason);
    assert.equal(w.view().status, 'saved');
    assert.ok((await commentsOf(c)).includes('Nowa uwaga prawnika.'), 'the hub holds the lawyer\'s comment');
  });

  test(`[${engine}] R3n the hub itself accepts a window save with a new comment of the lawyer (hub side is not the blocker)`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const wc = await c.hub.getWorkingCopy(c.docId);
    const sent = await windowComment(wc.bytes, { ...(await firstAnchor(c)), body: 'Nowa uwaga prawnika.' }, LAWYER);
    const saved = await c.hub.editorSave(c.docId, wc.docRevision, sent);
    assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
    assert.ok((await commentsOf(c)).includes('Nowa uwaga prawnika.'));
    assert.ok((await commentsIn(sent)).includes('Nowa uwaga prawnika.'));
  });

  test(`[${engine}] R3n the lawyer edits and deletes their own comment in the window`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = await firstAnchor(c);
    await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, ...anchor, body: 'Moja pierwsza uwaga.', category: 'risk' });
    const w = await windowOver(c);
    await w.type(await mutate(w.bytes(), 'word/comments.xml', (xml) => xml.replace('Moja pierwsza uwaga.', 'Moja poprawiona uwaga.')));
    assert.equal(w.view().conflict, null, w.view().conflict?.reason);
    assert.ok((await commentsOf(c)).includes('Moja poprawiona uwaga.'));
    await w.type(await mutate(w.bytes(), 'word/comments.xml', (xml) => xml.replace(/<w:comment\b[\s\S]*?<\/w:comment>/, '')));
    assert.equal(w.view().conflict, null, w.view().conflict?.reason);
    assert.equal((await commentsOf(c)).includes('Moja poprawiona uwaga.'), false, 'deleted in the hub');
  });

  test(`[${engine}] R3n the lawyer's own reply to a comment of the assistant is saved`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await assistantComment(c, 'Strategia: ustąpić przy 15%.');
    const w = await windowOver(c);
    await w.type(await windowComment(w.bytes(), { ...(await firstAnchor(c)), body: 'Moja odpowiedź w wątku Asystenta.', replyToText: 'Strategia' }, LAWYER));
    assert.equal(w.view().conflict, null, w.view().conflict?.reason);
    const comments = await commentsOf(c);
    assert.ok(comments.includes('Moja odpowiedź w wątku Asystenta.') && comments.includes('Strategia: ustąpić przy 15%.'));
  });

  test(`[${engine}] R3n the comment of the assistant cannot be edited or removed through the window; the hub refuses the same bytes`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await assistantComment(c, 'Strategia: ustąpić przy 15%.');
    const w = await windowOver(c);
    const base = (await c.hub.getWorkingCopy(c.docId));
    const before = await commentsOf(c);
    const edited = await mutate(w.bytes(), 'word/comments.xml', (xml) => xml.replace('ustąpić przy 15%', 'nie ustępować'));
    const removed = await mutate(w.bytes(), 'word/comments.xml', (xml) => xml.replace(/<w:comment\b[\s\S]*?<\/w:comment>/, ''));
    for (const sent of [edited, removed]) {
      await w.type(sent);
      assert.match(w.view().conflict?.reason ?? '', /komentarz innego autora lub Asystenta/, 'the window says why');
      assert.equal(await commentsOf(c), before, 'the hub holds the comment unchanged');
      // The hub is the second guard: the same bytes sent past the window are refused as well.
      const direct = await c.hub.editorSave(c.docId, base.docRevision, sent);
      assert.equal(direct.status, 'rejected', 'the hub refuses it too');
      assert.match('reason' in direct ? direct.reason : '', /komentarze innych autorów/);
    }
  });

  test(`[${engine}] R3n the comment of another author cannot be edited or removed through the window; the hub refuses the same bytes`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const w = await windowOver(c);
    const base = await c.hub.getWorkingCopy(c.docId);
    const before = await commentsOf(c);
    assert.ok(before.includes('Czy 10% to właściwa wysokość kary?'));
    const edited = await mutate(w.bytes(), 'word/comments.xml', (xml) => xml.replace('Czy 10% to właściwa wysokość kary?', 'Cudze zdanie zmienione.'));
    const removed = await mutate(w.bytes(), 'word/comments.xml', (xml) => xml.replace(/<w:comment w:id="0"[\s\S]*?<\/w:comment>/, ''));
    for (const sent of [edited, removed]) {
      await w.type(sent);
      assert.match(w.view().conflict?.reason ?? '', /komentarz innego autora lub Asystenta/);
      assert.equal(await commentsOf(c), before);
      const direct = await c.hub.editorSave(c.docId, base.docRevision, sent);
      assert.equal(direct.status, 'rejected');
    }
  });

  test(`[${engine}] R3n a lawyer's comment next to a thread of another author does not disturb its entries (a window save of a new comment)`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const w = await windowOver(c);
    await w.type(await windowComment(w.bytes(), { ...(await firstAnchor(c)), body: 'Uwaga prawnika przy cudzym wątku.' }, LAWYER));
    assert.equal(w.view().conflict, null, w.view().conflict?.reason);
    const comments = await commentsOf(c);
    assert.ok(comments.includes('Uwaga prawnika przy cudzym wątku.') && comments.includes('Czy 10% to właściwa wysokość kary?'));
  });

  test(`[${engine}] R3n D9: the whole assistant thread, with the lawyer's reply saved from the window, is still deleted through the hub`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await assistantComment(c, 'Strategia: do usunięcia.');
    const w = await windowOver(c);
    await w.type(await windowComment(w.bytes(), { ...(await firstAnchor(c)), body: 'Odpowiedź prawnika z okna.', replyToText: 'Strategia' }, LAWYER));
    assert.equal(w.view().conflict, null, w.view().conflict?.reason);
    // The window renumbers the comments when it saves: the thread is found again by its author, as the panel does.
    const rootId = ((await inspect(c)).comments as unknown as Array<{ id: string; author: string }>).find((thread) => thread.author === 'Asystent')!.id;
    await assert.rejects(() => c.hub.deleteAssistantCommentThread(c.docId, rootId, false), /Potwierdź usunięcie/);
    await c.hub.deleteAssistantCommentThread(c.docId, rootId, true);
    const comments = await commentsOf(c);
    assert.equal(comments.includes('Strategia: do usunięcia.') || comments.includes('Odpowiedź prawnika z okna.'), false, 'the thread and the reply are gone');
  });
}

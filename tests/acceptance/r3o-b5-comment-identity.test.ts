/**
 * R3o B5 (Sol's review of R3n): the comment guards accepted tampering with assistant comments. Sol's probes were: the
 * bodies of two assistant comments swapped between their threads (ids and authors kept), and a changed w:date of an
 * assistant comment. Both passed the window guard (story-guard.ts compared a multiset of (author, text)) and the hub's
 * editor save (the assistant counts as an own author in the XML comparison). Now every comment of another author or of the
 * assistant is protected by identity (w14:paraId), bound to its text, author, date, initials, anchor and thread, in both
 * guards. The lawyer's own comments, replies and typing next to assistant comments stay free.
 * Real hub (both engines) and the window's state machine (FolioSync) over folio-core bytes; synthetic fixtures only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { FolioSync, type EditorPort, type SyncView } from '../../src/components/folio-sync';
import { ENGINES, LAWYER, call, inspect, openCase, type Case } from './helpers';
import { windowComment, windowEdit } from './window-sim';

/** Set to { todo: '…' } to see the refusal tests as todo (they failed before the R3o-B5b fix). */
const REPRO: { todo?: string } = {};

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

const partIn = async (bytes: Uint8Array, name: string): Promise<string> => (await (await JSZip.loadAsync(bytes)).file(name)?.async('string')) ?? '';
const commentsOf = async (c: Case): Promise<string> => partIn((await c.hub.getWorkingCopy(c.docId)).bytes, 'word/comments.xml');

async function mutate(bytes: Uint8Array, part: string, change: (xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file(part)!.async('string');
  const next = change(xml);
  assert.notEqual(next, xml, `${part} changed`);
  zip.file(part, next);
  return zip.generateAsync({ type: 'uint8array' });
}

const ALPHA = 'Strategia: ustąpić przy 15%.';
const BETA = 'Ryzyko: brak limitu kary.';

/** Two assistant comments on two paragraphs; returns the paragraphs (anchor ids and visible text). */
async function twoAssistantComments(c: Case) {
  const anchors = (await inspect(c)).anchors.filter((a) => a.visibleText.length > 12 && a.kind === 'paragraph').slice(0, 2);
  assert.equal(anchors.length, 2);
  const bodies = [ALPHA, BETA];
  for (const [i, anchor] of anchors.entries()) {
    const answer = await call(c, 'propose_comment', { anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body: bodies[i], category: 'risk' });
    assert.equal(answer.status, 'applied', answer.reason);
  }
  return anchors;
}

/** The window sends `sent`: it must refuse in Polish and leave the hub unchanged; the hub refuses the same bytes. */
async function assertRefusedByBoth(c: Case, sent: Uint8Array) {
  const w = await windowOver(c);
  const base = await c.hub.getWorkingCopy(c.docId);
  const before = await commentsOf(c);
  await w.type(sent);
  assert.match(w.view().conflict?.reason ?? '', /komentarz innego autora lub Asystenta/, 'the window says why');
  assert.equal(await commentsOf(c), before, 'the hub holds the comments unchanged');
  const direct = await c.hub.editorSave(c.docId, base.docRevision, sent);
  assert.equal(direct.status, 'rejected', 'the hub refuses the same bytes');
  assert.match('reason' in direct ? direct.reason : '', /Zapis zmienia komentarz innego autora lub Asystenta/, 'the hub names the comment in Polish');
}

for (const engine of ENGINES) {
  test(`[${engine}] R3o B5 swapping the bodies of two assistant comments between their threads is refused by the window and the hub`, REPRO, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await twoAssistantComments(c);
    const w = await windowOver(c);
    const swapped = await mutate(w.bytes(), 'word/comments.xml', (xml) => xml.replace(ALPHA, '@@A@@').replace(BETA, ALPHA).replace('@@A@@', BETA));
    await assertRefusedByBoth(c, swapped);
  });

  test(`[${engine}] R3o B5 a changed date of an assistant comment is refused by the window and the hub`, REPRO, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await twoAssistantComments(c);
    const w = await windowOver(c);
    await assertRefusedByBoth(c, await mutate(w.bytes(), 'word/comments.xml', (xml) => xml.replace(/\bw:date="[^"]+"/, 'w:date="2000-01-01T00:00:00Z"')));
  });

  test(`[${engine}] R3o B5 changed initials of an assistant comment are refused by the window and the hub`, REPRO, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await twoAssistantComments(c);
    const w = await windowOver(c);
    await assertRefusedByBoth(c, await mutate(w.bytes(), 'word/comments.xml', (xml) => (/\bw:initials="/.test(xml)
      ? xml.replace(/\bw:initials="[^"]*"/, 'w:initials="ZZ"')
      // The folio engine writes no initials: the tampering adds them.
      : xml.replace('<w:comment ', '<w:comment w:initials="ZZ" '))));
  });

  test(`[${engine}] R3o B5 swapping the ranges of two assistant comments in the body (each comment moves to the other paragraph) is refused by the window and the hub`, REPRO, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await twoAssistantComments(c);
    const w = await windowOver(c);
    const ids = [...(await partIn(w.bytes(), 'word/comments.xml')).matchAll(/<w:comment\b[^>]*\bw:id="(\d+)"[^>]*w:author="Asystent"/g)].map((m) => m[1]);
    assert.equal(ids.length, 2);
    const moved = await mutate(w.bytes(), 'word/document.xml', (xml) => xml
      .replace(new RegExp(`w:id="${ids[0]}"`, 'g'), 'w:id="@@"').replace(new RegExp(`w:id="${ids[1]}"`, 'g'), `w:id="${ids[0]}"`).replace(/w:id="@@"/g, `w:id="${ids[1]}"`));
    await assertRefusedByBoth(c, moved);
  });

  test(`[${engine}] R3o B5 the lawyer's own reply to an assistant comment and tracked typing in the commented paragraph are still saved`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const [first] = await twoAssistantComments(c);
    const w = await windowOver(c);
    await w.type(await windowComment(w.bytes(), { anchorId: first.anchorId, quote: first.visibleText.slice(0, 6), body: 'Moja odpowiedź w wątku Asystenta.', replyToText: 'Strategia' }, LAWYER));
    assert.equal(w.view().conflict, null, w.view().conflict?.reason);
    const word = first.visibleText.split(' ').find((part) => part.length > 4)!;
    await w.type(await windowEdit(w.bytes(), first.anchorId, word, `${word}X`, LAWYER));
    const typedBy = /<w:ins\b[^>]*w:author="r\.pr\. Jan Kowalski"/;
    assert.equal(w.view().conflict, null, w.view().conflict?.reason);
    const comments = await commentsOf(c);
    assert.ok(comments.includes('Moja odpowiedź w wątku Asystenta.') && comments.includes(ALPHA) && comments.includes(BETA));
    assert.match(await partIn((await c.hub.getWorkingCopy(c.docId)).bytes, 'word/document.xml'), typedBy, 'the typing reached the hub');
  });
}

/**
 * R3k (seen in e2e under load: R3i 3 and 3b on p3000-lo): a save that timed out reached the hub later; the retry of
 * the same content got 409 and the window showed a conflict over content the hub already held. Now a 409 for bytes
 * the hub holds exactly is a successful save.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync, type EditorPort, type SyncView } from './folio-sync';
import type { EditorSaveOutcome } from '../api/hub-client';

const buf = (text: string) => new TextEncoder().encode(text).buffer as ArrayBuffer;

test('R3k a timed-out save that reached the hub later is saved, not a conflict, when the retry gets 409', async () => {
  let content = 'v1';
  let hub = { text: 'v1', revision: 1 };
  const editor: EditorPort = {
    async save() { return buf(content); },
    async load(bytes) { content = new TextDecoder().decode(bytes); return content; },
    snapshot() { return content; },
    same(a, b) { return a === b; },
  };
  const timers: Array<() => void> = [];
  let view: SyncView = { status: 'saved', conflict: null, revision: 0 };
  let calls = 0;
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: buf(hub.text), docRevision: hub.revision }),
    editorSave: (base, bytes) => {
      calls += 1;
      const text = new TextDecoder().decode(bytes);
      if (calls === 1) return new Promise<EditorSaveOutcome>(() => undefined); // held: the answer never comes
      // The held first save has landed in the meantime; the retry is stale.
      hub = { text, revision: 2 };
      return Promise.resolve(base === hub.revision ? { status: 'applied', docRevision: 3 } : { status: 'stale', docRevision: 2, reason: 'nieaktualna' } as EditorSaveOutcome);
    },
    ack: () => undefined,
  }, { set: (fn) => timers.push(fn), clear: () => undefined }, (v) => { view = v; }, undefined, undefined, async () => []);
  await sync.initialLoad();
  sync.attach(editor);
  content = 'v1 slowo';
  sync.onEdit();
  const first = sync.save();
  await new Promise((resolve) => setTimeout(resolve, 10));
  timers.shift()!; // the autosave timer from onEdit
  // Fire the 15 s timeout: the save fails visibly and a retry is scheduled.
  const timeout = timers.shift()!;
  timeout();
  await first;
  assert.equal(view.status, 'failed');
  await sync.save(); // the retry
  assert.equal(view.conflict, null, 'no conflict over content the hub already holds');
  assert.equal(view.status, 'saved');
  assert.equal(view.revision, 2);
});

test('R3k a timed-out save that reached the hub later becomes the base: newer content is sent again on top of it', async () => {
  let content = 'v1';
  let hub = { text: 'v1', revision: 1 };
  const editor: EditorPort = {
    async save() { return buf(content); },
    async load(bytes) { content = new TextDecoder().decode(bytes); return content; },
    snapshot() { return content; },
    same(a, b) { return a === b; },
  };
  const timers: Array<() => void> = [];
  let view: SyncView = { status: 'saved', conflict: null, revision: 0 };
  const sent: string[] = [];
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: buf(hub.text), docRevision: hub.revision }),
    editorSave: (base, bytes) => {
      const text = new TextDecoder().decode(bytes);
      sent.push(`${base}:${text}`);
      if (sent.length === 1) {
        hub = { text, revision: 2 }; // it lands, but the answer never reaches the window
        return new Promise<EditorSaveOutcome>(() => undefined);
      }
      if (base !== hub.revision) return Promise.resolve({ status: 'stale', docRevision: hub.revision, reason: 'nieaktualna' } as EditorSaveOutcome);
      hub = { text, revision: hub.revision + 1 };
      return Promise.resolve({ status: 'applied', docRevision: hub.revision } as EditorSaveOutcome);
    },
    ack: () => undefined,
  }, { set: (fn) => timers.push(fn), clear: () => undefined }, (v) => { view = v; }, undefined, undefined, async () => []);
  await sync.initialLoad();
  sync.attach(editor);
  content = 'v1 slowo';
  sync.onEdit();
  const first = sync.save();
  await new Promise((resolve) => setTimeout(resolve, 10));
  content = 'v1 <ol>slowo</ol>'; // a numbered list applied while the save is held
  sync.onEdit();
  // The 15 s timeout of the held save (the last timer set before the edit's autosave timer).
  const timeoutIndex = timers.length - 2;
  timers.splice(timeoutIndex, 1)[0]();
  await first;
  await sync.save(); // the retry
  assert.deepEqual(sent, ['1:v1 slowo', '1:v1 <ol>slowo</ol>', '2:v1 <ol>slowo</ol>']);
  assert.equal(view.conflict, null);
  assert.equal(view.status, 'saved');
  assert.equal(hub.text, 'v1 <ol>slowo</ol>');
});

test('R3k the doc:revision of the window\'s own save that got no answer is not a conflict: the content is saved on top', async () => {
  let content = 'v1';
  let hub = { text: 'v1', revision: 1 };
  const editor: EditorPort = {
    async save() { return buf(content); },
    async load(bytes) { content = new TextDecoder().decode(bytes); return content; },
    snapshot() { return content; },
    same(a, b) { return a === b; },
  };
  const timers: Array<() => void> = [];
  let view: SyncView = { status: 'saved', conflict: null, revision: 0 };
  const sent: string[] = [];
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: buf(hub.text), docRevision: hub.revision }),
    editorSave: (base, bytes) => {
      const text = new TextDecoder().decode(bytes);
      sent.push(`${base}:${text}`);
      if (sent.length === 1) return new Promise<EditorSaveOutcome>(() => undefined); // no answer (yet)
      if (base !== hub.revision) return Promise.resolve({ status: 'stale', docRevision: hub.revision, reason: 'nieaktualna' } as EditorSaveOutcome);
      hub = { text, revision: hub.revision + 1 };
      return Promise.resolve({ status: 'applied', docRevision: hub.revision } as EditorSaveOutcome);
    },
    ack: () => undefined,
  }, { set: (fn) => timers.push(fn), clear: () => undefined }, (v) => { view = v; }, undefined, undefined, async () => []);
  await sync.initialLoad();
  sync.attach(editor);
  content = 'v1 slowo';
  sync.onEdit();
  const first = sync.save();
  await new Promise((resolve) => setTimeout(resolve, 10));
  content = 'v1 slowo cofniete'; // the lawyer goes on (an undo, a word)
  sync.onEdit();
  timers.splice(timers.length - 2, 1)[0](); // the 15 s timeout of the first save
  await first;
  hub = { text: 'v1 slowo', revision: 2 }; // the first save lands late; the hub announces its revision
  await sync.onRevision(2);
  await new Promise((resolve) => setTimeout(resolve, 10));
  assert.equal(view.conflict, null, 'no conflict over the window\'s own late save');
  assert.equal(hub.text, 'v1 slowo cofniete');
  assert.equal(view.status, 'saved');
});

/**
 * R3e item 1 (Sol's review of R3d): the baseline of the window is only ever what the hub installed or confirmed.
 * folio creates its editing view lazily, so the window may attach before a content snapshot exists; the first edit
 * must still be sent to the hub, and "saved" may show only after the hub confirmed that save.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync, type EditorPort, type SyncView } from './folio-sync';
import type { EditorSaveOutcome } from '../api/hub-client';

/** Reproduce commit: fails before the fix (reported as todo so the suite stays green). */
const REPRO: { todo?: string } = {};

const buf = (text: string) => new TextEncoder().encode(text).buffer as ArrayBuffer;

function setup() {
  const saves: Array<{ base: number; bytes: string }> = [];
  let viewReady = false;
  let content = 'v1';
  const editor: EditorPort = {
    async save() { return buf(content); },
    async load(bytes) { content = new TextDecoder().decode(bytes); return content; },
    // folio: no editing view (and so no snapshot) until the lawyer interacts with the document.
    snapshot() { return viewReady ? content : null; },
    same(a, b) { return a === b; },
  };
  let view: SyncView = { status: 'saved', conflict: null, revision: 0 };
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: buf('v1'), docRevision: 1 }),
    editorSave: async (base, bytes): Promise<EditorSaveOutcome> => {
      saves.push({ base, bytes: new TextDecoder().decode(bytes) });
      return { status: 'applied', docRevision: base + 1 };
    },
    ack: () => undefined,
  }, { set: () => 0, clear: () => undefined }, (v) => { view = v; }, undefined, undefined, async () => []);
  return {
    sync, saves, view: () => view,
    /** The lawyer clicks and types: folio creates the view and the edit lands in it. */
    typeFirst(text: string) {
      viewReady = true;
      content += text;
      sync.onEdit();
    },
    editor,
  };
}

test('R3e item 1: the first edit after a lazily created editing view is sent to the hub before "saved"', REPRO, async () => {
  const h = setup();
  await h.sync.initialLoad();
  h.sync.attach(h.editor);
  h.typeFirst(' pierwsze');
  await h.sync.save();
  assert.deepEqual(h.saves, [{ base: 1, bytes: 'v1 pierwsze' }], 'the edit went to the hub');
  assert.equal(h.view().status, 'saved');
  assert.equal(h.view().revision, 2);
});

test('R3e item 1: with no editing view (nothing could be typed) an agent revision is installed without a conflict (guard)', async () => {
  const h = setup();
  await h.sync.initialLoad();
  h.sync.attach(h.editor);
  await h.sync.onRevision(2);
  assert.equal(h.view().conflict, null);
  assert.deepEqual(h.saves, []);
});

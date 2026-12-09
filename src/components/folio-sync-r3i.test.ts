/**
 * R3i item 3 (Sol: bold on p3000-lo under load was once saved without bold): any change of the editor state after the
 * snapshot that is being saved, a mark-only change included, keeps the window dirty and is saved next.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync, type EditorPort, type SyncView } from './folio-sync';
import type { EditorSaveOutcome } from '../api/hub-client';

const buf = (text: string) => new TextEncoder().encode(text).buffer as ArrayBuffer;

test('R3i item 3: bold applied while the save of the typed word is in flight is saved next', async () => {
  const saves: string[] = [];
  let content = 'v1';
  let answer!: (value: EditorSaveOutcome) => void;
  const editor: EditorPort = {
    async save() { return buf(content); },
    async load(bytes) { content = new TextDecoder().decode(bytes); return content; },
    snapshot() { return content; },
    same(a, b) { return a === b; },
  };
  let view: SyncView = { status: 'saved', conflict: null, revision: 0 };
  let revision = 1;
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: buf('v1'), docRevision: 1 }),
    editorSave: (_base, bytes) => {
      saves.push(new TextDecoder().decode(bytes));
      if (saves.length === 1) return new Promise<EditorSaveOutcome>((resolve) => { answer = resolve; });
      return Promise.resolve({ status: 'applied', docRevision: ++revision } as EditorSaveOutcome);
    },
    ack: () => undefined,
  }, { set: () => 0, clear: () => undefined }, (v) => { view = v; }, undefined, undefined, async () => []);
  await sync.initialLoad();
  sync.attach(editor);
  content += ' tlusty';
  sync.onEdit();
  const first = sync.save();
  await new Promise((resolve) => setTimeout(resolve, 10));
  content = content.replace('tlusty', '<b>tlusty</b>'); // a mark-only change: same text, new content
  sync.onEdit();
  answer({ status: 'applied', docRevision: ++revision });
  await first;
  assert.equal(view.status, 'dirty', 'the bold is not in the hub yet');
  await sync.save();
  assert.deepEqual(saves, ['v1 tlusty', 'v1 <b>tlusty</b>']);
  assert.equal(view.status, 'saved');
});

/**
 * R3n D3a + B1 (owner decision D3): while an assistant operation is loaded into the window, the window holds the lawyer's
 * typing; after the new revision is installed it hands the held input back to be typed at the caret (never only
 * counted).
 * - the hold starts at the hub's editor:flush (before the window's save), so typing during the operation never makes
 *   the window dirty against the revision that is coming (no conflict);
 * - it ends after the install of the assistant's revision, after the hub's editor:release when no revision came (a
 *   refused operation), or after HOLD_MAX_MS at the latest;
 * - a revision without a flush (a decision in the LexDocx panel) holds typing during its load too.
 * D3c helpers: the lawyer's unsaved paragraph edits next to the hub's version, and which of them can be moved over.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync, type EditorPort, type SyncView } from './folio-sync';
import type { EditorSaveOutcome } from '../api/hub-client';

/** Reproduce commit: these fail before the fix (todo, so the suite stays green). */
const REPRO: { todo?: string; timeout: number } = { timeout: 5000 };

const buf = (text: string) => new TextEncoder().encode(text).buffer as ArrayBuffer;

interface Hold {
  isHolding(): boolean;
  onHeldInput(fn: () => void): void;
  onRelease(op?: string): void;
}

function setup() {
  const state = { content: 'v1', hub: { text: 'v1', revision: 1 }, view: { status: 'saved', conflict: null, revision: 0 } as SyncView, acks: 0, replays: 0 };
  const timers: Array<{ fn: () => void; ms: number; id: number }> = [];
  let next = 0;
  const editor: EditorPort = {
    async save() { return buf(state.content); },
    async load(bytes) { state.content = new TextDecoder().decode(bytes); return state.content; },
    snapshot() { return state.content; },
    same(a, b) { return a === b; },
  };
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: buf(state.hub.text), docRevision: state.hub.revision }),
    editorSave: async (base, bytes) => {
      if (base !== state.hub.revision) return { status: 'stale', docRevision: state.hub.revision, reason: 'nieaktualna' } as EditorSaveOutcome;
      state.hub = { text: new TextDecoder().decode(bytes), revision: state.hub.revision + 1 };
      return { status: 'applied', docRevision: state.hub.revision } as EditorSaveOutcome;
    },
    ack: () => { state.acks += 1; },
  }, {
    set: (fn, ms) => { next += 1; timers.push({ fn, ms, id: next }); return next; },
    clear: (h) => { const at = timers.findIndex((timer) => timer.id === h); if (at !== -1) timers.splice(at, 1); },
  }, (v) => { state.view = v; }, undefined, undefined, async () => []);
  const hold = sync as unknown as Hold;
  hold.onHeldInput(() => { state.replays += 1; });
  /** The assistant's operation lands in the hub. */
  const assistant = (text: string) => { state.hub = { text, revision: state.hub.revision + 1 }; return state.hub.revision; };
  const fire = (ms: number) => {
    const at = timers.findIndex((timer) => timer.ms === ms);
    assert.ok(at !== -1, `a ${ms} ms timer is set`);
    timers.splice(at, 1)[0].fn();
  };
  return { state, sync, hold, editor, assistant, fire };
}

test('R3n D3a: the window holds typing from editor:flush until the assistant\'s revision is installed, then hands it back', REPRO, async () => {
  const { state, sync, hold, editor, assistant } = setup();
  await sync.initialLoad();
  sync.attach(editor);
  const flushed = sync.onFlush('f1');
  assert.equal(hold.isHolding(), true, 'holding from the flush on');
  await flushed;
  assert.equal(state.acks, 1);
  assert.equal(hold.isHolding(), true, 'still holding: the operation is running');
  await sync.onRevision(assistant('v1 asystent'));
  assert.equal(state.content, 'v1 asystent', 'installed');
  // R3o S1: the hold of this operation ends with its own editor:release (sent by the hub after the revision).
  assert.equal(state.replays, 0, 'the operation has not been released yet');
  sync.onRelease('f1');
  assert.equal(hold.isHolding(), false);
  assert.equal(state.replays, 1, 'held input handed back once');
  assert.equal(state.view.conflict, null);
});

test('R3n D3a: a refused operation (editor:release, no revision) ends the hold', REPRO, async () => {
  const { state, sync, hold, editor } = setup();
  await sync.initialLoad();
  sync.attach(editor);
  await sync.onFlush('f1');
  hold.onRelease('f1'); // R3p S1: the release names its operation
  assert.equal(hold.isHolding(), false);
  assert.equal(state.replays, 1);
});

test('R3n D3a: the hold never lasts longer than HOLD_MAX_MS', REPRO, async () => {
  const { state, sync, hold, editor, fire } = setup();
  const { HOLD_MAX_MS } = await import('./folio-sync') as unknown as { HOLD_MAX_MS: number };
  await sync.initialLoad();
  sync.attach(editor);
  await sync.onFlush('f1');
  fire(HOLD_MAX_MS);
  assert.equal(hold.isHolding(), false);
  assert.equal(state.replays, 1);
});

test('R3n D3a: a revision without a flush (decision in the panel) holds typing during its load', REPRO, async () => {
  const { state, sync, hold, editor, assistant } = setup();
  await sync.initialLoad();
  sync.attach(editor);
  let holdingDuringLoad = false;
  const load = editor.load.bind(editor);
  editor.load = async (bytes) => { holdingDuringLoad = hold.isHolding(); return load(bytes); };
  await sync.onRevision(assistant('v1 panel'));
  assert.equal(holdingDuringLoad, true);
  assert.equal(hold.isHolding(), false);
  assert.equal(state.replays, 1);
});

test('R3n D3c: the lawyer\'s paragraph edits next to the hub version; only paragraphs the hub did not change can be moved', REPRO, async () => {
  const { conflictEdits, textDiff } = await import('./conflict-edits' as string) as {
    conflictEdits(base: Map<string, string>, mine: Map<string, string>, hub: Map<string, string>): Array<{ paraId: string; base: string | null; mine: string | null; hub: string | null; movable: boolean }>;
    textDiff(a: string, b: string): { from: number; to: number; insert: string };
  };
  const base = new Map([['A', 'Umowę sporządzono w dwóch egzemplarzach.'], ['B', 'Termin płatności 14 dni.'], ['C', 'Kara umowna.']]);
  const mine = new Map([['A', 'Umowę sporządzono w dwóch jednobrzmiących egzemplarzach.'], ['B', 'Termin płatności 30 dni.'], ['C', 'Kara umowna.'], ['N', 'Nowy akapit.']]);
  const hub = new Map([['A', 'Umowę sporządzono w dwóch egzemplarzach.'], ['B', 'Termin płatności 21 dni.'], ['C', 'Kara umowna wynosi 1%.']]);
  const edits = conflictEdits(base, mine, hub);
  assert.deepEqual(edits.map((edit) => [edit.paraId, edit.movable]), [['A', true], ['B', false], ['N', false]]);
  assert.equal(edits[1].hub, 'Termin płatności 21 dni.');
  assert.deepEqual(textDiff('Termin 14 dni.', 'Termin 30 dni.'), { from: 7, to: 9, insert: '30' });
  assert.deepEqual(textDiff('w dwóch egz.', 'w dwóch jednobrzmiących egz.'), { from: 8, to: 8, insert: 'jednobrzmiących ' });
});

/**
 * R3l (Sol's review of R3k): the late-save recovery.
 * 3. a full undo typed while the save hangs is saved after the late save lands (all "last saved" state is adopted
 *    together: bytes, snapshot and revision);
 * 5. the hub stores the window's bytes normalized (a paraId added): the window's own late save is still recognized
 *    (by the hash of the bytes the hub received for that revision), not shown as a conflict;
 * 6. the resend after adopting a late save has the same 15 s deadline as any save (never "saving" forever).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync, type EditorPort, type SyncView } from './folio-sync';
import type { EditorSaveOutcome } from '../api/hub-client';

/** Reproduce commit: these fail before the fix (todo, so the suite stays green). */
const REPRO: { todo?: string; timeout: number } = { timeout: 5000 };

const buf = (text: string) => new TextEncoder().encode(text).buffer as ArrayBuffer;
const sha = async (bytes: ArrayBuffer) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))].map((b) => b.toString(16).padStart(2, '0')).join('');

function setup(options: { normalize?: boolean; hangResend?: boolean } = {}) {
  const state = { content: 'v1', hub: { text: 'v1', revision: 1, savedFrom: undefined as string | undefined }, sent: [] as string[], view: { status: 'saved', conflict: null, revision: 0 } as SyncView };
  const timers: Array<{ fn: () => void; ms: number }> = [];
  const editor: EditorPort = {
    async save() { return buf(state.content); },
    async load(bytes) { state.content = new TextDecoder().decode(bytes); return state.content; },
    snapshot() { return state.content; },
    same(a, b) { return a === b; },
  };
  const store = async (bytes: ArrayBuffer) => {
    const text = new TextDecoder().decode(bytes);
    state.hub = { text: options.normalize ? `${text} [p]` : text, revision: state.hub.revision + 1, savedFrom: await sha(bytes) };
  };
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: buf(state.hub.text), docRevision: state.hub.revision, savedFrom: state.hub.savedFrom }),
    editorSave: async (base, bytes) => {
      state.sent.push(`${base}:${new TextDecoder().decode(bytes)}`);
      if (state.sent.length === 1) return new Promise<EditorSaveOutcome>(() => undefined); // held; it lands later
      if (options.hangResend && state.sent.length >= 3) return new Promise<EditorSaveOutcome>(() => undefined);
      if (base !== state.hub.revision) return { status: 'stale', docRevision: state.hub.revision, reason: 'nieaktualna' } as EditorSaveOutcome;
      await store(bytes);
      return { status: 'applied', docRevision: state.hub.revision } as EditorSaveOutcome;
    },
    ack: () => undefined,
  }, { set: (fn, ms) => { timers.push({ fn, ms }); return timers.length; }, clear: () => undefined }, (v) => { state.view = v; }, undefined, undefined, async () => []);
  /** Fires the most recent 15 s save deadline. */
  const fireDeadline = () => {
    const at = timers.map((timer) => timer.ms).lastIndexOf(15_000);
    assert.ok(at !== -1, 'a save deadline is set');
    timers.splice(at, 1)[0].fn();
  };
  return { state, sync, editor, store, fireDeadline };
}

const tick = () => new Promise((resolve) => setTimeout(resolve, 10));

test('R3l item 3: a full undo while the save hangs is saved after the late save lands and announces its revision', REPRO, async () => {
  const { state, sync, editor, store, fireDeadline } = setup();
  await sync.initialLoad();
  sync.attach(editor);
  state.content = 'v1 slowo';
  sync.onEdit();
  const first = sync.save();
  await tick();
  state.content = 'v1'; // undo back to the last acknowledged content
  sync.onEdit();
  fireDeadline();
  await first;
  await store(buf('v1 slowo')); // the held save lands
  await sync.onRevision(state.hub.revision);
  await tick();
  await tick();
  assert.equal(state.hub.text, 'v1', 'the undo reached the hub');
  assert.equal(state.view.conflict, null);
  assert.equal(state.view.status, 'saved');
});

test('R3l item 5: the window\'s own late save is recognized although the hub stored it normalized', REPRO, async () => {
  const { state, sync, editor, store, fireDeadline } = setup({ normalize: true });
  await sync.initialLoad();
  sync.attach(editor);
  state.content = 'v1 slowo';
  sync.onEdit();
  const first = sync.save();
  await tick();
  fireDeadline();
  await first;
  await store(buf('v1 slowo')); // lands, stored as "v1 slowo [p]"
  await sync.save(); // the retry of the same content gets 409
  await tick();
  assert.equal(state.view.conflict, null, 'not a conflict: the hub holds this content');
  assert.equal(state.view.status, 'saved');
});

test('R3l item 6: the resend after adopting a late save has the 15 s deadline (never "saving" forever)', REPRO, async () => {
  const { state, sync, editor, store, fireDeadline } = setup({ hangResend: true });
  await sync.initialLoad();
  sync.attach(editor);
  state.content = 'v1 slowo';
  sync.onEdit();
  const first = sync.save();
  await tick();
  state.content = 'v1 slowo dalej';
  sync.onEdit();
  fireDeadline();
  await first;
  await store(buf('v1 slowo'));
  const retry = sync.save(); // 409, the hub holds the late save: adopt it, resend the current content (it hangs)
  await tick();
  await tick();
  fireDeadline();
  await retry;
  await tick();
  assert.equal(state.view.status, 'failed', 'the hanging resend ends as a visible failure');
});

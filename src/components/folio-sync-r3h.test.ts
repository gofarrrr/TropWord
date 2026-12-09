/**
 * R3h (Sol's review of R3f/R3g):
 * - item 1: a save the part check refused never keeps later valid edits from saving;
 * - item 3: a failed save (5xx, network error, no answer) is never left as "saving": the window shows a "not saved"
 *   state and retries with backoff until a save succeeds.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync, type EditorPort, type SyncView } from './folio-sync';
import type { EditorSaveOutcome } from '../api/hub-client';

/** Reproduce commit: fails before the fix (reported as todo so the suite stays green). */
const REPRO: { todo?: string; timeout: number } = { timeout: 3000 };

const buf = (text: string) => new TextEncoder().encode(text).buffer as ArrayBuffer;

function setup(answers: Array<() => Promise<EditorSaveOutcome>>, foreign: Array<string[]> = []) {
  const saves: number[] = [];
  const timers = new Map<number, { fn: () => void; ms: number }>();
  let next = 0;
  let content = 'v1';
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
    editorSave: async () => {
      saves.push(saves.length);
      const answer = answers.shift() ?? (async () => ({ status: 'applied', docRevision: ++revision }) as EditorSaveOutcome);
      return answer();
    },
    ack: () => undefined,
  }, {
    set: (fn, ms) => { timers.set(++next, { fn, ms }); return next; },
    clear: (h) => { timers.delete(h as number); },
  }, (v) => { view = v; }, undefined, undefined, async () => foreign.shift() ?? []);
  return {
    sync, saves, timers, editor, view: () => view,
    type(text: string) { content += text; sync.onEdit(); },
    /** Fires the pending timers once (autosave, retry, timeouts). */
    async tick() {
      const due = [...timers.entries()];
      timers.clear();
      for (const [, t] of due) t.fn();
      await new Promise((resolve) => setTimeout(resolve, 10));
    },
  };
}

test('R3h item 3: a 503 leaves "saving" for a visible "not saved" state and is retried until it succeeds', REPRO, async () => {
  const h = setup([async () => { throw new Error('HTTP 503'); }]);
  await h.sync.initialLoad();
  h.sync.attach(h.editor);
  h.type(' x');
  await h.sync.save().catch(() => undefined);
  assert.equal(h.view().status, 'failed', 'a visible "not saved" state, not "saving"');
  assert.ok([...h.timers.values()].some((t) => t.ms >= 1000), 'a retry with backoff is scheduled');
  await h.tick();
  await new Promise((resolve) => setTimeout(resolve, 20));
  assert.equal(h.saves.length, 2, 'the save was retried');
  assert.equal(h.view().status, 'saved');
});

test('R3h item 3: a save with no answer ends in "not saved" after the timeout and is retried', REPRO, async () => {
  const h = setup([() => new Promise<EditorSaveOutcome>(() => undefined)]);
  await h.sync.initialLoad();
  h.sync.attach(h.editor);
  h.type(' x');
  const pending = h.sync.save();
  await new Promise((resolve) => setTimeout(resolve, 10));
  assert.equal(h.view().status, 'saving');
  await h.tick(); // the save timeout elapses
  await pending.catch(() => undefined);
  assert.equal(h.view().status, 'failed');
  await h.tick(); // the retry
  await new Promise((resolve) => setTimeout(resolve, 20));
  assert.equal(h.view().status, 'saved');
});

test('R3h item 1: after the part check refused a save, the next valid edit saves again', REPRO, async () => {
  const h = setup([], [['word/footnotes.xml']]);
  await h.sync.initialLoad();
  h.sync.attach(h.editor);
  h.type(' x');
  await h.sync.save();
  assert.match(h.view().conflict?.reason ?? '', /footnotes/);
  assert.equal(h.saves.length, 0);
  h.type(' y'); // e.g. the lawyer undid the change and typed again
  await h.sync.save();
  assert.equal(h.saves.length, 1, 'the valid edit was sent');
  assert.equal(h.view().conflict, null);
  assert.equal(h.view().status, 'saved');
});

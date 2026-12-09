/**
 * R3o (Sol's review of folio-r3n @761e76f), the FolioSync side:
 * - B1: the 5 s hold limit firing while the editor is still installing does not hand the held input back (the editor
 *   cannot take it yet); the hold ends after the install;
 * - S1: every hold belongs to an operation (flushId): a release that arrives while the flush save is pending ends the
 *   hold after the save; the release of operation A does not end the hold of operation B;
 * - B4: "move my edits" installs the hub version only over the content the comparison was made from (typing after
 *   the comparison appeared aborts it, nothing is replaced).
 * Sol's probes (<scratchpad>/lexdocx-r3n-review-*.test.ts) adapted: they asserted the faulty behaviour, these assert the fix.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync, HOLD_MAX_MS } from './folio-sync';

const REPRO: { todo?: string; timeout: number } = { timeout: 5000 };

const bytes = (s: string) => new TextEncoder().encode(s).buffer as ArrayBuffer;
const gate = <T>() => {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((r) => { resolve = r; });
  return { promise, resolve };
};

/** The R3o API (typed loosely so the Reproduce commit compiles before it exists). */
const api = (x: { sync: FolioSync }) => x.sync as unknown as { onRelease(id?: string): void; liveSnapshot(): unknown; takeHubVersion(snap?: unknown): Promise<boolean> };

async function setup(options: { holdSave?: boolean } = {}) {
  let local = 'initial';
  let rev = 1;
  let load = async (data: ArrayBuffer) => { local = new TextDecoder().decode(data); return local; };
  const timers = new Map<number, () => void>();
  let seq = 0;
  let replayed = 0;
  const save = gate<unknown>();
  const saveStarted = gate<void>();
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: bytes(rev === 1 ? 'initial' : 'updated hub'), docRevision: rev }),
    editorSave: async (_base, out) => {
      saveStarted.resolve();
      if (options.holdSave) return save.promise as never;
      local = new TextDecoder().decode(out);
      return { status: 'applied', docRevision: ++rev } as never;
    },
    ack: () => undefined,
  }, {
    set: (f, ms) => { seq += 1; if (ms === HOLD_MAX_MS) timers.set(seq, f); return seq; },
    clear: (h) => { timers.delete(h as number); },
  }, () => undefined, undefined, undefined, async () => []);
  await sync.initialLoad();
  sync.attach({ snapshot: () => local, save: async () => bytes(local), load: (data) => load(data), same: (a, b) => a === b });
  sync.onHeldInput(() => { replayed += 1; });
  return {
    sync, save, saveStarted,
    replayed: () => replayed, local: () => local, edit: (s: string) => { local = s; },
    newHub: () => ++rev,
    setLoad: (fn: typeof load) => { load = fn; },
    fireHold: () => { const [first] = [...timers.entries()]; assert.ok(first, 'a hold limit is armed'); timers.delete(first[0]); first[1](); },
  };
}

test('R3o S1: a release that arrives while the flush save is pending ends the hold after the save', REPRO, async () => {
  const x = await setup({ holdSave: true });
  x.edit('before flush');
  const flush = x.sync.onFlush('A');
  await x.saveStarted.promise;
  api(x).onRelease('A');
  x.save.resolve({ status: 'applied', docRevision: 2 });
  await flush;
  assert.equal(x.sync.isHolding(), false);
  assert.equal(x.replayed(), 1);
});

test('R3o S1: the release of operation A does not end the hold of operation B', REPRO, async () => {
  const x = await setup();
  await x.sync.onFlush('A');
  await x.sync.onFlush('B');
  api(x).onRelease('A');
  assert.equal(x.sync.isHolding(), true, 'B still runs');
  assert.equal(x.replayed(), 0);
  api(x).onRelease('B');
  assert.equal(x.sync.isHolding(), false);
  assert.equal(x.replayed(), 1);
});

test('R3o B1: the hold limit firing during the install hands the input back only after the install', REPRO, async () => {
  const x = await setup();
  const started = gate<void>();
  const finish = gate<string>();
  x.setLoad(() => { started.resolve(); return finish.promise; });
  const changing = x.sync.onRevision(x.newHub());
  await started.promise;
  x.fireHold();
  assert.equal(x.replayed(), 0, 'not handed back while installing');
  assert.equal(x.sync.isHolding(), true);
  finish.resolve(x.local());
  await changing;
  assert.equal(x.replayed(), 1);
  assert.equal(x.sync.isHolding(), false);
});

test('R3o B4: taking the hub version aborts when the content changed since the comparison was made', REPRO, async () => {
  const x = await setup();
  x.edit('first unsaved edit');
  x.newHub();
  await x.sync.onRevision(2); // dirty: a conflict, the comparison is shown
  const compared = api(x).liveSnapshot();
  x.edit('first unsaved edit + more typing');
  assert.equal(await api(x).takeHubVersion(compared), false);
  assert.equal(x.local(), 'first unsaved edit + more typing', 'nothing replaced');
  assert.equal(await api(x).takeHubVersion(api(x).liveSnapshot()), true, 'with the current content it installs');
  assert.equal(x.local(), 'updated hub');
});

test('R3o S4: an edit is not movable when the hub changed the paragraph in any way or moved it', REPRO, async () => {
  const { conflictEdits } = await import('./conflict-edits');
  const move = conflictEdits as unknown as (base: Map<string, string>, mine: Map<string, string>, hub: Map<string, string>, changed: string[], hubChanged: string[]) => Array<{ paraId: string; movable: boolean }>;
  const base = new Map([['A', 'Termin 14 dni.'], ['B', 'Kara umowna.'], ['C', 'Postanowienia końcowe.']]);
  const mine = new Map([['A', 'Termin 30 dni.'], ['B', 'Kara umowna 1%.'], ['C', 'Postanowienia końcowe.']]);
  // A: same text in the hub, but "14 dni" became bold (signature changed); B: the hub moved it after C.
  const hub = new Map([['A', 'Termin 14 dni.'], ['C', 'Postanowienia końcowe.'], ['B', 'Kara umowna.']]);
  const edits = move(base, mine, hub, ['A', 'B'], ['A']);
  assert.deepEqual(edits.map((edit) => [edit.paraId, edit.movable]), [['A', false], ['B', false]]);
  const still = move(base, mine, new Map(base), ['A', 'B'], []);
  assert.deepEqual(still.map((edit) => [edit.paraId, edit.movable]), [['A', true], ['B', true]]);
});

/**
 * R3p (Sol's re-check of R3o), the FolioSync side; Sol's probes adapted to assert the fix:
 * - B4/S4: "move my edits" installs only the hub revision the comparison was made from; a later hub revision is not
 *   installed (the comparison is refreshed instead), so no edit is typed onto a version it was not checked against;
 * - S1: a release without a flushId does not end a hold that belongs to an operation (flushId).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync } from './folio-sync';

const REPRO: { todo?: string; timeout: number } = { timeout: 5000 };
const bytes = (s: string) => new TextEncoder().encode(s).buffer as ArrayBuffer;
type Loose = { takeHubVersion(snap: unknown, revision?: number): Promise<boolean>; liveSnapshot(): unknown; onRelease(op?: string): void };

test('R3p B4: taking the hub version installs only the revision the comparison was made from', REPRO, async () => {
  let mine = 'Base';
  let hubText = 'Base';
  let rev = 1;
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: bytes(hubText), docRevision: rev }),
    editorSave: async () => ({ status: 'stale', docRevision: rev }) as never,
    ack: () => undefined,
  }, { set: () => 1, clear: () => undefined }, () => undefined);
  await sync.initialLoad();
  sync.attach({ snapshot: () => mine, save: async () => bytes(mine), load: async (next) => (mine = new TextDecoder().decode(next)), same: (a, b) => a === b });
  const loose = sync as unknown as Loose;
  mine = 'Mine';
  rev = 2;
  hubText = 'Comparison hub version';
  await sync.onRevision(2);
  const compared = loose.liveSnapshot();
  const comparedRevision = (await sync.hubCopy()).docRevision;
  assert.equal(comparedRevision, 2);
  rev = 3;
  hubText = 'Later hub version';
  await sync.onRevision(3);
  assert.equal(await loose.takeHubVersion(compared, comparedRevision), false, 'revision 3 was not compared');
  assert.equal(mine, 'Mine', 'nothing replaced');
  assert.equal(await loose.takeHubVersion(compared, 3), true, 'after a new comparison against revision 3 it installs');
  assert.equal(mine, 'Later hub version');
});

test('R3p S1: a release without a flushId does not end the hold of a tagged operation', REPRO, async () => {
  const data = bytes('Base');
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: data, docRevision: 1 }),
    editorSave: async () => ({ status: 'unchanged', docRevision: 1 }) as never,
    ack: () => undefined,
  }, { set: () => 1, clear: () => undefined }, () => undefined);
  await sync.initialLoad();
  sync.attach({ snapshot: () => data, save: async () => data, load: async () => data, same: (a, b) => a === b });
  await sync.onFlush('B');
  assert.equal(sync.isHolding(), true);
  (sync as unknown as Loose).onRelease();
  assert.equal(sync.isHolding(), true, 'operation B is still running');
  (sync as unknown as Loose).onRelease('B');
  assert.equal(sync.isHolding(), false);
});

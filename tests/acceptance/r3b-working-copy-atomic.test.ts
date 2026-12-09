/**
 * R3b item 3: GET working-copy while an assistant write is being verified must never return the previous bytes
 * with the new revision. Every (revision, bytes) pair the window can read must be the pair the hub finally holds
 * for that revision.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import { ENGINES, call, inspect, openCase } from './helpers';

const sha = (bytes: Uint8Array) => crypto.createHash('sha256').update(bytes).digest('hex');

for (const engine of ENGINES) {
  test(`[${engine}] R3b working-copy bytes and revision are read atomically with assistant writes`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const { anchors } = await inspect(c);
    const anchor = anchors.find((candidate) => candidate.visibleText.includes('Termin płatności'))!;
    const seen = new Map<number, Set<string>>();
    const record = ({ bytes, docRevision }: { bytes: Uint8Array; docRevision: number }) => {
      const set = seen.get(docRevision) ?? new Set<string>();
      set.add(sha(bytes));
      seen.set(docRevision, set);
    };
    for (const [oldText, body] of [['14 dni', 'Pierwsza uwaga.'], ['faktury', 'Druga uwaga.']] as const) {
      let done = false;
      const agent = call(c, 'propose_comment', { anchorId: anchor.anchorId, quote: oldText, body, category: 'question' }).finally(() => {
        done = true;
      });
      while (!done) {
        record(await c.hub.getWorkingCopy(c.docId));
        await new Promise((resolve) => setImmediate(resolve));
      }
      assert.equal((await agent).status, 'applied');
      record(await c.hub.getWorkingCopy(c.docId));
    }
    for (const [revision, hashes] of seen) {
      assert.equal(hashes.size, 1, `revision ${revision} was served with ${hashes.size} different byte sets`);
    }
  });
}

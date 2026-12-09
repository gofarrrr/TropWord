/**
 * R3b: the concurrency test the browser could not run (R3), at the level of the window's state machine: the real
 * hub, FolioSync, and folio-core editing the window's bytes as the lawyer. 20 runs; in each the lawyer's edit lands
 * at a different moment around the agent's propose_edit (before the flush, during it, before and after the
 * doc:revision). A lawyer's word is lost when it is neither in the hub nor in the window. Expected: 0 lost; an edit
 * that cannot be saved stays in the window with a visible message (conflict), and the run counts it.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync, type EditorPort } from '../../src/components/folio-sync';
import { FolioEngineSession } from '../../src/core/folio-engine-session';
import { ENGINES, LAWYER, call, inspect, openCase } from './helpers';
import { windowEdit } from './window-sim';

/** An ArrayBuffer of exactly these bytes, not shared with anyone. */
const exactBuffer = (bytes: Uint8Array): ArrayBuffer => {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
};

const text = async (bytes: Uint8Array) => {
  const session = await FolioEngineSession.open(bytes, {
    docId: 'x', fileName: 'x.docx', originalPath: '', workingPath: '', sessionPath: '', originalSha256: '', mode: 'review', docRevision: 1, lastCheckpointAt: null,
  });
  return (await session.snapshot(LAWYER)).anchors.map((anchor) => anchor.visibleText).join('\n');
};

for (const engine of ENGINES) {
  test(`[${engine}] R3b concurrency: the lawyer edits while propose_edit arrives (20 runs); no lawyer word is lost`, async () => {
    let lost = 0;
    let conflicts = 0;
    let saved = 0;
    for (let run = 0; run < 20; run++) {
      const c = await openCase(engine, 'umowa-lo');
      try {
        const anchors = (await inspect(c)).anchors;
        const lawyerAnchor = anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
        const agentAnchor = anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
        let bytes: Uint8Array = new Uint8Array();
        const editor: EditorPort = {
          // R3k: every hand-over is an exact copy (never Buffer#slice, which is a view whose .buffer may hold more).
          save: async () => exactBuffer(bytes),
          load: async (next) => { bytes = new Uint8Array(next.slice(0)); return bytes; },
          snapshot: () => bytes,
          same: (a, b) => a === b || Buffer.compare(Buffer.from(a as Uint8Array), Buffer.from(b as Uint8Array)) === 0,
        };
        let view = { conflict: null as null | { reason: string } };
        const sync = new FolioSync({
          getWorkingCopy: async () => {
            const wc = await c.hub.getWorkingCopy(c.docId);
            return { bytes: exactBuffer(wc.bytes), docRevision: wc.docRevision };
          },
          editorSave: (base, out) => c.hub.editorSave(c.docId, base, new Uint8Array(out)),
          ack: () => undefined,
        }, { set: (fn, ms) => setTimeout(fn, ms), clear: (h) => clearTimeout(h as NodeJS.Timeout) }, (v) => { view = v; });
        bytes = new Uint8Array(await sync.initialLoad());
        sync.attach(editor);
        const acks: Array<Promise<void>> = [];
        c.hub.setEditorFlushGate(async () => {
          const done = sync.onFlush(`f${run}`);
          acks.push(done);
          await done;
          return { pendingParaIds: [] };
        });
        const revisions: Array<Promise<void>> = [];
        const unsubscribe = c.hub.subscribe((event) => {
          if (event.type === 'doc:revision') revisions.push(sync.onRevision((event.payload as { docRevision: number }).docRevision));
        });
        const word = `L${run}`;
        const lawyerTypes = async () => {
          const input = bytes;
          const described = `length ${input.byteLength}, buffer ${input.buffer.byteLength}, offset ${input.byteOffset}`;
          try {
            bytes = await windowEdit(input, lawyerAnchor.anchorId, 'faktury', `faktury ${word}`, LAWYER);
          } catch (error) {
            // R3k (CI 47294244556): if the window's bytes are ever unreadable again, say what they were.
            throw new Error(`run ${run}: the window's bytes did not open (${described}; now ${input.byteLength}): ${error instanceof Error ? error.message : String(error)}`);
          }
          sync.onEdit();
        };
        const delay = (run % 5) * 15; // 0, 15, 30, 45, 60 ms after the agent's call starts
        const agent = call(c, 'propose_edit', { anchorId: agentAnchor.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Współbieżność' });
        await new Promise((resolve) => setTimeout(resolve, delay));
        await lawyerTypes();
        const result = await agent;
        await Promise.all([...acks, ...revisions]);
        await sync.save();
        await Promise.all(revisions);
        unsubscribe();
        const inHub = (await text((await c.hub.getWorkingCopy(c.docId)).bytes)).includes(word);
        const inWindow = (await text(bytes)).includes(word);
        if (inHub) saved += 1;
        else if (inWindow && view.conflict) conflicts += 1;
        else lost += 1;
        assert.ok(result.status === 'applied' || result.status === 'rejected');
      } finally {
        c.cleanup();
      }
    }
    console.log(`[${engine}] R3b concurrency, 20 runs: saved in hub ${saved}, kept in window with a message ${conflicts}, lost ${lost}`);
    assert.equal(lost, 0);
  });
}

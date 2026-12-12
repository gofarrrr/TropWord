import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import type { HubEvent } from './hub-types';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

async function makeHub(t: TestContext) {
  const dir = mkdtempSync(join(tmpdir(), 'lex-pr4-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Umowa najmu lokalu.</w:t></w:r></w:p></w:body></w:document>',
  );
  writeFileSync(join(dir, 'Umowa.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  return new LexDocxHubService(dir, 'r.pr. Jan Kowalski');
}

test('PR4: doc:state carries a per-document monotonic stateSeq and the hubEpoch on the envelope only', async (t) => {
  const hub = await makeHub(t);
  const events: HubEvent[] = [];
  hub.subscribe((e) => {
    if (e.type === 'doc:state') events.push(e);
  });

  const opened = await hub.openDocument('Umowa.docx');
  const docId = opened.docId;
  assert.equal(events.length, 1);
  assert.equal(events[0].stateSeq, 1);
  assert.equal(events[0].hubEpoch, hub.hubEpoch);
  assert.equal(hub.currentStateSeq(docId), 1);
  // The HTTP answer reuses the stamp of the emission that carried the same snapshot.
  assert.deepEqual(hub.stateStampOf(opened.snapshot), { stateSeq: 1, hubEpoch: hub.hubEpoch });
  // Envelope only: nothing leaks into the payload / snapshot (MCP inspect_document contract unchanged).
  const payload = events[0].payload as { snapshot: Record<string, unknown>; model: Record<string, unknown> };
  assert.equal('stateSeq' in payload, false);
  assert.equal('stateSeq' in payload.snapshot, false);
  assert.equal('hubEpoch' in payload.snapshot, false);
  const inspected = (await hub.executeMcpTool('inspect_document', { docId })) as Record<string, unknown>;
  assert.equal('stateSeq' in inspected, false);

  // setWorkMode: same docRevision, higher stateSeq.
  const before = opened.model.docRevision;
  const moded = await hub.setWorkMode(docId, 'draft');
  assert.equal(events.length, 2);
  assert.equal(moded.docRevision, before);
  assert.equal(events[1].stateSeq, 2);
  assert.equal(hub.currentStateSeq(docId), 2);

  // A snapshot never emitted has no stateSeq (the window then always applies it).
  const fresh = (await hub.executeMcpTool('inspect_document', { docId })) as never;
  assert.deepEqual(hub.stateStampOf(fresh), { hubEpoch: hub.hubEpoch });
  assert.equal(hub.currentStateSeq('unknown-doc'), 0);
});

test('PR4: every hub process has its own hubEpoch', async (t) => {
  const a = await makeHub(t);
  const b = await makeHub(t);
  assert.notEqual(a.hubEpoch, b.hubEpoch);
});

/**
 * R4g B6: the session log was cut to 100 entries in memory (and so in the sidecar), so the trace was lost. The whole log
 * stays: 500 entries survive a save and a restart of the hub, newest first, none missing.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { LexDocxHubService } from './hub-service';

test('R4g B6 500 session log entries survive a save and a restart, none is dropped', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-r4g-log-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski');
  await hub.ensureSampleContracts();
  const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
  const append = (hub as unknown as { appendLog: (docId: string, entry: { tool: string; status: 'applied'; summary: string }) => unknown }).appendLog.bind(hub);
  const before = hub.getSessionLogs(opened.docId).length;
  for (let index = 0; index < 500; index += 1) append(opened.docId, { tool: 'test', status: 'applied', summary: `wpis ${index}` });
  assert.equal(hub.getSessionLogs(opened.docId).length, before + 500, 'nothing is cut in memory');
  await hub.saveWorkingCopy(opened.docId);
  const restarted = new LexDocxHubService(dir, 'r.pr. Jan Kowalski');
  const again = await restarted.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
  const log = restarted.getSessionLogs(again.docId);
  assert.ok(log.length >= before + 500, `after the restart the log has ${log.length} entries`);
  const summaries = new Set(log.map((entry) => entry.summary));
  for (let index = 0; index < 500; index += 1) assert.ok(summaries.has(`wpis ${index}`), `entry ${index} survived`);
});

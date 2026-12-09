import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { createServer } from '../../server';
import { LexDocxHubService } from '../hub/hub-service';
import type { ExportOptions } from '../core/types';

/**
 * Every choice of the export screen reaches the hub through POST /api/documents/:docId/export (R4j review: the route
 * dropped the thread selection and the hidden-text decision, so the window's choices never arrived).
 */
const TOKEN = 'e'.repeat(64);

test('the export route passes every ExportOptions field to the hub', async (t) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-export-options-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  let received: ExportOptions | undefined;
  t.mock.method(LexDocxHubService.prototype, 'exportForClient', async (_docId: string, _mode: unknown, _author: string, options: ExportOptions) => {
    received = options;
    return { ok: true };
  });
  const hub = await createServer({ workspace, token: TOKEN, port: 0, serveUi: false });
  t.after(hub.close);
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const sent: Required<ExportOptions> = {
    assistantComments: 'exclude',
    includeAssistantCommentIds: ['cm_1'],
    includeAssistantCommentFingerprints: { cm_1: 'f1' },
    hiddenText: { action: 'keep', fingerprint: 'h1' },
    confirmFlaggedAcceptance: true,
    confirmedChangeIds: ['c1'],
    confirmedDocRevision: 3,
    confirmedFingerprints: { c1: 'x1' },
    overwrite: true,
  };
  const response = await fetch(`${origin}/api/documents/doc-1/export`, {
    method: 'POST',
    headers: { Origin: origin, 'X-LexDocx-Token': TOKEN, 'Content-Type': 'application/json' },
    body: JSON.stringify({ mode: 'redline', lawyerAuthor: 'r.pr. Jan Kowalski', ...sent }),
  });
  assert.equal(response.status, 200, await response.text());
  assert.deepEqual(received, sent);
});

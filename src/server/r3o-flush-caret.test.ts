/**
 * R3o S3 (server part): the caret a window names in its editor:flush-ack belongs to that window; when the window closes
 * before the flush ends (another window still answering), its caret is dropped from the combined answer, so a closed
 * window never blocks the assistant's operation in its former caret paragraph. Synthetic fixture only.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import JSZip from 'jszip';
import { WebSocket } from 'ws';
import { createServer } from '../../server';
import { documentParagraphPlaces } from '../core/ooxml-structure';
import { paraIdAt } from '../core/para-ids';
import { decodeXmlBytes } from '../core/xml-text';

const REPRO: { todo?: string } = {};
const LAWYER = 'r.pr. Jan Kowalski';
const fixture = fs.readFileSync(path.join(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx'));

interface Message { type: string; docId?: string; payload: Record<string, unknown> }

async function until<T>(events: T[], match: (event: T) => boolean, timeoutMs = 10_000): Promise<T> {
  const started = Date.now();
  for (;;) {
    const found = events.find(match);
    if (found) return found;
    if (Date.now() - started > timeoutMs) throw new Error('the expected event did not arrive');
    await new Promise((resolve) => setImmediate(resolve));
  }
}

test('R3o S3: a window that closed after naming its caret leaves no caret in the flush answer', REPRO, async (t) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-r3o-s3-'));
  fs.writeFileSync(path.join(workspace, 'umowa-lo.docx'), fixture);
  const token = 'c'.repeat(64);
  const hub = await createServer({ workspace, token, port: 0, serveUi: false, author: LAWYER, editorFlushTimeoutMs: 20_000 });
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const sockets: WebSocket[] = [];
  t.after(async () => {
    for (const ws of sockets) ws.terminate();
    await hub.close();
    fs.rmSync(workspace, { recursive: true, force: true });
  });
  const exchanged = await fetch(origin + '/api/auth/exchange', {
    method: 'POST', headers: { Origin: origin, 'Content-Type': 'application/json' }, body: JSON.stringify({ token: hub.issueLaunchToken() }),
  });
  const cookie = exchanged.headers.get('Set-Cookie')!.split(';')[0];
  const headers = { 'X-LexDocx-Token': token, Origin: origin, 'Content-Type': 'application/json' };
  const api = async (url: string, body: unknown) => (await (await fetch(origin + url, { method: 'POST', headers, body: JSON.stringify(body) })).json());
  const docId = (await api('/api/documents/open', { filePath: 'umowa-lo.docx' })).docId as string;
  const mcp = async (tool: string, args: Record<string, unknown>) => (await api('/api/mcp/call', { tool, args })).result;
  const { anchors } = await mcp('inspect_document', { docId }) as { anchors: Array<{ anchorId: string; visibleText: string }> };
  const anchorId = anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!.anchorId;
  const response = await fetch(`${origin}/api/documents/${docId}/working-copy`, { headers });
  const xml = decodeXmlBytes(await (await JSZip.loadAsync(new Uint8Array(await response.arrayBuffer()))).file('word/document.xml')!.async('uint8array'), false);
  const caretParaId = paraIdAt(xml, documentParagraphPlaces(xml).find((p) => p.anchorId === anchorId)!.start)!;
  assert.ok(caretParaId);

  const window = async (onFlush: (event: Message, ws: WebSocket, events: Message[]) => void | Promise<void>) => {
    const ws = new WebSocket(origin.replace(/^http/, 'ws') + '/ws', { headers: { Origin: origin, Cookie: cookie } });
    sockets.push(ws);
    const events: Message[] = [];
    ws.on('message', (raw) => {
      const event = JSON.parse(String(raw)) as Message;
      events.push(event);
      if (event.type === 'editor:flush') void onFlush(event, ws, events);
    });
    await new Promise((resolve, reject) => { ws.once('open', resolve); ws.once('error', reject); });
    ws.send(JSON.stringify({ type: 'subscribe', docId, flush: true }));
    await until(events, (event) => event.type === 'subscribed');
    return { ws, events };
  };
  // Window A names the caret, then closes before the flush ends.
  await window((event, ws) => {
    ws.send(JSON.stringify({ type: 'editor:flush-ack', docId, flushId: event.payload.flushId, pendingParaIds: [], caretParaId }));
    setTimeout(() => ws.close(), 50);
  });
  // Window B answers after the hub has seen A close (its client count drops to 1).
  await window(async (event, ws, events) => {
    await until(events, (e) => e.type === 'clients:count' && e.payload.count === 1);
    ws.send(JSON.stringify({ type: 'editor:flush-ack', docId, flushId: event.payload.flushId, pendingParaIds: [] }));
  });
  const result = await mcp('propose_edit', { docId, anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Test' }) as { status: string; reason?: string };
  assert.equal(result.status, 'applied', result.reason);
});

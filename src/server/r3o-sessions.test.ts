/**
 * R3o (Sol review of R3n D1): window sessions.
 * - B6: a persisted window session belongs to the workspace (case folder) it was issued for; a hub restarted on the same
 *   port and state directory over another workspace refuses it (401), so the window asks for a new link.
 * - S5: when a window session expires, the hub closes that session's WebSocket(s), and refuses writes (401) that carry
 *   the expired session cookie. The write token itself is the hub's process secret, shared with the MCP client and
 *   `--print-url`: a write with the token and no window cookie is not a window's write and stays accepted.
 * Synthetic data only.
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { WebSocket } from 'ws';
import { createServer } from '../../server';

const REPRO_B6: { todo?: string } = {};
const REPRO_S5: { todo?: string } = {};
const TOKEN = 'e'.repeat(64);

interface Started { origin: string; port: number; close(): Promise<void>; issueLaunchToken(): string }

async function start(t: TestContext, stateDir: string, workspace: string, port: number, extra: Record<string, unknown> = {}): Promise<Started> {
  const hub = await createServer({ workspace, token: TOKEN, port, serveUi: false, stateDir, persistBrowserSessions: true, ...extra } as Parameters<typeof createServer>[0]);
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  let closed = false;
  const close = async () => {
    if (closed) return;
    closed = true;
    await hub.close();
  };
  t.after(close);
  return { origin: `http://127.0.0.1:${address.port}`, port: address.port, close, issueLaunchToken: hub.issueLaunchToken };
}

async function login(hub: Started): Promise<string> {
  const response = await fetch(hub.origin + '/api/auth/exchange', {
    method: 'POST', headers: { 'Content-Type': 'application/json', Origin: hub.origin, Connection: 'close' }, body: JSON.stringify({ token: hub.issueLaunchToken() }),
  });
  assert.equal(response.status, 200);
  return response.headers.get('Set-Cookie')!.split(';')[0];
}

const bootstrap = (hub: Started, cookie: string) =>
  fetch(hub.origin + '/api/auth/bootstrap', { method: 'POST', headers: { Origin: hub.origin, Cookie: cookie, Connection: 'close' } });

/** A write (POST) with the write token, with or without the window's session cookie. */
const write = (hub: Started, cookie?: string) =>
  fetch(hub.origin + '/api/auth/launch', { method: 'POST', headers: { 'X-LexDocx-Token': TOKEN, Origin: hub.origin, Connection: 'close', ...(cookie ? { Cookie: cookie } : {}) } });

async function dirs(t: TestContext) {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r3o-'));
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  const stateDir = path.join(root, 'state');
  const workspace = path.join(root, 'ws-a');
  const other = path.join(root, 'ws-b');
  await fs.mkdir(workspace);
  await fs.mkdir(other);
  return { stateDir, workspace, other };
}

test('R3o B6: a window session is refused by a hub restarted on the same port over another workspace', REPRO_B6, async (t) => {
  const { stateDir, workspace, other } = await dirs(t);
  const first = await start(t, stateDir, workspace, 0);
  const cookie = await login(first);
  await first.close();
  const second = await start(t, stateDir, other, first.port);
  assert.equal((await bootstrap(second, cookie)).status, 401, 'another case folder: a new link is needed');
  await second.close();
  // The same workspace again (same real path through a symlink): the session is still that workspace's.
  const link = `${workspace}-link`;
  await fs.symlink(workspace, link);
  const third = await start(t, stateDir, link, first.port);
  assert.equal((await bootstrap(third, cookie)).status, 200, 'the same case folder keeps the session');
});

test('R3o S5: an expired window session closes its WebSocket and its writes are refused', REPRO_S5, async (t) => {
  const { stateDir, workspace } = await dirs(t);
  const hub = await start(t, stateDir, workspace, 0, { browserSessionTtlMs: 800 });
  const cookie = await login(hub);
  const ws = new WebSocket(hub.origin.replace(/^http/, 'ws') + '/ws', { headers: { Origin: hub.origin, Cookie: cookie } });
  t.after(() => ws.terminate());
  await new Promise((resolve, reject) => { ws.once('open', resolve); ws.once('error', reject); });
  assert.equal((await write(hub, cookie)).status, 200, 'a live session writes');
  const closed = new Promise<number>((resolve) => ws.once('close', (code) => resolve(code)));
  const timeout = new Promise<'open'>((resolve) => setTimeout(() => resolve('open'), 3000).unref());
  const outcome = await Promise.race([closed, timeout]);
  assert.notEqual(outcome, 'open', 'the hub closed the expired session\'s WebSocket');
  assert.equal((await write(hub, cookie)).status, 401, 'a write that carries the expired session cookie is refused');
  assert.equal((await bootstrap(hub, cookie)).status, 401);
  assert.equal((await write(hub)).status, 200, 'the token without a window cookie (MCP client) still writes');
});

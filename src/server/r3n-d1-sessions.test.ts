/**
 * R3n D1 (owner decision D1): window sessions survive a hub restart. The hub stores only SHA-256 hashes of the browser
 * session ids, with their expiry (about 12 h), in a file of its state directory readable only by the owner (0600); a
 * restarted hub on the same port accepts the cookie of the window (bootstrap), so the lawyer never needs the launch
 * URL with its token again (it would end up in bookmarks). An expired session is refused.
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createServer } from '../../server';

const REPRO: { todo?: string } = {};
const TOKEN = 'd'.repeat(64);

interface Started { origin: string; port: number; close(): Promise<void>; issueLaunchToken(): string }

async function start(t: TestContext, stateDir: string, workspace: string, port: number, extra: Record<string, unknown> = {}): Promise<Started> {
  // The CLI hub persists sessions; createServer does it on request (tests never write to the user's state directory).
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
  return { origin: `http://127.0.0.1:${address.port}`, port: address.port, close, issueLaunchToken: (hub as unknown as Started).issueLaunchToken };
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

async function dirs(t: TestContext) {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-d1-'));
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  const stateDir = path.join(root, 'state');
  const workspace = path.join(root, 'ws');
  await fs.mkdir(workspace);
  return { root, stateDir, workspace };
}

test('R3n D1: a window session survives a hub restart on the same port; the file holds only hashes, mode 0600', REPRO, async (t) => {
  const { root, stateDir, workspace } = await dirs(t);
  const first = await start(t, stateDir, workspace, 0);
  const cookie = await login(first);
  assert.equal((await bootstrap(first, cookie)).status, 200);
  await first.close();
  const second = await start(t, stateDir, workspace, first.port);
  const again = await bootstrap(second, cookie);
  assert.equal(again.status, 200, 'the restarted hub accepts the window session');
  const files = (await fs.readdir(stateDir)).filter((name) => name.startsWith('browser-sessions'));
  assert.equal(files.length, 1, files.join(', '));
  const file = path.join(stateDir, files[0]);
  if (process.platform !== 'win32') assert.equal((await fs.stat(file)).mode & 0o777, 0o600);
  const stored = await fs.readFile(file, 'utf8');
  const id = decodeURIComponent(cookie.split('=')[1]);
  assert.ok(!stored.includes(id), 'the session id itself is never stored');
  assert.ok(!stored.includes(TOKEN), 'the write token is never stored');
  assert.ok(root);
});

test('R3n D1: an expired session is refused after a restart', REPRO, async (t) => {
  const { stateDir, workspace } = await dirs(t);
  const first = await start(t, stateDir, workspace, 0, { browserSessionTtlMs: 200 });
  const cookie = await login(first);
  await first.close();
  await new Promise((resolve) => setTimeout(resolve, 300));
  const second = await start(t, stateDir, workspace, first.port, { browserSessionTtlMs: 200 });
  assert.equal((await bootstrap(second, cookie)).status, 401);
});

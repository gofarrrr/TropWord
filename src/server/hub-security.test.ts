import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';
import { browserOpenCommand } from '../hub/open-browser';
import { spawnHubProcess } from './hub-process';

const packageRoot = fileURLToPath(new URL('../../', import.meta.url));
const TOKEN = 'b'.repeat(64);
const MARKER = 'SEKRET-UMOWY-RH1';

async function get(origin: string, pathname: string) {
  const response = await fetch(origin + pathname);
  return { status: response.status, body: Buffer.from(await response.arrayBuffer()).toString('latin1') };
}

function assertNoLeak(result: { status: number; body: string }, label: string) {
  assert.ok(!result.body.includes(MARKER), `${label}: treść dokumentu została wydana (HTTP ${result.status})`);
  assert.ok(!result.body.includes(TOKEN), `${label}: token został wydany (HTTP ${result.status})`);
}

test('RH1 normal mode serves only the built UI: no token file, no workspace files, token kept out of the served tree', async (t: TestContext) => {
  const cwd = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh1-'));
  const stateDir = path.join(cwd, 'state');
  const uiDir = path.join(cwd, 'ui-dist');
  const workspace = path.join(cwd, 'sprawy');
  await fs.mkdir(uiDir);
  await fs.mkdir(workspace);
  await fs.writeFile(path.join(uiDir, 'index.html'), '<!doctype html><title>UI-DIST</title>');
  await fs.writeFile(path.join(workspace, 'Umowa_testowa.docx'), MARKER);
  await fs.writeFile(path.join(workspace, 'Umowa_testowa.asystent.session.json'), `{"x":"${MARKER}"}`);
  const hub = await spawnHubProcess(['--port', '0', '--no-open', '--workspace', workspace], {
    cwd, env: { LEX_HUB_TOKEN: TOKEN, LEX_HUB_STATE_DIR: stateDir, LEX_UI_DIR: uiDir },
  });
  t.after(async () => { await hub.stop(); await fs.rm(cwd, { recursive: true, force: true }); });

  for (const pathname of [
    '/.lex-docx-hub.token',
    '/sprawy/Umowa_testowa.docx',
    '/sprawy/Umowa_testowa.asystent.session.json',
    '/Umowa_testowa.docx',
    '/state/hub-' + hub.port + '.json',
    '/@fs' + workspace + '/Umowa_testowa.docx',
    '/%2e%2e/sprawy/Umowa_testowa.docx',
  ]) {
    const result = await get(hub.origin, pathname);
    assertNoLeak(result, pathname);
    assert.ok([400, 401, 403, 404].includes(result.status), `${pathname}: oczekiwano 4xx, jest ${result.status}`);
  }
  const ui = await get(hub.origin, '/');
  assert.equal(ui.status, 200);
  assert.match(ui.body, /UI-DIST/, 'w trybie normalnym / musi być zbudowanym interfejsem z katalogu UI');
  await assert.rejects(fs.access(path.join(cwd, '.lex-docx-hub.token')), 'token nie może leżeć w katalogu roboczym procesu');

  const descriptorPath = path.join(stateDir, `hub-${hub.port}.json`);
  const descriptor = JSON.parse(await fs.readFile(descriptorPath, 'utf8'));
  assert.equal(descriptor.port, hub.port);
  assert.equal(descriptor.token, TOKEN);
  assert.equal((await fs.stat(descriptorPath)).mode & 0o777, 0o600, 'plik tokenu ma mieć prawa 0600');
  assert.equal((await fs.stat(stateDir)).mode & 0o777, 0o700, 'katalog stanu ma mieć prawa 0700');

  await hub.stop();
  await assert.rejects(fs.access(descriptorPath), 'plik tokenu ma zniknąć po zamknięciu huba');
});

test('RH1 explicit --dev mode (Vite) still never serves workspace documents, session files or the token', async (t: TestContext) => {
  const cwd = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh1-dev-'));
  const stateDir = path.join(cwd, 'state');
  const workspace = await fs.mkdtemp(path.join(packageRoot, '.rh1-dev-workspace-'));
  await fs.writeFile(path.join(workspace, 'Umowa_testowa.docx'), MARKER);
  await fs.writeFile(path.join(workspace, 'Umowa_testowa.asystent.session.json'), `{"x":"${MARKER}"}`);
  // The pre-fix hub dropped its token into the process cwd; running from the package root proves that leak.
  const hub = await spawnHubProcess(['--dev', '--port', '0', '--no-open', '--workspace', workspace], {
    cwd: packageRoot, env: { LEX_HUB_TOKEN: TOKEN, LEX_HUB_STATE_DIR: stateDir },
  });
  t.after(async () => {
    await hub.stop();
    await fs.rm(workspace, { recursive: true, force: true });
    await fs.rm(cwd, { recursive: true, force: true });
    await fs.rm(path.join(packageRoot, '.lex-docx-hub.token'), { force: true });
  });
  const workspaceName = path.basename(workspace);
  for (const pathname of [
    '/.lex-docx-hub.token',
    `/${workspaceName}/Umowa_testowa.docx`,
    `/${workspaceName}/Umowa_testowa.asystent.session.json`,
    `/@fs${workspace}/Umowa_testowa.docx`,
    `/@fs${packageRoot}.lex-docx-hub.token`,
  ]) {
    assertNoLeak(await get(hub.origin, pathname), pathname);
  }
  const index = await get(hub.origin, '/');
  assert.equal(index.status, 200);
  assert.match(index.body, /\/src\/main\.tsx/, 'tryb --dev ma serwować interfejs Vite z katalogu pakietu');
});

interface LaunchHub {
  origin: string;
  token: string;
  issueLaunchToken?: () => string;
}

async function startInProcessHub(t: TestContext, extra: Record<string, unknown> = {}): Promise<LaunchHub> {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh2-'));
  const options = { workspace, token: TOKEN, port: 0, serveUi: false, ...extra };
  const hub = await createServer(options);
  t.after(async () => {
    await hub.close();
    await fs.rm(workspace, { recursive: true, force: true });
  });
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  return { origin: `http://127.0.0.1:${address.port}`, token: TOKEN, issueLaunchToken: (hub as unknown as LaunchHub).issueLaunchToken };
}

function exchange(origin: string, token: string) {
  return fetch(origin + '/api/auth/exchange', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin },
    body: JSON.stringify({ token }),
  });
}

test('RH2 bootstrap never hands out the token on a matching Origin header alone', async (t: TestContext) => {
  const { origin, token } = await startInProcessHub(t);
  const port = new URL(origin).port;
  for (const method of ['GET', 'POST']) {
    const variants: Array<Record<string, string>> = [
      { Origin: origin },
      { Origin: origin, 'Sec-Fetch-Site': 'same-origin' },
      { Origin: origin, Cookie: `lex_docx_session_${port}=${'c'.repeat(64)}` },
      { Origin: origin, Cookie: `lex_docx_session_1=${token}` },
    ];
    for (const headers of variants) {
      const response = await fetch(origin + '/api/auth/bootstrap', { method, headers });
      const body = await response.text();
      assert.equal(response.status, 401, `${method} ${JSON.stringify(headers)}`);
      assert.ok(!body.includes(token), 'odpowiedź 401 nie może zawierać tokenu');
      assert.equal(response.headers.get('Set-Cookie'), null);
    }
  }
});

test('RH2 only a one-time launch token is exchanged for the session cookie, and only once', async (t: TestContext) => {
  const hub = await startInProcessHub(t);
  assert.equal(typeof hub.issueLaunchToken, 'function', 'hub musi wydawać jednorazowy token startowy');
  const refused = await exchange(hub.origin, hub.token);
  assert.equal(refused.status, 401, 'token sesji nie jest tokenem startowym');
  assert.equal(refused.headers.get('Set-Cookie'), null);

  const launch = hub.issueLaunchToken!();
  assert.match(launch, /^[a-f0-9]{64}$/);
  assert.notEqual(launch, hub.token);
  const accepted = await exchange(hub.origin, launch);
  assert.equal(accepted.status, 200);
  const cookie = accepted.headers.get('Set-Cookie')!;
  assert.match(cookie, new RegExp(`^lex_docx_session_${new URL(hub.origin).port}=[a-f0-9]{64}; Path=/; HttpOnly; SameSite=Strict$`));
  assert.ok(!cookie.includes(hub.token));
  assert.equal((await accepted.json()).token, hub.token);

  assert.equal((await exchange(hub.origin, launch)).status, 401, 'token startowy jest jednorazowy');

  const boot = await fetch(hub.origin + '/api/auth/bootstrap', { headers: { Origin: hub.origin, Cookie: cookie.split(';')[0] } });
  assert.equal(boot.status, 200);
  assert.equal((await boot.json()).token, hub.token);
});

test('RH2 an expired launch token is refused', async (t: TestContext) => {
  const hub = await startInProcessHub(t, { launchTokenTtlMs: 20 });
  assert.equal(typeof hub.issueLaunchToken, 'function', 'hub musi wydawać jednorazowy token startowy');
  const launch = hub.issueLaunchToken!();
  await new Promise((resolve) => setTimeout(resolve, 80));
  assert.equal((await exchange(hub.origin, launch)).status, 401);
});

test('RH2 the started hub prints a URL with the one-time token in the fragment', async (t: TestContext) => {
  const cwd = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh2-cli-'));
  const uiDir = path.join(cwd, 'ui');
  await fs.mkdir(uiDir);
  await fs.writeFile(path.join(uiDir, 'index.html'), '<!doctype html><title>UI</title>');
  const hub = await spawnHubProcess(['--port', '0', '--no-open', '--workspace', path.join(cwd, 'sprawy')], {
    cwd, env: { LEX_HUB_TOKEN: TOKEN, LEX_HUB_STATE_DIR: path.join(cwd, 'state'), LEX_UI_DIR: uiDir },
  });
  t.after(async () => { await hub.stop(); await fs.rm(cwd, { recursive: true, force: true }); });
  const urlPattern = new RegExp(`${hub.origin.replace(/[.]/g, '\\.')}/#token=([a-f0-9]{64})`);
  for (let i = 0; i < 50 && !urlPattern.test(hub.output()); i++) await new Promise((resolve) => setTimeout(resolve, 100));
  const match = hub.output().match(urlPattern);
  assert.ok(match, `hub musi wypisać adres z jednorazowym tokenem we fragmencie, a wypisał:\n${hub.output()}`);
  assert.notEqual(match[1], TOKEN);
  assert.equal((await exchange(hub.origin, match[1])).status, 200);
  assert.equal((await exchange(hub.origin, match[1])).status, 401);
  assert.equal((await fetch(hub.origin + '/api/auth/bootstrap', { headers: { Origin: hub.origin } })).status, 401);
});

test('RH2 /api/auth/launch needs the session token and returns a fresh one-time URL', async (t: TestContext) => {
  const hub = await startInProcessHub(t);
  const anonymous = await fetch(hub.origin + '/api/auth/launch', { method: 'POST', headers: { Origin: hub.origin } });
  assert.equal(anonymous.status, 401);
  const response = await fetch(hub.origin + '/api/auth/launch', { method: 'POST', headers: { 'X-LexDocx-Token': hub.token } });
  assert.equal(response.status, 200);
  const { url } = await response.json();
  const match = String(url).match(/^(http:\/\/127\.0\.0\.1:\d+)\/#token=([a-f0-9]{64})$/);
  assert.ok(match, url);
  assert.equal(match[1], hub.origin);
  assert.notEqual(match[2], hub.token);
  assert.equal((await exchange(hub.origin, match[2])).status, 200);
  assert.equal((await exchange(hub.origin, match[2])).status, 401);
});

test('RH2 the browser opener uses the platform command and passes the URL as a single argument', () => {
  const url = 'http://127.0.0.1:43123/#token=abc';
  assert.deepEqual(browserOpenCommand('darwin', url), { command: 'open', args: [url] });
  assert.deepEqual(browserOpenCommand('linux', url), { command: 'xdg-open', args: [url] });
  assert.equal(browserOpenCommand('win32', url).command, 'cmd');
});

test('RH7 the session cookie is a browser-session id: reads work with it, but it is never a write token', async (t: TestContext) => {
  const hub = await startInProcessHub(t);
  assert.equal(typeof hub.issueLaunchToken, 'function', 'hub musi wydawać jednorazowy token startowy');
  const exchanged = await exchange(hub.origin, hub.issueLaunchToken!());
  assert.equal(exchanged.status, 200);
  const setCookie = exchanged.headers.get('Set-Cookie')!;
  const port = new URL(hub.origin).port;
  const match = setCookie.match(new RegExp(`^lex_docx_session_${port}=([^;]+); Path=/; HttpOnly; SameSite=Strict$`));
  assert.ok(match, setCookie);
  const cookieValue = decodeURIComponent(match[1]);
  assert.notEqual(cookieValue, hub.token, 'ciasteczko nie może być tokenem zapisu');
  assert.ok(!setCookie.includes(hub.token));
  assert.equal((await exchanged.json()).token, hub.token, 'token zapisu wraca w treści odpowiedzi wymiany');

  // Reading with the cookie works (page reload, downloads).
  const cookie = `lex_docx_session_${port}=${cookieValue}`;
  assert.equal((await fetch(hub.origin + '/api/workspace/files', { headers: { Cookie: cookie } })).status, 200);
  // The cookie value is refused wherever the real token is accepted.
  const asHeaders: Array<Record<string, string>> = [
    { 'X-LexDocx-Token': cookieValue },
    { Authorization: `Bearer ${cookieValue}` },
  ];
  for (const headers of asHeaders) {
    assert.equal((await fetch(hub.origin + '/api/workspace/files', { headers })).status, 401, JSON.stringify(headers));
    const write = await fetch(hub.origin + '/api/mcp/call', {
      method: 'POST', headers: { ...headers, 'Content-Type': 'application/json' }, body: JSON.stringify({ tool: 'list_workspace_files' }),
    });
    assert.equal(write.status, 401, JSON.stringify(headers));
  }
  // Bootstrap with the cookie returns the write token.
  const boot = await fetch(hub.origin + '/api/auth/bootstrap', { headers: { Origin: hub.origin, Cookie: cookie } });
  assert.equal(boot.status, 200);
  assert.equal((await boot.json()).token, hub.token);
  // A cookie that carries the write token itself is not a browser session.
  const forgedCookie = `lex_docx_session_${port}=${hub.token}`;
  assert.equal((await fetch(hub.origin + '/api/auth/bootstrap', { headers: { Origin: hub.origin, Cookie: forgedCookie } })).status, 401);
  assert.equal((await fetch(hub.origin + '/api/workspace/files', { headers: { Cookie: forgedCookie } })).status, 401);
});

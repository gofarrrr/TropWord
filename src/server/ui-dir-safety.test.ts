import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';

const packageRoot = fileURLToPath(new URL('../../', import.meta.url));
const MARKER = 'SEKRET-RH12';

async function tmp(t: TestContext): Promise<string> {
  const dir = await fs.realpath(await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh12-')));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  return dir;
}

async function expectRefusal(options: Record<string, unknown>, message: string) {
  let hub: Awaited<ReturnType<typeof createServer>> | undefined;
  try {
    hub = await createServer({ port: 0, token: '2'.repeat(64), ...options });
  } catch (error) {
    assert.equal((error as Error).message, message);
    return;
  }
  await hub.close();
  assert.fail(`hub wystartował, a miał odmówić: ${message}`);
}

const uiRefusal = (ui: string, other: string, what: string, risk: string) =>
  `Odmowa startu: katalog interfejsu „${ui}” i ${what} „${other}” nakładają się (jeden zawiera drugi, sprawdzono po realpath); ${risk} mogłyby zostać wydane przez HTTP.`;

test('RH12 the UI directory must not contain, or sit inside, the workspace or the state directory', async (t: TestContext) => {
  const base = await tmp(t);
  const ui = path.join(base, 'ui');
  await fs.mkdir(ui);
  await fs.writeFile(path.join(ui, 'index.html'), '<!doctype html><title>UI</title>');
  const inside = path.join(ui, 'sprawy');
  await fs.mkdir(inside);
  await expectRefusal({ workspace: inside, uiDir: ui, serveUi: true }, uiRefusal(ui, inside, 'katalog roboczy', 'pliki spraw'));
  await expectRefusal({ workspace: base, uiDir: ui, serveUi: true }, uiRefusal(ui, base, 'katalog roboczy', 'pliki spraw'));
  await expectRefusal({ workspace: ui, uiDir: ui, serveUi: true }, uiRefusal(ui, ui, 'katalog roboczy', 'pliki spraw'));
  const state = path.join(ui, 'stan');
  await expectRefusal(
    { workspace: path.join(base, 'inne-sprawy'), stateDir: state, uiDir: ui, serveUi: true },
    uiRefusal(ui, state, 'katalog stanu huba', 'token i pliki odnajdywania'),
  );
});

test('RH12 a symlink inside the UI directory that leaves it is a 404, never the target file', async (t: TestContext) => {
  const base = await tmp(t);
  const ui = path.join(base, 'ui');
  const outside = path.join(base, 'poza');
  await fs.mkdir(ui);
  await fs.mkdir(outside);
  await fs.writeFile(path.join(ui, 'index.html'), '<!doctype html><title>UI-OK</title>');
  await fs.writeFile(path.join(ui, 'wewnatrz.txt'), 'wewnatrz');
  await fs.writeFile(path.join(outside, 'sekret.txt'), MARKER);
  await fs.symlink(path.join(outside, 'sekret.txt'), path.join(ui, 'wyciek.txt'));
  await fs.symlink(outside, path.join(ui, 'katalog'));
  await fs.symlink(path.join(ui, 'wewnatrz.txt'), path.join(ui, 'alias.txt'));
  const hub = await createServer({ workspace: path.join(base, 'sprawy'), uiDir: ui, port: 0, token: '2'.repeat(64) });
  t.after(hub.close);
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  for (const pathname of ['/wyciek.txt', '/katalog/sekret.txt', '/%77yciek.txt']) {
    const response = await fetch(origin + pathname);
    assert.ok(!(await response.text()).includes(MARKER), pathname);
    assert.equal(response.status, 404, pathname);
  }
  assert.match(await (await fetch(origin + '/')).text(), /UI-OK/);
  const alias = await fetch(origin + '/alias.txt');
  assert.equal(alias.status, 200, 'dowiązanie wewnątrz katalogu interfejsu jest dozwolone');
  assert.equal(await alias.text(), 'wewnatrz');
});

test('RH12 --dev refuses a workspace that is the package, contains it, or overlaps its public/ directory', async (t: TestContext) => {
  const refusal = (workspace: string) =>
    `Odmowa startu w trybie --dev: katalog roboczy „${workspace}” nakłada się na katalog pakietu „${packageRoot.replace(/\/$/, '')}” ` +
    'lub jego katalog public/ (sprawdzono po realpath); Vite mógłby wydać pliki spraw.';
  const base = await tmp(t);
  await expectRefusal({ workspace: packageRoot.replace(/\/$/, ''), dev: true }, refusal(packageRoot.replace(/\/$/, '')));
  await expectRefusal({ workspace: path.dirname(packageRoot.replace(/\/$/, '')), dev: true }, refusal(path.dirname(packageRoot.replace(/\/$/, ''))));
  const publicDir = path.join(packageRoot, 'public');
  await expectRefusal({ workspace: publicDir, dev: true }, refusal(publicDir));
  const inPublic = path.join(publicDir, 'sprawy-rh12');
  t.after(() => fs.rm(inPublic, { recursive: true, force: true })); // pre-fix the hub creates it
  await expectRefusal({ workspace: inPublic, dev: true }, refusal(inPublic));
  assert.ok(base);
});

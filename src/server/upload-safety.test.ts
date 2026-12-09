import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';
import { generateSampleDocxBytes } from '../core/sample-contracts';
import { LexDocxHubService } from '../hub/hub-service';

const TOKEN = '1'.repeat(64);

async function samples() {
  const [a, b] = await generateSampleDocxBytes();
  return { a: Buffer.from(a.bytes), b: Buffer.from(b.bytes) };
}

async function newHub(t: TestContext) {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh10-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  return { workspace, hub: new LexDocxHubService(workspace) };
}

const roles: Record<string, string> = {
  '.klient.docx': 'wersję ze śledzonymi zmianami dla drugiej strony',
  '.final.docx': 'wersję czystą do podpisu',
  '.asystent.docx': 'kopię roboczą edytora',
};

function derivedRefusal(fileName: string, ending: string): string {
  return `nie zapisano: nazwa pliku „${fileName}” kończy się na „${ending}” ` +
    '(sprawdzono wyłącznie końcówkę nazwy, bez względu na wielkość liter). ' +
    `TropWord zapisuje takie pliki jako ${roles[ending.toLowerCase()]}, więc wgranie pod tą nazwą mogłoby ją zastąpić; ` +
    'plik nie został zapisany. Zmień nazwę wgrywanego pliku.';
}

async function existsRefusal(file: string): Promise<string> {
  const stat = await fs.stat(file);
  return `Plik „${path.basename(file)}” już istnieje w katalogu roboczym (rozmiar ${stat.size} B, zmieniony ${stat.mtime.toISOString()}); ` +
    'nie nadpisano go. Zmień nazwę wgrywanego pliku.';
}

test('RH10 an upload named like a derived file is refused before anything is written', async (t: TestContext) => {
  const { workspace, hub } = await newHub(t);
  const { a } = await samples();
  for (const [name, ending] of [
    ['Umowa.final.docx', '.final.docx'], ['Umowa.klient.docx', '.klient.docx'],
    ['Umowa.asystent.docx', '.asystent.docx'], ['Umowa.FINAL.DOCX', '.FINAL.DOCX'],
  ]) {
    await assert.rejects(hub.saveUploadedDocx(name, a), { message: derivedRefusal(name, ending) });
  }
  assert.deepEqual(await fs.readdir(workspace), []);
});

test('RH10 an upload never replaces an existing file without explicit consent, and says which file exists', async (t: TestContext) => {
  const { workspace, hub } = await newHub(t);
  const { a, b } = await samples();
  const target = path.join(workspace, 'Umowa.docx');
  await fs.writeFile(target, a);
  const before = await fs.readFile(target);
  await assert.rejects(hub.saveUploadedDocx('Umowa.docx', b), { message: await existsRefusal(target) });
  assert.deepEqual(await fs.readFile(target), before);
  assert.deepEqual(await fs.readdir(workspace), ['Umowa.docx']);

  // Explicit consent replaces the file.
  const save = hub.saveUploadedDocx as unknown as (name: string, data: Buffer, options: { overwrite: boolean }) => Promise<unknown>;
  await save.call(hub, 'Umowa.docx', b, { overwrite: true });
  assert.deepEqual(await fs.readFile(target), b);
});

test('RH10 over HTTP: refusal is 400 with the sentence, the X-LexDocx-Overwrite header gives consent', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh10-http-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  const { a, b } = await samples();
  const target = path.join(workspace, 'Umowa.docx');
  await fs.writeFile(target, a);
  const hub = await createServer({ workspace, token: TOKEN, port: 0, serveUi: false });
  t.after(hub.close);
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const upload = (name: string, body: Buffer, extra: Record<string, string> = {}) => fetch(origin + '/api/workspace/upload', {
    method: 'POST',
    headers: { Origin: origin, 'X-LexDocx-Token': TOKEN, 'Content-Type': 'application/octet-stream', 'X-File-Name': encodeURIComponent(name), ...extra },
    body: new Uint8Array(body),
  });
  const refused = await upload('Umowa.docx', b);
  assert.equal(refused.status, 400);
  assert.deepEqual(await refused.json(), { error: await existsRefusal(target) });
  assert.deepEqual(await fs.readFile(target), a);

  const derived = await upload('Umowa.final.docx', b);
  assert.equal(derived.status, 400);
  assert.deepEqual(await derived.json(), { error: derivedRefusal('Umowa.final.docx', '.final.docx') });
  assert.deepEqual((await fs.readdir(workspace)).sort(), ['Umowa.docx']);

  const consented = await upload('Umowa.docx', b, { 'X-LexDocx-Overwrite': 'yes' });
  assert.equal(consented.status, 200);
  assert.deepEqual(await fs.readFile(target), b);
});

test('RH10 Windows device names are refused as upload names (also with a further extension)', async (t: TestContext) => {
  const { workspace, hub } = await newHub(t);
  const { a } = await samples();
  for (const [name, device] of [['CON.docx', 'CON'], ['nul.docx', 'nul'], ['Com1.docx', 'Com1'], ['LPT9.docx', 'LPT9'], ['aux.umowa.docx', 'aux']]) {
    await assert.rejects(hub.saveUploadedDocx(name, a), {
      message: `Nazwa pliku „${name}” zaczyna się od nazwy urządzenia systemu Windows „${device}”; nie zapisano pliku. Zmień nazwę.`,
    });
  }
  assert.deepEqual(await fs.readdir(workspace), []);
  assert.equal((await hub.saveUploadedDocx('Console.docx', a)).fileName, 'Console.docx');
});

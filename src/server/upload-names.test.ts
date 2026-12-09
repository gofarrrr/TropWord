import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';
import { generateSampleDocxBytes } from '../core/sample-contracts';
import { attachmentDisposition } from '../hub/file-names';
import { LexDocxHubService } from '../hub/hub-service';

const TOKEN = 'e'.repeat(64);

async function sampleBytes(): Promise<Buffer> {
  const [sample] = await generateSampleDocxBytes();
  return Buffer.from(sample.bytes);
}

async function newHub(t: TestContext) {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh5-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  return { workspace, hub: new LexDocxHubService(workspace) };
}

test('RH5 an uploaded file keeps Polish letters, dashes, § and parentheses in its name (NFC)', async (t: TestContext) => {
  const { workspace, hub } = await newHub(t);
  const bytes = await sampleBytes();
  const cases: Array<[string, string]> = [
    ['Umowa o współpracy – wzór (§ 1).docx', 'Umowa o współpracy – wzór (§ 1).docx'],
    ['Żółć gęślą jaźń.docx', 'Żółć gęślą jaźń.docx'],
    // Decomposed (NFD) input from a macOS file picker is stored composed (NFC).
    ['Umowa o wspo\u0301łpracy.docx', 'Umowa o współpracy.docx'],
    ["Aneks nr 2 – 'Dostawa' [projekt].docx", "Aneks nr 2 – 'Dostawa' [projekt].docx"],
  ];
  for (const [input, expected] of cases) {
    const saved = await hub.saveUploadedDocx(input, bytes);
    assert.equal(saved.fileName, expected, input);
    assert.equal(saved.relativePath, expected);
    assert.ok((await fs.readdir(workspace)).includes(expected), `${expected} nie leży w katalogu`);
  }
});

test('RH5 only characters that are unsafe in a path are replaced, and directories are dropped from the name', async (t: TestContext) => {
  const { workspace, hub } = await newHub(t);
  const bytes = await sampleBytes();
  const cases: Array<[string, string]> = [
    ['../../etc/Umowa.docx', 'Umowa.docx'],
    ['C:\\Users\\jan\\Umowa najmu.docx', 'Umowa najmu.docx'],
    ['a:b*c?d"e<f>g|h.docx', 'a_b_c_d_e_f_g_h.docx'],
    ['Umowa\u0000zero.docx', 'Umowa_zero.docx'],
    ['Umowa\ttab\nnl.docx', 'Umowa_tab_nl.docx'],
    // Right-to-left override would make the extension look like something else in a file list.
    ['Umowa\u202Efdp.docx', 'Umowa_fdp.docx'],
  ];
  for (const [input, expected] of cases) {
    const saved = await hub.saveUploadedDocx(input, bytes);
    assert.equal(saved.fileName, expected, JSON.stringify(input));
  }
  const names = await fs.readdir(workspace);
  for (const [, expected] of cases) assert.ok(names.includes(expected), expected);
  assert.equal(names.filter((name) => !name.endsWith('.docx')).length, 0);
});

test('RH5 names that cannot be a document name are refused with a sentence that says why', async (t: TestContext) => {
  const { workspace, hub } = await newHub(t);
  const bytes = await sampleBytes();
  await assert.rejects(hub.saveUploadedDocx('Umowa.pdf', bytes), { message: 'Obsługiwane są wyłącznie pliki w formacie .docx.' });
  await assert.rejects(hub.saveUploadedDocx('.docx', bytes), { message: 'Nazwa pliku „.docx” nie ma części przed rozszerzeniem.' });
  await assert.rejects(hub.saveUploadedDocx('/.docx', bytes), { message: 'Nazwa pliku „.docx” nie ma części przed rozszerzeniem.' });
  const long = `${'ł'.repeat(101)}.docx`; // 202 + 5 bytes in UTF-8
  await assert.rejects(hub.saveUploadedDocx(long, bytes), {
    message: `Nazwa pliku ma ${Buffer.byteLength(long)} bajtów (UTF-8); limit to 200 bajtów.`,
  });
  assert.deepEqual(await fs.readdir(workspace), []);
});

test('RH5 Content-Disposition carries an ASCII fallback and the exact name, without header-breaking characters', () => {
  assert.equal(
    attachmentDisposition('Umowa o współpracy – wzór.docx'),
    `attachment; filename="Umowa o wsp__pracy _ wz_r.docx"; filename*=UTF-8''${encodeURIComponent('Umowa o współpracy – wzór.docx')}`,
  );
  const hostile = attachmentDisposition('a"b\r\nSet-Cookie: x\'(1)*.docx');
  assert.ok(!/[\r\n]/.test(hostile), 'brak łamania nagłówka');
  assert.ok(hostile.includes("filename*=UTF-8''a%22b%0D%0ASet-Cookie%3A%20x%27%281%29%2A.docx"), hostile);
});

test('RH5 upload over HTTP keeps the Polish name through open, listing and download', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh5-http-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  const hub = await createServer({ workspace, token: TOKEN, port: 0, serveUi: false });
  t.after(hub.close);
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const headers = { Origin: origin, 'X-LexDocx-Token': TOKEN };
  const name = 'Umowa o współpracy – wzór.docx';
  const uploaded = await fetch(origin + '/api/workspace/upload', {
    method: 'POST',
    headers: { ...headers, 'Content-Type': 'application/octet-stream', 'X-File-Name': encodeURIComponent(name) },
    body: new Uint8Array(await sampleBytes()),
  });
  assert.equal(uploaded.status, 200);
  const body = await uploaded.json();
  assert.equal(body.file.fileName, name);
  assert.equal(body.model.fileName, name);
  const listed = await (await fetch(origin + '/api/workspace/files', { headers })).json();
  assert.deepEqual(listed.files.map((file: { fileName: string }) => file.fileName), [name]);
  const download = await fetch(`${origin}/api/workspace/download/${encodeURIComponent(name)}`, { headers });
  assert.equal(download.status, 200);
  const disposition = download.headers.get('Content-Disposition')!;
  assert.ok(disposition.includes(`filename*=UTF-8''${encodeURIComponent(name)}`), disposition);
  assert.equal((await download.arrayBuffer()).byteLength, (await fs.stat(path.join(workspace, name))).size);
});

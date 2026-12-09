import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';
import { generateSampleDocxBytes } from '../core/sample-contracts';
import { LexDocxHubService } from './hub-service';

async function setup(t: TestContext, names: string[]) {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh6-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  const [sample] = await generateSampleDocxBytes();
  for (const name of names) await fs.writeFile(path.join(workspace, name), sample.bytes);
  return { workspace, hub: new LexDocxHubService(workspace) };
}

const roles: Record<string, string> = {
  '.klient.docx': 'wersję ze śledzonymi zmianami dla drugiej strony',
  '.final.docx': 'wersję czystą do podpisu',
  '.asystent.docx': 'kopię roboczą edytora',
};

function expectedRefusal(fileName: string, suffix: string, stem: string, originalExists: boolean): string {
  return `nie zastosowano: nazwa pliku „${fileName}” kończy się na „${suffix}” ` +
    '(sprawdzono wyłącznie końcówkę nazwy, bez względu na wielkość liter; zawartości pliku nie otwierano). ' +
    `TropWord zapisuje takie pliki jako ${roles[suffix.toLowerCase()]}, więc to nie jest oryginał. ` +
    (originalExists
      ? `Oryginał „${stem}.docx” leży w tym samym katalogu; otwórz go.`
      : `W tym samym katalogu nie ma pliku „${stem}.docx”, który byłby oryginałem; wskaż oryginał.`);
}

test('RH6 open_document refuses derived files and says exactly what was checked', async (t: TestContext) => {
  const { workspace, hub } = await setup(t, ['Umowa.docx', 'Umowa.klient.docx', 'Umowa.final.docx', 'Umowa.asystent.docx', 'Sama.klient.docx']);
  // "zawartości pliku nie otwierano": a derived name with unreadable content gets the same refusal.
  await fs.writeFile(path.join(workspace, 'Smieci.final.docx'), 'to nie jest docx');
  const before = (await fs.readdir(workspace)).sort();
  await assert.rejects(
    hub.openDocument('Smieci.final.docx'),
    { message: expectedRefusal('Smieci.final.docx', '.final.docx', 'Smieci', false) },
  );
  for (const suffix of ['.klient.docx', '.final.docx', '.asystent.docx']) {
    await assert.rejects(
      hub.openDocument(`Umowa${suffix}`),
      { message: expectedRefusal(`Umowa${suffix}`, suffix, 'Umowa', true) },
    );
    await assert.rejects(
      hub.executeMcpTool('open_document', { filePath: `Umowa${suffix}` }),
      { message: expectedRefusal(`Umowa${suffix}`, suffix, 'Umowa', true) },
    );
  }
  await assert.rejects(
    hub.openDocument('Sama.klient.docx'),
    { message: expectedRefusal('Sama.klient.docx', '.klient.docx', 'Sama', false) },
  );
  assert.deepEqual((await fs.readdir(workspace)).sort(), before, 'odmowa nie może tworzyć plików w folderze sprawy');
  assert.equal(hub.getActiveDocId(), null);
});

test('RH6 the check is case-insensitive in open and in the file list, and the original still opens', async (t: TestContext) => {
  const { workspace, hub } = await setup(t, ['Umowa.docx', 'Umowa.KLIENT.DOCX', 'Aneks.Final.docx']);
  await assert.rejects(hub.openDocument('Umowa.KLIENT.DOCX'), { message: expectedRefusal('Umowa.KLIENT.DOCX', '.KLIENT.DOCX', 'Umowa', true) });
  await assert.rejects(hub.openDocument('Aneks.Final.docx'), { message: expectedRefusal('Aneks.Final.docx', '.Final.docx', 'Aneks', false) });
  assert.deepEqual(hub.listWorkspaceFiles().map((file) => file.fileName), ['Umowa.docx']);
  const opened = await hub.openDocument('Umowa.docx');
  assert.equal(opened.fileName, 'Umowa.docx');
  assert.deepEqual((await fs.readdir(workspace)).sort(), ['Aneks.Final.docx', 'Umowa.KLIENT.DOCX', 'Umowa.docx']);
});

test('RH6 the MCP endpoint and the browser open endpoint return the same refusal sentence', async (t: TestContext) => {
  const { workspace } = await setup(t, ['Umowa.docx', 'Umowa.final.docx']);
  const token = 'f'.repeat(64);
  const server = await createServer({ workspace, token, port: 0, serveUi: false });
  t.after(server.close);
  const address = server.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const headers = { Origin: origin, 'X-LexDocx-Token': token, 'Content-Type': 'application/json' };
  const expected = expectedRefusal('Umowa.final.docx', '.final.docx', 'Umowa', true);
  const mcp = await fetch(origin + '/api/mcp/call', {
    method: 'POST', headers, body: JSON.stringify({ tool: 'open_document', args: { filePath: 'Umowa.final.docx' } }),
  });
  assert.equal(mcp.status, 400);
  assert.deepEqual(await mcp.json(), { error: expected });
  const browser = await fetch(origin + '/api/documents/open', {
    method: 'POST', headers, body: JSON.stringify({ filePath: 'Umowa.final.docx' }),
  });
  assert.equal(browser.status, 400);
  assert.deepEqual(await browser.json(), { error: expected });
  assert.deepEqual((await fs.readdir(workspace)).sort(), ['Umowa.docx', 'Umowa.final.docx']);
});

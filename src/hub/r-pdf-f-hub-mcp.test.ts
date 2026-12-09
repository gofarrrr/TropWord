import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { buildTc11SyntheticDocx } from '../../tests/helpers/tc11-fixture';
import { createServer } from '../../server';
import { LexDocxHubService } from './hub-service';

const TOKEN = 'e'.repeat(64);

test('R-PDF-F-H1 Hub inspect_document, getExportInfo, and exportPdf expose additive missingFonts and confirmable font_warnings', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r-pdf-f-hub-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));

  const tc11Bytes = await buildTc11SyntheticDocx({ includeNestedIfPage: true });
  await fs.writeFile(path.join(workspace, 'Umowa_TC11.docx'), tc11Bytes);

  const hub = new LexDocxHubService(workspace, 'r.pr. Anna Nowak');
  t.after(() => hub.close());

  const opened = await hub.openDocument('Umowa_TC11.docx', 'review');

  // 1. Open snapshot + getExportInfo carry additive missingFonts
  assert.deepEqual(opened.snapshot.missingFonts, [
    {
      requested: 'KancelariaCustomSans',
      altName: 'Calibri',
      substitutedWith: 'Carlito',
      sources: ['document', 'footer'],
    },
  ]);

  const exportInfo = await hub.getExportInfo(opened.docId);
  assert.deepEqual(exportInfo.missingFonts, opened.snapshot.missingFonts);

  // 2. MCP inspect_document exposes additive missingFonts so an AI agent can warn the lawyer early
  const inspected = (await hub.executeMcpTool('inspect_document', {
    docId: opened.docId,
  })) as {
    docId: string;
    fileName: string;
    missingFonts?: Array<{ requested: string; altName?: string; substitutedWith: string }>;
  };
  assert.equal(inspected.docId, opened.docId);
  assert.equal(inspected.fileName, 'Umowa_TC11.docx');
  assert.deepEqual(inspected.missingFonts, opened.snapshot.missingFonts);

  // 3. exportPdf without confirmation returns font_warnings + bound warningConfirmation; no PDF written
  const warned = await hub.exportPdf(opened.docId, 'r.pr. Anna Nowak');
  assert.equal(warned.ok, false);
  assert.equal(warned.code, 'font_warnings');
  assert.equal(warned.requiresFontConfirmation, true);
  assert.deepEqual(warned.missingFonts, opened.snapshot.missingFonts);
  assert.ok(warned.fontWarning?.includes('KancelariaCustomSans'));
  assert.ok(warned.warningConfirmation?.fingerprint);
  assert.equal((await fs.readdir(workspace)).includes('Umowa_TC11.final.pdf'), false);

  // 4. exportPdf with bound warningConfirmation saves PDF and returns missingFonts
  const saved = await hub.exportPdf(opened.docId, 'r.pr. Anna Nowak', {
    warningConfirmation: warned.warningConfirmation,
  });
  assert.equal(saved.ok, true);
  assert.equal(saved.outputFileName, 'Umowa_TC11.final.pdf');
  assert.equal(saved.pageCount, 1);
  assert.deepEqual(saved.missingFonts, opened.snapshot.missingFonts);
  assert.equal(saved.warnings.length, 1);
  assert.equal((await fs.readdir(workspace)).includes('Umowa_TC11.final.pdf'), true);
});

test('R-PDF-F-H2 HTTP POST /api/export-pdf returns 409 font_warnings then 200 on confirmation, and GET /export-info exposes missingFonts', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r-pdf-f-route-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));

  const tc11Bytes = await buildTc11SyntheticDocx({ includeNestedIfPage: true });
  await fs.writeFile(path.join(workspace, 'Umowa_TC11.docx'), tc11Bytes);

  const srv = await createServer({ workspace, token: TOKEN, author: 'r.pr. Anna Nowak', port: 0, serveUi: false });
  t.after(srv.close);
  const address = srv.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;

  const openRes = await fetch(`${origin}/api/documents/open`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ filePath: 'Umowa_TC11.docx', mode: 'review' }),
  });
  assert.equal(openRes.status, 200);
  const { docId } = (await openRes.json()) as { docId: string };

  // GET /api/documents/:docId/export-info exposes missingFonts
  const infoRes = await fetch(`${origin}/api/documents/${encodeURIComponent(docId)}/export-info`, {
    headers: { 'X-LexDocx-Token': TOKEN },
  });
  assert.equal(infoRes.status, 200);
  const infoBody = (await infoRes.json()) as {
    missingFonts?: Array<{ requested: string; altName?: string; substitutedWith: string }>;
  };
  assert.equal(infoBody.missingFonts?.length, 1);
  assert.equal(infoBody.missingFonts?.[0]?.requested, 'KancelariaCustomSans');
  assert.equal(infoBody.missingFonts?.[0]?.altName, 'Calibri');
  assert.equal(infoBody.missingFonts?.[0]?.substitutedWith, 'Carlito');

  // POST /api/export-pdf without confirmation -> 409 font_warnings
  const firstRes = await fetch(`${origin}/api/export-pdf`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ docId }),
  });
  assert.equal(firstRes.status, 409);
  const firstBody = await firstRes.json();
  assert.equal(firstBody.ok, false);
  assert.equal(firstBody.code, 'font_warnings');
  assert.equal(firstBody.missingFonts?.[0]?.requested, 'KancelariaCustomSans');
  assert.ok(firstBody.warningConfirmation?.fingerprint);

  // POST /api/export-pdf with bound confirmation -> 200
  const okRes = await fetch(`${origin}/api/export-pdf`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ docId, warningConfirmation: firstBody.warningConfirmation }),
  });
  assert.equal(okRes.status, 200);
  const okBody = await okRes.json();
  assert.equal(okBody.ok, true);
  assert.equal(okBody.pageCount, 1);
  assert.equal(okBody.missingFonts?.[0]?.substitutedWith, 'Carlito');
});

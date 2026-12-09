import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { createServer } from '../../server';

const TOKEN = 'b'.repeat(64);
const EDYTOR_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const readUmowa = () => fs.readFile(path.join(EDYTOR_FIXTURES, 'umowa-lo.docx'));
const sha256 = (buf: Uint8Array | Buffer) => crypto.createHash('sha256').update(buf).digest('hex');

async function withAppendedParagraph(baseBytes: Buffer | Uint8Array, paragraphText: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(baseBytes);
  const docPart = zip.file('word/document.xml');
  assert.ok(docPart);
  const xml = await docPart.async('string');
  const escaped = paragraphText.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const insertAt = xml.lastIndexOf('<w:sectPr');
  assert.ok(insertAt !== -1);
  zip.file('word/document.xml', `${xml.slice(0, insertAt)}<w:p><w:r><w:t>${escaped}</w:t></w:r></w:p>${xml.slice(insertAt)}`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function startServer(t: TestContext, author = 'r.pr. Anna Nowak') {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rwc1-route-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  const baseBytes = await readUmowa();
  const originalPath = path.join(workspace, 'Umowa.docx');
  await fs.writeFile(originalPath, baseBytes);
  const srv = await createServer({ workspace, token: TOKEN, author, port: 0, serveUi: false });
  t.after(srv.close);
  const address = srv.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  return { workspace, originalPath, baseBytes, origin, port: address.port, srv };
}

async function openDoc(origin: string, filePath: string): Promise<{ docId: string; snapshot: { anchors: Array<{ anchorId: string; visibleText: string }> } }> {
  const res = await fetch(`${origin}/api/documents/open`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ filePath, mode: 'review' }),
  });
  assert.equal(res.status, 200);
  return res.json();
}

test('R-WC1-HTTP-1 POST /api/reload enforces token/cookie auth and reloads document from disk', async (t: TestContext) => {
  const { originalPath, baseBytes, origin, port, srv } = await startServer(t);
  const opened = await openDoc(origin, 'Umowa.docx');

  // Exchange one-time launch token for genuine browser session cookie.
  const launchToken = srv.issueLaunchToken();
  const exchanged = await fetch(`${origin}/api/auth/exchange`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin },
    body: JSON.stringify({ token: launchToken }),
  });
  assert.equal(exchanged.status, 200);
  const sessionCookie = exchanged.headers.get('Set-Cookie')!.split(';')[0];

  // 1. No auth -> 401
  assert.equal(
    (await fetch(`${origin}/api/reload`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin },
      body: JSON.stringify({ docId: opened.docId }),
    })).status,
    401,
  );

  // 2. Cookie alone (CSRF protection on mutations) -> 401
  assert.equal(
    (await fetch(`${origin}/api/reload`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, Cookie: sessionCookie },
      body: JSON.stringify({ docId: opened.docId }),
    })).status,
    401,
  );

  // 3. Wrong token -> 401
  assert.equal(
    (await fetch(`${origin}/api/reload`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': '0'.repeat(64) },
      body: JSON.stringify({ docId: opened.docId }),
    })).status,
    401,
  );

  // 4. Forged cookie with valid token -> 401
  assert.equal(
    (await fetch(`${origin}/api/reload`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Origin: origin,
        'X-LexDocx-Token': TOKEN,
        Cookie: `lex_docx_session_${port}=${'a'.repeat(64)}`,
      },
      body: JSON.stringify({ docId: opened.docId }),
    })).status,
    401,
  );

  // Modify X.docx externally, then reload with valid X-LexDocx-Token + cookie.
  const newDiskText = 'Zmiana wczytana przez POST /api/reload.';
  await fs.writeFile(originalPath, await withAppendedParagraph(baseBytes, newDiskText));

  const okRes = await fetch(`${origin}/api/reload`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN, Cookie: sessionCookie },
    body: JSON.stringify({ docId: opened.docId }),
  });
  assert.equal(okRes.status, 200, await okRes.clone().text());
  const body = (await okRes.json()) as {
    ok: boolean;
    docId: string;
    snapshot: { anchors: Array<{ visibleText: string }> };
  };
  assert.equal(body.ok, true);
  assert.equal(body.docId, opened.docId);
  assert.ok(body.snapshot.anchors.some((a) => a.visibleText.includes(newDiskText)));
});

test('R-WC1-HTTP-2 POST /api/reload requires confirm: true (409) when session has unsaved/at-risk Assistant changes', async (t: TestContext) => {
  const { originalPath, baseBytes, origin } = await startServer(t);
  const opened = await openDoc(origin, 'Umowa.docx');
  const anchor = opened.snapshot.anchors.find((a) => a.visibleText.includes('dwóch'))!;
  assert.ok(anchor);

  const editRes = await fetch(`${origin}/api/mcp/call`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({
      tool: 'propose_edit',
      args: { docId: opened.docId, anchorId: anchor.anchorId, oldText: 'dwóch', newText: 'pięciu', reason: 'Test HTTP reload' },
    }),
  });
  assert.equal(editRes.status, 200);

  const newDiskText = 'Nowa wersja oryginału dla testu confirm.';
  await fs.writeFile(originalPath, await withAppendedParagraph(baseBytes, newDiskText));

  // Without confirm: true -> 409 reload_confirmation_required
  const refused = await fetch(`${origin}/api/reload`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ docId: opened.docId }),
  });
  assert.equal(refused.status, 409);
  const refusedBody = (await refused.json()) as { code?: string; error?: string };
  assert.equal(refusedBody.code, 'reload_confirmation_required');
  assert.match(refusedBody.error ?? '', /Asystent/);

  // With confirm: true -> 200
  const confirmed = await fetch(`${origin}/api/reload`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ docId: opened.docId, confirm: true }),
  });
  assert.equal(confirmed.status, 200);
  const confirmedBody = (await confirmed.json()) as { snapshot: { anchors: Array<{ visibleText: string }> } };
  assert.ok(confirmedBody.snapshot.anchors.some((a) => a.visibleText.includes(newDiskText)));
});

test('R-WC4-HTTP-1 export route returns 409 output_exists on externally modified target and writes with overwrite: true; external change returns 409', async (t: TestContext) => {
  const { workspace, originalPath, baseBytes, origin } = await startServer(t);
  const opened = await openDoc(origin, 'Umowa.docx');

  // 1. Export redline -> 200
  const first = await fetch(`${origin}/api/documents/${opened.docId}/export`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ mode: 'redline', lawyerAuthor: 'r.pr. Anna Nowak' }),
  });
  assert.equal(first.status, 200);

  // 2. Modify Umowa.klient.docx externally -> 409 output_exists, bytes untouched
  const klientPath = path.join(workspace, 'Umowa.klient.docx');
  const modifiedKlient = await withAppendedParagraph(await fs.readFile(klientPath), 'Zewnętrzna zmiana w klient.docx.');
  await fs.writeFile(klientPath, modifiedKlient);
  const modifiedSha = sha256(modifiedKlient);

  const conflict = await fetch(`${origin}/api/documents/${opened.docId}/export`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ mode: 'redline', lawyerAuthor: 'r.pr. Anna Nowak' }),
  });
  assert.equal(conflict.status, 409);
  const conflictBody = (await conflict.json()) as { code?: string; error?: string };
  assert.equal(conflictBody.code, 'output_exists');
  assert.match(conflictBody.error ?? '', /Umowa\.klient\.docx/);
  assert.equal(sha256(await fs.readFile(klientPath)), modifiedSha);

  // 3. With overwrite: true -> 200
  const overwritten = await fetch(`${origin}/api/documents/${opened.docId}/export`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ mode: 'redline', lawyerAuthor: 'r.pr. Anna Nowak', overwrite: true }),
  });
  assert.equal(overwritten.status, 200);
  assert.notEqual(sha256(await fs.readFile(klientPath)), modifiedSha);

  // 4. External change to X.docx -> export, export-pdf and reset return 409 external_change
  await fs.writeFile(originalPath, await withAppendedParagraph(baseBytes, 'Zewnętrzna zmiana oryginału.'));

  const expBlocked = await fetch(`${origin}/api/documents/${opened.docId}/export`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ mode: 'clean', lawyerAuthor: 'r.pr. Anna Nowak' }),
  });
  assert.equal(expBlocked.status, 409);
  assert.equal(((await expBlocked.json()) as { code?: string }).code, 'external_change');

  const pdfBlocked = await fetch(`${origin}/api/export-pdf`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ docId: opened.docId, lawyerAuthor: 'r.pr. Anna Nowak' }),
  });
  assert.equal(pdfBlocked.status, 409);
  assert.equal(((await pdfBlocked.json()) as { code?: string }).code, 'external_change');

  const resetBlocked = await fetch(`${origin}/api/documents/${opened.docId}/reset`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
  });
  assert.equal(resetBlocked.status, 409);
  assert.equal(((await resetBlocked.json()) as { code?: string }).code, 'external_change');
});

/**
 * R-WC3 (G2): Passive disk watching (`fs.watch` with debounce + sha256 verification) and
 * window recovery actions (`compare-disk` redline and `save-copy` standalone copy).
 */
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { WebSocket } from 'ws';
import { createServer } from '../../server';

const TOKEN = 'c'.repeat(64);
const LAWYER = 'r.pr. Anna Nowak';
const EDYTOR_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const readUmowa = () => fs.readFile(path.join(EDYTOR_FIXTURES, 'umowa-lo.docx'));
const sha256 = (buf: Uint8Array | Buffer) => crypto.createHash('sha256').update(buf).digest('hex');

interface HubEventMessage {
  type: string;
  docId?: string;
  payload: Record<string, unknown>;
}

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

async function until<T>(
  list: readonly T[],
  match: (item: T) => boolean,
  timeoutMs = 5000,
): Promise<T> {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const found = list.find(match);
    if (found) return found;
    await new Promise((r) => setTimeout(r, 40));
  }
  throw new Error(`Timed out after ${timeoutMs}ms waiting for matching event (received: ${JSON.stringify(list)})`);
}

async function startEnv(t: TestContext) {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rwc3-'));
  const baseBytes = await readUmowa();
  const originalPath = path.join(workspace, 'Umowa.docx');
  await fs.writeFile(originalPath, baseBytes);

  const srv = await createServer({ workspace, token: TOKEN, author: LAWYER, port: 0, serveUi: false });
  const address = srv.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const wsUrl = `ws://127.0.0.1:${address.port}/ws`;

  const exchanged = await fetch(`${origin}/api/auth/exchange`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin },
    body: JSON.stringify({ token: srv.issueLaunchToken() }),
  });
  assert.equal(exchanged.status, 200);
  const cookie = exchanged.headers.get('Set-Cookie')!.split(';')[0];

  const sockets: WebSocket[] = [];
  t.after(async () => {
    for (const ws of sockets) ws.terminate();
    await srv.close();
    await fs.rm(workspace, { recursive: true, force: true });
  });

  const headers = { 'X-LexDocx-Token': TOKEN, Origin: origin, Cookie: cookie };
  const api = async (method: string, url: string, body?: unknown) => {
    const res = await fetch(`${origin}${url}`, {
      method,
      headers: { ...headers, ...(body !== undefined ? { 'Content-Type': 'application/json' } : {}) },
      body: body !== undefined ? JSON.stringify(body) : undefined,
    });
    return { status: res.status, body: (await res.json()) as Record<string, unknown> };
  };

  const connectWs = async (docId: string) => {
    const events: HubEventMessage[] = [];
    const ws = new WebSocket(wsUrl, { headers: { Origin: origin, Cookie: cookie } });
    sockets.push(ws);
    await new Promise<void>((resolve, reject) => {
      ws.once('open', () => resolve());
      ws.once('error', reject);
    });
    ws.on('message', (raw) => {
      try {
        events.push(JSON.parse(String(raw)) as HubEventMessage);
      } catch {
        // ignore non-json
      }
    });
    ws.send(JSON.stringify({ type: 'subscribe', docId, flush: false }));
    await until(events, (e) => e.type === 'subscribed' && e.docId === docId);
    return { ws, events };
  };

  return { workspace, baseBytes, originalPath, origin, cookie, headers, api, connectWs, srv };
}

test('R-WC3-1 passive fs.watch emits doc:external_change with role oryginał and diskSha256 without any hub call', async (t: TestContext) => {
  const { originalPath, baseBytes, api, connectWs } = await startEnv(t);
  const opened = await api('POST', '/api/documents/open', { filePath: 'Umowa.docx', mode: 'review' });
  assert.equal(opened.status, 200);
  const docId = String(opened.body.docId);

  const { events } = await connectWs(docId);

  // Overwrite Umowa.docx on disk externally — no hub API call follows.
  const modifiedBytes = await withAppendedParagraph(baseBytes, 'Klauzula dopisana w zewnętrznym edytorze.');
  const expectedSha = sha256(modifiedBytes);
  await fs.writeFile(originalPath, modifiedBytes);

  const evt = await until(
    events,
    (e) => e.type === 'doc:external_change' && e.docId === docId,
    5000,
  );
  assert.equal(evt.payload.role, 'oryginał');
  assert.equal(evt.payload.fileName, 'Umowa.docx');
  assert.equal(evt.payload.change, 'changed');
  assert.equal(evt.payload.diskSha256, expectedSha);
  assert.match(String(evt.payload.message ?? ''), /Umowa\.docx/);

  // GET /api/documents/active also surfaces externalChange (resilient to page refresh / WS reconnect).
  const activeRes = await api('GET', `/api/documents/active?docId=${encodeURIComponent(docId)}`);
  assert.equal(activeRes.status, 200);
  const active = activeRes.body.active as { externalChange?: { role?: string; diskSha256?: string } } | null;
  assert.ok(active?.externalChange);
  assert.equal(active.externalChange.role, 'oryginał');
  assert.equal(active.externalChange.diskSha256, expectedSha);
});

test('R-WC3-2 passive watch ignores same-byte touch and hub own writes (no false alarms)', async (t: TestContext) => {
  const { originalPath, api, connectWs } = await startEnv(t);
  const opened = await api('POST', '/api/documents/open', { filePath: 'Umowa.docx', mode: 'review' });
  assert.equal(opened.status, 200);
  const docId = String(opened.body.docId);
  const snapshot = opened.body.snapshot as { anchors: Array<{ anchorId: string; visibleText: string }> };
  const anchor = snapshot.anchors.find((a) => a.visibleText.includes('dwóch'))!;
  assert.ok(anchor);

  const { events } = await connectWs(docId);

  // 1. Touch mtime of Umowa.docx without changing bytes.
  const future = new Date(Date.now() + 10_000);
  await fs.utimes(originalPath, future, future);

  // 2. Hub's own write via propose_edit (creates/writes Umowa.asystent.docx + sidecar).
  const edit = await api('POST', '/api/mcp/call', {
    tool: 'propose_edit',
    args: { docId, anchorId: anchor.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Test własnego zapisu' },
  });
  assert.equal(edit.status, 200);

  // Wait beyond debounce window and confirm zero spurious doc:external_change events.
  await new Promise((r) => setTimeout(r, 700));
  const externalEvents = events.filter((e) => e.type === 'doc:external_change');
  assert.equal(externalEvents.length, 0, `Unexpected external change events: ${JSON.stringify(externalEvents)}`);
});

test('R-WC3-3 passive watch detects atomic rename (Word/WordCraft pattern) and external working copy edit', async (t: TestContext) => {
  const { workspace, originalPath, baseBytes, api, connectWs } = await startEnv(t);
  const opened = await api('POST', '/api/documents/open', { filePath: 'Umowa.docx', mode: 'review' });
  assert.equal(opened.status, 200);
  const docId = String(opened.body.docId);
  const { events } = await connectWs(docId);

  // 1. Atomic rename over Umowa.docx (typical save pattern of Word/WordCraft/LibreOffice).
  const tmpFile = path.join(workspace, '.wordcraft-tmp-save.docx');
  const renamedBytes = await withAppendedParagraph(baseBytes, 'Zapis atomowy przez rename.');
  const expectedSha = sha256(renamedBytes);
  await fs.writeFile(tmpFile, renamedBytes);
  await fs.rename(tmpFile, originalPath);

  const evt = await until(
    events,
    (e) => e.type === 'doc:external_change' && e.payload.diskSha256 === expectedSha,
    5000,
  );
  assert.equal(evt.payload.role, 'oryginał');
  assert.equal(evt.payload.change, 'changed');

  // 2. Reload, create Umowa.asystent.docx via hub, then overwrite Umowa.asystent.docx externally.
  const reloaded = await api('POST', '/api/reload', { docId });
  assert.equal(reloaded.status, 200);
  const saveRes = await api('POST', '/api/mcp/call', { tool: 'save_working_copy', args: { docId } });
  assert.equal(saveRes.status, 200);
  const workingPath = path.join(workspace, 'Umowa.asystent.docx');
  const workingMod = await withAppendedParagraph(renamedBytes, 'Zewnętrzna edycja kopii roboczej.');
  const expectedWorkSha = sha256(workingMod);
  await fs.writeFile(workingPath, workingMod);

  const workEvt = await until(
    events,
    (e) => e.type === 'doc:external_change' && e.payload.role === 'kopia robocza' && e.payload.diskSha256 === expectedWorkSha,
    5000,
  );
  assert.equal(workEvt.payload.fileName, 'Umowa.asystent.docx');
  assert.equal(workEvt.payload.change, 'changed');
});

test('R-WC3-4 POST /api/documents/:docId/compare-disk enforces auth and compares live session with modified disk file', async (t: TestContext) => {
  const { workspace, originalPath, baseBytes, origin, cookie, api } = await startEnv(t);
  const opened = await api('POST', '/api/documents/open', { filePath: 'Umowa.docx', mode: 'review' });
  assert.equal(opened.status, 200);
  const docId = String(opened.body.docId);

  // 1. Auth checks: no token -> 401; cookie alone -> 401.
  assert.equal(
    (await fetch(`${origin}/api/documents/${docId}/compare-disk`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin },
      body: JSON.stringify({}),
    })).status,
    401,
  );
  assert.equal(
    (await fetch(`${origin}/api/documents/${docId}/compare-disk`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, Cookie: cookie },
      body: JSON.stringify({}),
    })).status,
    401,
  );

  // Modify Umowa.docx externally on disk.
  const modifiedBytes = await withAppendedParagraph(baseBytes, 'Nowa klauzula na dysku do porównania redline.');
  const diskShaBefore = sha256(modifiedBytes);
  await fs.writeFile(originalPath, modifiedBytes);

  // 2. Run compare-disk: produces Umowa.redline.docx without overwriting Umowa.docx.
  const cmp = await api('POST', `/api/documents/${docId}/compare-disk`, {});
  assert.equal(cmp.status, 200, JSON.stringify(cmp.body));
  assert.equal(cmp.body.ok, true);
  assert.equal(cmp.body.outputFileName, 'Umowa.redline.docx');
  assert.equal(typeof cmp.body.downloadUrl, 'string');

  const redlinePath = path.join(workspace, 'Umowa.redline.docx');
  const redlineBytes = await fs.readFile(redlinePath);
  assert.ok(redlineBytes.byteLength > 0);
  // Original modified disk file stayed intact.
  assert.equal(sha256(await fs.readFile(originalPath)), diskShaBefore);

  // Download endpoint serves the generated redline.
  const dl = await fetch(`${origin}${String(cmp.body.downloadUrl)}`, {
    headers: { 'X-LexDocx-Token': TOKEN, Origin: origin, Cookie: cookie },
  });
  assert.equal(dl.status, 200);
  assert.equal(sha256(Buffer.from(await dl.arrayBuffer())), sha256(redlineBytes));

  // 3. Re-running without overwrite -> 409 output_exists; with overwrite: true -> 200.
  const existsRefusal = await api('POST', `/api/documents/${docId}/compare-disk`, {});
  assert.equal(existsRefusal.status, 409);
  assert.equal(existsRefusal.body.code, 'output_exists');

  const overwritten = await api('POST', `/api/documents/${docId}/compare-disk`, { overwrite: true });
  assert.equal(overwritten.status, 200);
  assert.equal(overwritten.body.ok, true);

  // 4. Open-changes guard applies when the live session holds an unaccepted Assistant change.
  const opened2 = await api('POST', '/api/documents/open', { filePath: 'Umowa.docx', mode: 'review' });
  const reloaded2 = await api('POST', '/api/reload', { docId: String(opened2.body.docId) });
  assert.equal(reloaded2.status, 200);
  const snap2 = reloaded2.body.snapshot as { anchors: Array<{ anchorId: string; visibleText: string }> };
  const anchor2 = snap2.anchors.find((a) => a.visibleText.includes('dwóch'))!;
  assert.ok(anchor2);
  const editRes = await api('POST', '/api/mcp/call', {
    tool: 'propose_edit',
    args: { docId, anchorId: anchor2.anchorId, oldText: 'dwóch', newText: 'sześciu', reason: 'Test open_changes' },
  });
  assert.equal(editRes.status, 200);
  const modifiedAgain = await withAppendedParagraph(modifiedBytes, 'Jeszcze jedna klauzula na dysku.');
  await fs.writeFile(originalPath, modifiedAgain);

  const openRefusal = await api('POST', `/api/documents/${docId}/compare-disk`, { overwrite: true });
  assert.equal(openRefusal.status, 409);
  assert.equal(openRefusal.body.code, 'open_changes_refused');
  assert.ok(Array.isArray(openRefusal.body.leftOpenChanges) && openRefusal.body.leftOpenChanges.length > 0);

  const openResolved = await api('POST', `/api/documents/${docId}/compare-disk`, {
    overwrite: true,
    openChanges: { left: 'accept' },
  });
  assert.equal(openResolved.status, 200, JSON.stringify(openResolved.body));
  assert.equal(openResolved.body.ok, true);

  // 5. Raw application/octet-stream window bytes + X-LexDocx-Compare-Options header (avoids JSON/base64 size overhead).
  const rawCmpBytes = await withAppendedParagraph(baseBytes, 'Niezapisana zmiana z okna porównywana z dyskiem.');
  const rawCmpRes = await fetch(`${origin}/api/documents/${docId}/compare-disk`, {
    method: 'POST',
    headers: {
      'X-LexDocx-Token': TOKEN,
      Origin: origin,
      Cookie: cookie,
      'Content-Type': 'application/octet-stream',
      'X-LexDocx-Compare-Options': encodeURIComponent(JSON.stringify({ target: 'oryginał', overwrite: true })),
    },
    body: new Uint8Array(rawCmpBytes),
  });
  assert.equal(rawCmpRes.status, 200, await rawCmpRes.clone().text());
  const rawCmpBody = (await rawCmpRes.json()) as { ok: boolean; outputFileName: string };
  assert.equal(rawCmpBody.ok, true);
  assert.equal(rawCmpBody.outputFileName, 'Umowa.redline.docx');
});

test('R-WC3-5 POST /api/documents/:docId/save-copy preserves live session as a new standalone copy without touching disk files', async (t: TestContext) => {
  const { workspace, originalPath, baseBytes, origin, cookie, api } = await startEnv(t);
  const opened = await api('POST', '/api/documents/open', { filePath: 'Umowa.docx', mode: 'review' });
  assert.equal(opened.status, 200);
  const docId = String(opened.body.docId);
  const snapshot = opened.body.snapshot as { anchors: Array<{ anchorId: string; visibleText: string }> };
  const anchor = snapshot.anchors.find((a) => a.visibleText.includes('dwóch'))!;
  assert.ok(anchor);

  // Auth checks: no token -> 401; cookie alone -> 401.
  assert.equal(
    (await fetch(`${origin}/api/documents/${docId}/save-copy`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin },
      body: JSON.stringify({}),
    })).status,
    401,
  );
  assert.equal(
    (await fetch(`${origin}/api/documents/${docId}/save-copy`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, Cookie: cookie },
      body: JSON.stringify({}),
    })).status,
    401,
  );

  // Add an Assistant edit to the live session, then modify Umowa.docx externally.
  const edit = await api('POST', '/api/mcp/call', {
    tool: 'propose_edit',
    args: { docId, anchorId: anchor.anchorId, oldText: 'dwóch', newText: 'czterech', reason: 'Zachowana poprawka w kopii' },
  });
  assert.equal(edit.status, 200);

  const modifiedDisk = await withAppendedParagraph(baseBytes, 'Zewnętrzna zmiana z WordCraft, której nie wolno nadpisać.');
  const diskSha = sha256(modifiedDisk);
  await fs.writeFile(originalPath, modifiedDisk);

  // Save session as standalone copy.
  const saved = await api('POST', `/api/documents/${docId}/save-copy`, {});
  assert.equal(saved.status, 200, JSON.stringify(saved.body));
  assert.equal(saved.body.ok, true);
  const copyFileName = String(saved.body.fileName);
  assert.match(copyFileName, /^Umowa\.kopia-\d{8}-\d{6}(?:-\d+)?\.docx$/);

  // External file on disk is 100% untouched.
  assert.equal(sha256(await fs.readFile(originalPath)), diskSha);

  // Saved copy exists on disk and opens cleanly as a standalone document containing the Assistant's change ("czterech").
  const copyPath = path.join(workspace, copyFileName);
  const copyBytes = await fs.readFile(copyPath);
  assert.equal(sha256(copyBytes), saved.body.sha256);

  const reopenedCopy = await api('POST', '/api/documents/open', { filePath: copyFileName, mode: 'review' });
  assert.equal(reopenedCopy.status, 200, JSON.stringify(reopenedCopy.body));
  const copySnapshot = reopenedCopy.body.snapshot as {
    anchors: Array<{ visibleText: string }>;
    trackedChanges: Array<{ newText: string }>;
  };
  assert.ok(
    copySnapshot.trackedChanges.some((c) => c.newText.includes('czterech')),
    'Saved copy must preserve the in-memory Assistant edit',
  );

  // Also test raw application/octet-stream window bytes (unsaved typing captured from Folio window after external change).
  const unsavedWindowText = 'Niezapisany dopisek prawnika z okna Folio po zmianie na dysku.';
  const windowBytes = await withAppendedParagraph(copyBytes, unsavedWindowText);
  const rawCopyRes = await fetch(`${origin}/api/documents/${docId}/save-copy`, {
    method: 'POST',
    headers: { 'X-LexDocx-Token': TOKEN, Origin: origin, Cookie: cookie, 'Content-Type': 'application/octet-stream' },
    body: new Uint8Array(windowBytes),
  });
  assert.equal(rawCopyRes.status, 200, await rawCopyRes.clone().text());
  const rawCopyBody = (await rawCopyRes.json()) as { ok: boolean; fileName: string; sha256: string };
  assert.equal(rawCopyBody.ok, true);
  assert.equal(rawCopyBody.sha256, sha256(windowBytes));
  const reopenedWindowCopy = await api('POST', '/api/documents/open', { filePath: rawCopyBody.fileName, mode: 'review' });
  assert.equal(reopenedWindowCopy.status, 200);
  const windowCopySnap = reopenedWindowCopy.body.snapshot as { anchors: Array<{ visibleText: string }> };
  assert.ok(
    windowCopySnap.anchors.some((a) => a.visibleText.includes(unsavedWindowText)),
    'Saved copy from windowBytes must preserve unsaved Folio typing',
  );

  // Rejects malformed window bytes with HTTP 400.
  const badRes = await fetch(`${origin}/api/documents/${docId}/save-copy`, {
    method: 'POST',
    headers: { 'X-LexDocx-Token': TOKEN, Origin: origin, Cookie: cookie, 'Content-Type': 'application/octet-stream' },
    body: new Uint8Array(Buffer.from('not-a-valid-docx-zip')),
  });
  assert.equal(badRes.status, 400);
});

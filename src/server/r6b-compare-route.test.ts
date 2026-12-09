import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import EventEmitter from 'node:events';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import type { Worker } from 'node:worker_threads';
import JSZip from 'jszip';
import { createServer } from '../../server';
import { documentSegments, viewA, viewR } from '../core/revision-views';
import * as compareRunner from '../hub/compare-runner';

const runnerApi = compareRunner as unknown as {
  hasCompareWorker?: () => boolean;
  setCompareWorkerFactoryForTests?: (factory: (() => Worker) | null) => void;
  terminateCompareWorker: () => Promise<void>;
};

const TOKEN = 'e'.repeat(64);
const FIXTURES_DIR = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const readFixture = (name: string) => fs.readFile(path.join(FIXTURES_DIR, name));
const sha256 = (buf: Uint8Array | Buffer) => crypto.createHash('sha256').update(buf).digest('hex');

async function editDocumentXml(bytes: Uint8Array | Buffer, transform: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  const file = zip.file('word/document.xml');
  assert.ok(file, 'word/document.xml missing');
  const before = await file.async('string');
  const after = transform(before);
  assert.notEqual(after, before);
  zip.file('word/document.xml', after);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

async function startCompareServer(t: TestContext, files: Record<string, Uint8Array | Buffer>, author = 'Prawnik') {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6b-route-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  for (const [name, content] of Object.entries(files)) {
    const target = path.join(workspace, name);
    await fs.mkdir(path.dirname(target), { recursive: true });
    await fs.writeFile(target, content);
  }
  const srv = await createServer({ workspace, token: TOKEN, author, port: 0, serveUi: false });
  t.after(srv.close);
  const address = srv.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const port = address.port;
  return { workspace, origin, port, srv };
}

test('R6b-S1 POST /api/compare and GET /api/compare/:id/download refuse unauthenticated and cookie-only mutation requests', async (t: TestContext) => {
  const umowa = await readFixture('umowa-lo.docx');
  const v2 = await editDocumentXml(umowa, (xml) => xml.replace('dwóch', 'trzech'));
  const { origin, port, srv } = await startCompareServer(t, { 'v1.docx': umowa, 'v2.docx': v2 });

  // Obtain a genuine browser session cookie via one-time launch token exchange.
  const launchToken = srv.issueLaunchToken();
  const exchanged = await fetch(`${origin}/api/auth/exchange`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin },
    body: JSON.stringify({ token: launchToken }),
  });
  assert.equal(exchanged.status, 200);
  const sessionCookie = exchanged.headers.get('Set-Cookie')!.split(';')[0];

  // 1. No auth -> 401
  const noAuth = await fetch(`${origin}/api/compare`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin },
    body: JSON.stringify({ left: 'v1.docx', right: 'v2.docx' }),
  });
  assert.equal(noAuth.status, 401);

  // 2. Cookie alone (CSRF protection on POST mutations) -> 401
  const cookieOnly = await fetch(`${origin}/api/compare`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, Cookie: sessionCookie },
    body: JSON.stringify({ left: 'v1.docx', right: 'v2.docx' }),
  });
  assert.equal(cookieOnly.status, 401);

  // 3. Wrong token -> 401
  const badToken = await fetch(`${origin}/api/compare`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': '0'.repeat(64) },
    body: JSON.stringify({ left: 'v1.docx', right: 'v2.docx' }),
  });
  assert.equal(badToken.status, 401);

  // 4. Forged/expired session cookie alongside valid write token -> 401 (R3o S5)
  const forgedCookie = await fetch(`${origin}/api/compare`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Origin: origin,
      'X-LexDocx-Token': TOKEN,
      Cookie: `lex_docx_session_${port}=${'a'.repeat(64)}`,
    },
    body: JSON.stringify({ left: 'v1.docx', right: 'v2.docx' }),
  });
  assert.equal(forgedCookie.status, 401);

  // 5. Download without auth -> 401
  const unauthDownload = await fetch(`${origin}/api/compare/nonexistent/download`);
  assert.equal(unauthDownload.status, 401);

  // 6. Authenticated compare succeeds and download works with both token and browser session cookie.
  const okRes = await fetch(`${origin}/api/compare`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN, Cookie: sessionCookie },
    body: JSON.stringify({ left: 'v1.docx', right: 'v2.docx' }),
  });
  assert.equal(okRes.status, 200);
  const body = await okRes.json();
  assert.equal(body.ok, true);
  assert.equal(body.outputFileName, 'v2.redline.docx');
  assert.ok(typeof body.downloadUrl === 'string' && body.downloadUrl.startsWith('/api/compare/'));

  // Download without auth -> 401 even for real compareId
  assert.equal((await fetch(origin + body.downloadUrl)).status, 401);

  // Download with browser session cookie (how <a download> works in browser) -> 200
  const dlCookie = await fetch(origin + body.downloadUrl, { headers: { Cookie: sessionCookie } });
  assert.equal(dlCookie.status, 200);
  const disposition = dlCookie.headers.get('Content-Disposition') ?? '';
  assert.ok(disposition.includes("filename*=UTF-8''v2.redline.docx"), disposition);
  const bytes = Buffer.from(await dlCookie.arrayBuffer());
  assert.equal(bytes.byteLength, body.sizeBytes);

  // Unknown compareId with auth -> 404 with Polish sentence
  const missingDl = await fetch(`${origin}/api/compare/nieznane-id/download`, {
    headers: { 'X-LexDocx-Token': TOKEN },
  });
  assert.equal(missingDl.status, 404);
  assert.deepEqual(await missingDl.json(), {
    error: 'Nie znaleziono pliku porównania. Uruchom porównanie ponownie.',
  });
});

test('R6b-S2 POST /api/compare full HTTP flow: open_changes_refused (409) -> accept (200) -> collision (409) -> overwrite (200) -> old link 410', async (t: TestContext) => {
  const v1 = await readFixture('recenzja-lo.docx');
  const v2 = await editDocumentXml(v1, (xml) => xml.replace('dwóch', 'trzech'));
  const { workspace, origin } = await startCompareServer(t, {
    'Umowa_współpracy_v1.docx': v1,
    'Umowa_współpracy_v2.docx': v2,
  });

  const postCompare = async (payload: unknown) => {
    const res = await fetch(`${origin}/api/compare`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
      body: JSON.stringify(payload),
    });
    return { status: res.status, body: await res.json() };
  };

  // 1. Open changes refusal -> 409 with exact core sentence
  const refused = await postCompare({ left: 'Umowa_współpracy_v1.docx', right: 'Umowa_współpracy_v2.docx' });
  assert.equal(refused.status, 409);
  assert.equal(refused.body.ok, false);
  assert.equal(refused.body.code, 'open_changes_refused');
  assert.equal(
    refused.body.reason,
    'Wersja A ma 3 otwarte zmiany (Jan Kowalski). Wersja B ma 3 otwarte zmiany (Jan Kowalski). Wybierz: przyjąć je, odrzucić je albo zachować.',
  );

  // 2. Accept open changes -> 200 and Polish filename encoded in Content-Disposition
  const accepted = await postCompare({
    left: 'Umowa_współpracy_v1.docx',
    right: 'Umowa_współpracy_v2.docx',
    openChanges: { left: 'accept', right: 'accept' },
  });
  assert.equal(accepted.status, 200);
  assert.equal(accepted.body.ok, true);
  assert.equal(accepted.body.outputFileName, 'Umowa_współpracy_v2.redline.docx');
  const firstDownloadUrl = accepted.body.downloadUrl as string;

  const dl1 = await fetch(origin + firstDownloadUrl, { headers: { 'X-LexDocx-Token': TOKEN } });
  assert.equal(dl1.status, 200);
  const disp1 = dl1.headers.get('Content-Disposition') ?? '';
  assert.ok(disp1.includes(`filename*=UTF-8''${encodeURIComponent('Umowa_współpracy_v2.redline.docx')}`), disp1);
  const bytes1 = Buffer.from(await dl1.arrayBuffer());
  assert.equal(sha256(bytes1), sha256(await fs.readFile(path.join(workspace, 'Umowa_współpracy_v2.redline.docx'))));

  // 3. Collision without overwrite -> 409
  const collision = await postCompare({
    left: 'Umowa_współpracy_v1.docx',
    right: 'Umowa_współpracy_v2.docx',
    openChanges: { left: 'reject', right: 'reject' },
  });
  assert.equal(collision.status, 409);
  assert.equal(collision.body.code, 'output_exists');
  assert.equal(
    collision.body.reason,
    'Plik „Umowa_współpracy_v2.redline.docx” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowe porównanie.',
  );

  // 4. Overwrite with different policy (reject) -> 200, and old link answers 410 because file bytes changed
  const overwritten = await postCompare({
    left: 'Umowa_współpracy_v1.docx',
    right: 'Umowa_współpracy_v2.docx',
    openChanges: { left: 'reject', right: 'reject' },
    overwrite: true,
  });
  assert.equal(overwritten.status, 200);
  assert.equal(overwritten.body.ok, true);

  const staleDl = await fetch(origin + firstDownloadUrl, { headers: { 'X-LexDocx-Token': TOKEN } });
  assert.equal(staleDl.status, 410);
  assert.deepEqual(await staleDl.json(), {
    error: 'Ten plik porównania został zastąpiony nowszym; uruchom porównanie ponownie lub użyj nowego linku pobierania.',
  });

  const freshDl = await fetch(origin + (overwritten.body.downloadUrl as string), {
    headers: { 'X-LexDocx-Token': TOKEN },
  });
  assert.equal(freshDl.status, 200);
});

test('R6b-S3 Hub HTTP server stays responsive to /api/health while compare runs', async (t: TestContext) => {
  const umowa = await readFixture('p3000-lo.docx');
  const v2 = await editDocumentXml(umowa, (xml) => xml.replace('Ustęp 1250.', 'Ustęp 1250 zmieniony.'));
  const { origin } = await startCompareServer(t, { 'duzy-v1.docx': umowa, 'duzy-v2.docx': v2 });

  const comparePromise = fetch(`${origin}/api/compare`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({
      left: 'duzy-v1.docx',
      right: 'duzy-v2.docx',
      openChanges: { left: 'accept', right: 'accept' },
    }),
  });

  // Poll /api/health shortly after launching the heavy compare; if compare blocked the main thread,
  // this request would wait several seconds until compare finished.
  await new Promise((r) => setTimeout(r, 150));
  const t0 = Date.now();
  const health = await fetch(`${origin}/api/health`);
  const healthElapsedMs = Date.now() - t0;
  assert.equal(health.status, 200);
  assert.ok(healthElapsedMs < 1000, `expected /api/health to stay responsive during compare, took ${healthElapsedMs} ms`);

  const compareRes = await comparePromise;
  assert.equal(compareRes.status, 200);
  const body = await compareRes.json();
  assert.equal(body.ok, true);
});

test('R6b-S4 server.close() terminates the compare worker and an in-flight compare writes no file after close', async (t: TestContext) => {
  const umowa = await readFixture('umowa-lo.docx');
  const v2 = await editDocumentXml(umowa, (xml) => xml.replace('dwóch', 'trzech'));

  // 1. After a real compare, server.close() must terminate the worker.
  {
    const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6bs4-a-'));
    t.after(() => fs.rm(workspace, { recursive: true, force: true }));
    await fs.writeFile(path.join(workspace, 'v1.docx'), umowa);
    await fs.writeFile(path.join(workspace, 'v2.docx'), v2);
    const srv = await createServer({ workspace, token: TOKEN, author: 'Prawnik', port: 0, serveUi: false });
    const addr = srv.server.address();
    assert.ok(addr && typeof addr !== 'string');
    const origin = `http://127.0.0.1:${addr.port}`;
    const res = await fetch(`${origin}/api/compare`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
      body: JSON.stringify({ left: 'v1.docx', right: 'v2.docx' }),
    });
    assert.equal(res.status, 200);
    assert.equal(typeof runnerApi.hasCompareWorker, 'function');
    assert.equal(runnerApi.hasCompareWorker!(), true);
    await srv.close();
    assert.equal(runnerApi.hasCompareWorker!(), false, 'server.close() must terminate the compare worker');
  }

  // 2. In-flight compare at shutdown must NOT write v2.redline.docx even if a worker tries to resolve late.
  {
    const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6bs4-b-'));
    t.after(async () => {
      runnerApi.setCompareWorkerFactoryForTests?.(null);
      await runnerApi.terminateCompareWorker();
      await fs.rm(workspace, { recursive: true, force: true });
    });
    assert.equal(typeof runnerApi.setCompareWorkerFactoryForTests, 'function');
    await fs.writeFile(path.join(workspace, 'v1.docx'), umowa);
    await fs.writeFile(path.join(workspace, 'v2.docx'), v2);

    let releaseWorker!: () => void;
    let workerStarted!: () => void;
    const startedPromise = new Promise<void>((resolve) => {
      workerStarted = resolve;
    });

    class SlowWorker extends EventEmitter {
      private pendingId: number | null = null;
      postMessage(msg: { id: number }) {
        this.pendingId = msg.id;
        workerStarted();
        releaseWorker = () => {
          this.emit('message', {
            id: this.pendingId,
            result: { ok: true, bytes: new Uint8Array(v2), report: { author: 'Prawnik', generatedChangeCount: 0, generatedChanges: [], left: {}, right: {}, summary: [], checks: {} } },
          });
        };
      }
      ref() {}
      unref() {}
      async terminate() {
        return 0;
      }
    }

    runnerApi.setCompareWorkerFactoryForTests!(() => new SlowWorker() as unknown as Worker);
    const srv = await createServer({ workspace, token: TOKEN, author: 'Prawnik', port: 0, serveUi: false });
    const addr = srv.server.address();
    assert.ok(addr && typeof addr !== 'string');
    const origin = `http://127.0.0.1:${addr.port}`;

    const inflight = fetch(`${origin}/api/compare`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
      body: JSON.stringify({ left: 'v1.docx', right: 'v2.docx' }),
    }).catch(() => null);

    await startedPromise;
    await srv.close();
    releaseWorker();
    await inflight;
    await new Promise((r) => setTimeout(r, 30));

    assert.equal(
      (await fs.readdir(workspace)).includes('v2.redline.docx'),
      false,
      'in-flight compare at shutdown must never write output after server.close()',
    );
  }
});

test('R6b-S5 POST /api/compare asymmetric A/B mapping (left: accept, right: reject) and symlinked output refusal (400)', async (t: TestContext) => {
  const v1 = await readFixture('recenzja-lo.docx');
  const v2 = await editDocumentXml(v1, (xml) => xml.replace('dwóch', 'trzech'));
  const important = await readFixture('a1-lo.docx');
  const { workspace, origin } = await startCompareServer(t, {
    'v1.docx': v1,
    'v2.docx': v2,
    'Wazne.docx': important,
  });
  const importantHashBefore = sha256(important);

  // Asymmetric left=accept, right=reject over HTTP
  const res = await fetch(`${origin}/api/compare`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ left: 'v1.docx', right: 'v2.docx', openChanges: { left: 'accept', right: 'reject' } }),
  });
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.report.summary[0], 'Wersja A: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.');
  assert.equal(body.report.summary[1], 'Wersja B: odrzucono do porównania: 3 zmiany autora: Jan Kowalski.');

  const dl = await fetch(origin + body.downloadUrl, { headers: { 'X-LexDocx-Token': TOKEN } });
  assert.equal(dl.status, 200);
  const zip = await JSZip.loadAsync(Buffer.from(await dl.arrayBuffer()));
  const segs = documentSegments(await zip.file('word/document.xml')!.async('string'));
  assert.match(viewR(segs), /Termin płatności: 30 dni/);
  assert.doesNotMatch(viewR(segs), /Termin płatności: 14 dni/);
  assert.match(viewA(segs), /Termin płatności: 14 dni/);
  assert.doesNotMatch(viewA(segs), /Termin płatności: 30 dni/);

  // Replace v2.redline.docx with a symlink to Wazne.docx and verify HTTP refuses even with overwrite: true
  const redlinePath = path.join(workspace, 'v2.redline.docx');
  await fs.unlink(redlinePath);
  await fs.symlink(path.join(workspace, 'Wazne.docx'), redlinePath);

  const symlinkRes = await fetch(`${origin}/api/compare`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({
      left: 'v1.docx',
      right: 'v2.docx',
      openChanges: { left: 'accept', right: 'reject' },
      overwrite: true,
    }),
  });
  assert.equal(symlinkRes.status, 400);
  const symlinkBody = await symlinkRes.json();
  assert.equal(symlinkBody.ok, false);
  assert.equal(symlinkBody.code, 'unsafe_output_path');
  assert.equal(symlinkBody.outputFileName, 'v2.redline.docx');
  assert.equal(sha256(await fs.readFile(path.join(workspace, 'Wazne.docx'))), importantHashBefore);
});

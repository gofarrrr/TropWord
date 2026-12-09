/**
 * R6: Read-only `.redline.docx` preview in the LexDocx window.
 *
 * Guarantees:
 * - `GET /api/workspace/files` lists `.redline.docx` files under additive `redlineFiles`, never inside `files`.
 * - `GET /api/redlines/preview` and `GET /api/redlines/bytes` require auth, validate sandbox + symlink +
 *   `.redline.docx` suffix + well-formed OOXML, and NEVER create `.asystent.docx` / `.asystent.session.json`
 *   nor modify the `.redline.docx` file on disk.
 * - `POST /api/documents/open` and MCP `open_document` continue refusing `.redline.docx` (Trop contract).
 */
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { createServer } from '../../server';

const TOKEN = 'd'.repeat(64);
const LAWYER = 'r.pr. Anna Nowak';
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

async function startTestServer(t: TestContext) {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-redline-preview-'));
  const base = await readUmowa();
  const modified = await withAppendedParagraph(base, 'Nowa klauzula dodana w wersji B.');
  await fs.writeFile(path.join(dir, 'umowa-v1.docx'), base);
  await fs.writeFile(path.join(dir, 'umowa-v2.docx'), modified);

  const started = await createServer({
    workspace: dir,
    port: 0,
    token: TOKEN,
    author: LAWYER,
    serveUi: false,
  });
  const address = started.server.address();
  assert.ok(address && typeof address !== 'string');
  const baseUrl = `http://127.0.0.1:${address.port}`;
  t.after(async () => {
    await started.close();
    await fs.rm(dir, { recursive: true, force: true });
  });
  const authHeaders = { 'X-LexDocx-Token': TOKEN, Origin: baseUrl };
  return { dir, baseUrl, authHeaders };
}

test('R6-redline-preview-1: compare creates .redline.docx; workspace/files lists it only in redlineFiles; preview & bytes are strictly read-only', async (t) => {
  const { dir, baseUrl, authHeaders } = await startTestServer(t);

  // Create genuine .redline.docx via /api/compare.
  const cmpRes = await fetch(`${baseUrl}/api/compare`, {
    method: 'POST',
    headers: { ...authHeaders, 'Content-Type': 'application/json' },
    body: JSON.stringify({ left: 'umowa-v1.docx', right: 'umowa-v2.docx' }),
  });
  assert.equal(cmpRes.status, 200);
  const cmpBody = (await cmpRes.json()) as { ok: boolean; outputFileName: string };
  assert.equal(cmpBody.ok, true);
  assert.equal(cmpBody.outputFileName, 'umowa-v2.redline.docx');

  const redlinePath = path.join(dir, 'umowa-v2.redline.docx');
  const redlineHashBefore = sha256(await fs.readFile(redlinePath));

  // GET /api/workspace/files keeps `files` strictly original .docx and exposes `.redline.docx` under `redlineFiles`.
  const listRes = await fetch(`${baseUrl}/api/workspace/files`, { headers: authHeaders });
  assert.equal(listRes.status, 200);
  const listBody = (await listRes.json()) as {
    files: Array<{ fileName: string }>;
    redlineFiles: Array<{ fileName: string; relativePath: string; sizeBytes: number; modifiedAt: string }>;
  };
  assert.deepEqual(
    listBody.files.map((f) => f.fileName).sort(),
    ['umowa-v1.docx', 'umowa-v2.docx'],
    'files must never include .redline.docx',
  );
  assert.equal(listBody.redlineFiles.length, 1);
  assert.equal(listBody.redlineFiles[0]!.fileName, 'umowa-v2.redline.docx');
  assert.equal(listBody.redlineFiles[0]!.relativePath, 'umowa-v2.redline.docx');
  assert.ok(listBody.redlineFiles[0]!.sizeBytes > 0);

  // GET /api/redlines/preview requires auth.
  const unauthPreview = await fetch(`${baseUrl}/api/redlines/preview?file=umowa-v2.redline.docx`);
  assert.equal(unauthPreview.status, 401);
  const unauthBytes = await fetch(`${baseUrl}/api/redlines/bytes?file=umowa-v2.redline.docx`);
  assert.equal(unauthBytes.status, 401);

  // Authenticated preview returns trackedChanges, paraIds, downloadUrl, bytesUrl.
  const previewRes = await fetch(`${baseUrl}/api/redlines/preview?file=${encodeURIComponent('umowa-v2.redline.docx')}`, {
    headers: authHeaders,
  });
  assert.equal(previewRes.status, 200);
  assert.match(previewRes.headers.get('cache-control') ?? '', /no-store/i);
  const preview = (await previewRes.json()) as {
    fileName: string;
    relativePath: string;
    sizeBytes: number;
    downloadUrl: string;
    bytesUrl: string;
    trackedChanges: Array<{ changeId: string; anchorId: string; newText: string }>;
    comments: unknown[];
    paraIds: Record<string, string>;
  };
  assert.equal(preview.fileName, 'umowa-v2.redline.docx');
  assert.ok(preview.trackedChanges.length >= 1, 'redline preview should list detected differences');
  assert.ok(
    preview.trackedChanges.some((c) => c.newText.includes('Nowa klauzula dodana w wersji B')),
    'redline preview should contain the inserted clause text',
  );
  const firstAnchor = preview.trackedChanges[0]!.anchorId;
  assert.ok(preview.paraIds[firstAnchor], 'paraIds must map the tracked-change anchor for scroll-to-paragraph');

  // Authenticated bytes endpoint returns valid .docx containing w14:paraId matching paraIds.
  const bytesRes = await fetch(`${baseUrl}${preview.bytesUrl}`, { headers: authHeaders });
  assert.equal(bytesRes.status, 200);
  assert.match(bytesRes.headers.get('cache-control') ?? '', /no-store/i);
  const previewBytes = Buffer.from(await bytesRes.arrayBuffer());
  const zip = await JSZip.loadAsync(previewBytes);
  const docXml = await zip.file('word/document.xml')!.async('string');
  assert.ok(docXml.includes(preview.paraIds[firstAnchor]!), 'returned preview bytes carry matching w14:paraId');

  // Disk invariants: .redline.docx untouched, zero .asystent.* files created, no editable session opened for redline.
  assert.equal(sha256(await fs.readFile(redlinePath)), redlineHashBefore, '.redline.docx on disk must remain byte-for-byte unchanged');
  const entries = await fs.readdir(dir);
  assert.deepEqual(
    entries.filter((name) => name.includes('.asystent.')),
    [],
    'previewing .redline.docx must never create .asystent.docx or .asystent.session.json',
  );

  // Trop contract: POST /api/documents/open and MCP open_document MUST still refuse .redline.docx.
  const openRes = await fetch(`${baseUrl}/api/documents/open`, {
    method: 'POST',
    headers: { ...authHeaders, 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath: 'umowa-v2.redline.docx' }),
  });
  assert.equal(openRes.status, 400);
  const mcpOpenRes = await fetch(`${baseUrl}/api/mcp/call`, {
    method: 'POST',
    headers: { ...authHeaders, 'Content-Type': 'application/json' },
    body: JSON.stringify({ tool: 'open_document', args: { filePath: 'umowa-v2.redline.docx' } }),
  });
  assert.equal(mcpOpenRes.status, 400);
});

test('R6-redline-preview-2: security and validation guards refuse non-redline files, traversal, symlinks, missing and corrupt files', async (t) => {
  const { dir, baseUrl, authHeaders } = await startTestServer(t);
  const outsideDir = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-outside-'));
  t.after(() => fs.rm(outsideDir, { recursive: true, force: true }));
  const outsideRedline = path.join(outsideDir, 'secret.redline.docx');
  await fs.writeFile(outsideRedline, await readUmowa());
  await fs.symlink(outsideRedline, path.join(dir, 'sym.redline.docx'));
  await fs.symlink(path.join(dir, 'umowa-v1.docx'), path.join(dir, 'internal-sym.redline.docx'));
  await fs.writeFile(path.join(dir, 'corrupt.redline.docx'), Buffer.from('not a zip file'));

  // Symlinks must not appear in listRedlineFiles.
  const listRes = await fetch(`${baseUrl}/api/workspace/files`, { headers: authHeaders });
  const listBody = (await listRes.json()) as { redlineFiles: Array<{ fileName: string }> };
  assert.ok(!listBody.redlineFiles.some((f) => f.fileName.includes('sym')), 'symlinks must not be listed in redlineFiles');

  // Non-redline .docx refused on both preview and bytes.
  for (const endpoint of ['/api/redlines/preview', '/api/redlines/bytes']) {
    const nonRedline = await fetch(`${baseUrl}${endpoint}?file=umowa-v1.docx`, { headers: authHeaders });
    assert.equal(nonRedline.status, 400, `${endpoint} must refuse non-.redline.docx`);

    const traversal = await fetch(`${baseUrl}${endpoint}?file=${encodeURIComponent('../outside.redline.docx')}`, { headers: authHeaders });
    assert.equal(traversal.status, 400, `${endpoint} must refuse path traversal`);

    const extSymlink = await fetch(`${baseUrl}${endpoint}?file=sym.redline.docx`, { headers: authHeaders });
    assert.equal(extSymlink.status, 400, `${endpoint} must refuse external symlink`);

    const intSymlink = await fetch(`${baseUrl}${endpoint}?file=internal-sym.redline.docx`, { headers: authHeaders });
    assert.equal(intSymlink.status, 400, `${endpoint} must refuse internal symlink`);

    const missing = await fetch(`${baseUrl}${endpoint}?file=nie-ma.redline.docx`, { headers: authHeaders });
    assert.equal(missing.status, 404, `${endpoint} must return 404 for missing file`);

    const corrupt = await fetch(`${baseUrl}${endpoint}?file=corrupt.redline.docx`, { headers: authHeaders });
    assert.equal(corrupt.status, 400, `${endpoint} must return 400 for corrupt zip/xml`);
  }
});

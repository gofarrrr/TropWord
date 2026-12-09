import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { createServer } from '../../server';

const TOKEN = 'd'.repeat(64);
const LAWYER = 'r.pr. Anna Nowak';
const EDYTOR_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/edytor');

async function buildWordCraftDocx(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await fs.readFile(path.join(EDYTOR_FIXTURES, 'umowa-lo.docx')));
  const docXml = await zip.file('word/document.xml')!.async('string');
  const sectIdx = docXml.lastIndexOf('<w:sectPr');
  assert.ok(sectIdx !== -1);
  const para =
    `<w:p><w:commentRangeStart w:id="50"/><w:r><w:t xml:space="preserve">Zapis testowy: </w:t></w:r>` +
    `<w:ins w:id="901" w:author="WordCraft User" w:date="2026-12-08T10:15:30Z"><w:r><w:t>klauzula z WordCraft</w:t></w:r></w:ins>` +
    `<w:commentRangeEnd w:id="50"/><w:r><w:commentReference w:id="50"/></w:r></w:p>`;
  zip.file('word/document.xml', `${docXml.slice(0, sectIdx)}${para}${docXml.slice(sectIdx)}`);
  zip.file(
    'word/comments.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:comment w:id="50" w:author="WordCraft User" w:date="2026-12-08T10:16:00Z" w:initials="WU"><w:p><w:r><w:t>Komentarz roboczy z WordCraft.</w:t></w:r></w:p></w:comment>` +
      `</w:comments>`,
  );
  zip.file(
    'word/people.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">` +
      `<w15:person w15:author="WordCraft User"><w15:presenceInfo w15:providerId="None" w15:userId="WordCraft User"/></w15:person>` +
      `</w15:people>`,
  );
  const relsXml = await zip.file('word/_rels/document.xml.rels')!.async('string');
  zip.file(
    'word/_rels/document.xml.rels',
    relsXml.replace(
      '</Relationships>',
      `<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>` +
        `<Relationship Id="rId91" Type="http://schemas.openxmlformats.org/office/2011/relationships/people" Target="people.xml"/></Relationships>`,
    ),
  );
  const ctXml = await zip.file('[Content_Types].xml')!.async('string');
  zip.file(
    '[Content_Types].xml',
    ctXml.replace(
      '</Types>',
      `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>` +
        `<Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/></Types>`,
    ),
  );
  const coreXml = await zip.file('docProps/core.xml')!.async('string');
  zip.file(
    'docProps/core.xml',
    coreXml
      .replace(/<dc:creator>[^<]*<\/dc:creator>/, '<dc:creator>WordCraft User</dc:creator>')
      .replace(/<cp:lastModifiedBy>[^<]*<\/cp:lastModifiedBy>/, '<cp:lastModifiedBy>WordCraft User</cp:lastModifiedBy>'),
  );
  const appXml = await zip.file('docProps/app.xml')!.async('string');
  zip.file('docProps/app.xml', appXml.replace(/<Application>[^<]*<\/Application>/, '<Application>WordCraft</Application>'));
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function startAliasServer(t: TestContext) {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rwc5-route-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  const docBytes = await buildWordCraftDocx();
  await fs.writeFile(path.join(workspace, 'Umowa.docx'), docBytes);
  const srv = await createServer({ workspace, token: TOKEN, author: LAWYER, port: 0, serveUi: false });
  t.after(srv.close);
  const address = srv.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  return { workspace, origin, port: address.port, srv };
}

async function openDoc(origin: string, filePath: string) {
  const res = await fetch(`${origin}/api/documents/open`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ filePath, mode: 'review' }),
  });
  assert.equal(res.status, 200);
  return res.json() as Promise<{
    docId: string;
    snapshot: {
      authorAliasWarnings?: Array<{ alias: string; kind: string }>;
      confirmedAuthorAliases?: string[];
      cleanExportBlockers?: string[];
    };
  }>;
}

test('R-WC5-HTTP-1 POST /api/documents/:docId/author-aliases enforces auth, validates input, persists alias, unblocks clean export, and supports revoke', async (t: TestContext) => {
  const { workspace, origin, port, srv } = await startAliasServer(t);
  const opened = await openDoc(origin, 'Umowa.docx');
  assert.equal(opened.snapshot.authorAliasWarnings?.[0]?.alias, 'WordCraft User');
  assert.ok((opened.snapshot.cleanExportBlockers ?? []).length > 0);

  const launchToken = srv.issueLaunchToken();
  const exchanged = await fetch(`${origin}/api/auth/exchange`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin },
    body: JSON.stringify({ token: launchToken }),
  });
  assert.equal(exchanged.status, 200);
  const sessionCookie = exchanged.headers.get('Set-Cookie')!.split(';')[0];

  const endpoint = `${origin}/api/documents/${opened.docId}/author-aliases`;

  // 1. Auth checks: no auth, cookie-only CSRF, wrong token, forged cookie -> 401
  assert.equal(
    (await fetch(endpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin },
      body: JSON.stringify({ alias: 'WordCraft User', treatAsOwn: true }),
    })).status,
    401,
  );
  assert.equal(
    (await fetch(endpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, Cookie: sessionCookie },
      body: JSON.stringify({ alias: 'WordCraft User', treatAsOwn: true }),
    })).status,
    401,
  );
  assert.equal(
    (await fetch(endpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': '0'.repeat(64) },
      body: JSON.stringify({ alias: 'WordCraft User', treatAsOwn: true }),
    })).status,
    401,
  );
  assert.equal(
    (await fetch(endpoint, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Origin: origin,
        'X-LexDocx-Token': TOKEN,
        Cookie: `lex_docx_session_${port}=${'f'.repeat(64)}`,
      },
      body: JSON.stringify({ alias: 'WordCraft User', treatAsOwn: true }),
    })).status,
    401,
  );

  // 2. Input validation -> 400 / 404
  assert.equal(
    (await fetch(endpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN, Cookie: sessionCookie },
      body: JSON.stringify({ alias: '   ' }),
    })).status,
    400,
  );
  assert.equal(
    (await fetch(endpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN, Cookie: sessionCookie },
      body: JSON.stringify({ alias: 'WordCraft User', treatAsOwn: 'yes' }),
    })).status,
    400,
  );
  assert.equal(
    (await fetch(endpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN, Cookie: sessionCookie },
      body: JSON.stringify({ alias: 'Asystent', treatAsOwn: true }),
    })).status,
    400,
  );
  assert.equal(
    (await fetch(endpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN, Cookie: sessionCookie },
      body: JSON.stringify({ alias: 'Nieistniejący Autor', treatAsOwn: true }),
    })).status,
    400,
  );
  assert.equal(
    (await fetch(`${origin}/api/documents/missing-doc/author-aliases`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN, Cookie: sessionCookie },
      body: JSON.stringify({ alias: 'WordCraft User', treatAsOwn: true }),
    })).status,
    404,
  );

  // 3. Before confirmation: clean export blocked (400) with alias hint
  const blockedClean = await fetch(`${origin}/api/documents/${opened.docId}/export`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ mode: 'clean', lawyerAuthor: LAWYER }),
  });
  assert.equal(blockedClean.status, 400);
  const blockedBody = (await blockedClean.json()) as { error?: string };
  assert.match(blockedBody.error ?? '', /WordCraft User/);
  assert.match(blockedBody.error ?? '', /alias/i);

  // 4. Confirm alias -> 200, export-info clears cleanExportBlockers, sidecar persists confirmedAuthorAliases
  const confirmedRes = await fetch(endpoint, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN, Cookie: sessionCookie },
    body: JSON.stringify({ alias: 'WordCraft User', treatAsOwn: true }),
  });
  assert.equal(confirmedRes.status, 200);
  const confirmedBody = (await confirmedRes.json()) as {
    ok: boolean;
    confirmedAuthorAliases: string[];
    snapshot: { authorAliasWarnings?: unknown[]; cleanExportBlockers?: string[] };
  };
  assert.equal(confirmedBody.ok, true);
  assert.deepEqual(confirmedBody.confirmedAuthorAliases, ['WordCraft User']);
  assert.equal(confirmedBody.snapshot.authorAliasWarnings, undefined);
  assert.deepEqual(confirmedBody.snapshot.cleanExportBlockers, []);

  const exportInfo = (await (
    await fetch(`${origin}/api/documents/${opened.docId}/export-info`, {
      headers: { Origin: origin, 'X-LexDocx-Token': TOKEN },
    })
  ).json()) as { cleanExportBlockers?: string[]; confirmedAuthorAliases?: string[] };
  assert.deepEqual(exportInfo.cleanExportBlockers, []);
  assert.deepEqual(exportInfo.confirmedAuthorAliases, ['WordCraft User']);

  const sidecar = JSON.parse(await fs.readFile(path.join(workspace, 'Umowa.asystent.session.json'), 'utf8')) as {
    confirmedAuthorAliases?: string[];
  };
  assert.deepEqual(sidecar.confirmedAuthorAliases, ['WordCraft User']);

  // 5. Clean export now succeeds and .klient.docx rewrites WordCraft User -> r.pr. Anna Nowak
  const cleanOk = await fetch(`${origin}/api/documents/${opened.docId}/export`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ mode: 'clean', lawyerAuthor: LAWYER }),
  });
  assert.equal(cleanOk.status, 200);

  const clientOk = await fetch(`${origin}/api/documents/${opened.docId}/export`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ mode: 'redline', lawyerAuthor: LAWYER }),
  });
  assert.equal(clientOk.status, 200);
  const klientZip = await JSZip.loadAsync(await fs.readFile(path.join(workspace, 'Umowa.klient.docx')));
  assert.doesNotMatch(await klientZip.file('word/document.xml')!.async('string'), /WordCraft User/);
  assert.doesNotMatch(await klientZip.file('docProps/app.xml')!.async('string'), /WordCraft/i);

  // 6. Revoke alias -> 200, warning returns and clean export is blocked again
  const revokedRes = await fetch(endpoint, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN, Cookie: sessionCookie },
    body: JSON.stringify({ alias: 'WordCraft User', treatAsOwn: false }),
  });
  assert.equal(revokedRes.status, 200);
  const revokedBody = (await revokedRes.json()) as {
    confirmedAuthorAliases: string[];
    snapshot: { authorAliasWarnings?: Array<{ alias: string }>; cleanExportBlockers?: string[] };
  };
  assert.deepEqual(revokedBody.confirmedAuthorAliases, []);
  assert.equal(revokedBody.snapshot.authorAliasWarnings?.[0]?.alias, 'WordCraft User');
  assert.ok((revokedBody.snapshot.cleanExportBlockers ?? []).length > 0);
});

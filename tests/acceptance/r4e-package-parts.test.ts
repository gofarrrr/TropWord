/**
 * R4e (Sol, ponowna recenzja R4c i R4d): klasy bledow, nie przypadki.
 *  1. Czesc komentarzy rozpoznajemy po DOKLADNYM typie relacji (Transitional i Strict), nigdy po koncowce adresu:
 *     wlasna relacja `https://example.test/workflow/comments` do customXml nie moze zostac usunieta.
 *  2. Czy czesc jest XML-em, ustala to pakiet (typ tresci, zawartosc), nie rozszerzenie: czesc komentarzy o nazwie
 *     `word/comments.data` znika w obu eksportach, a sierota `comments.data` z komentarzem Asystenta zatrzymuje oba.
 *  3. CDATA i kody znakow w wartosci dc:creator sa czytane jako tekst, nie jako surowy zapis.
 *  4. Po usunieciu czesci nie zostaje zadna relacja do niej (takze o wlasnym typie), a nowa relacja do brakujacej
 *     czesci zatrzymuje eksport.
 *  5. Daty zmian: w16du:dateUtc ma te sama minute co w:date (ekran obiecuje zaokraglenie do minuty).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, fixtureBytes, inspect, openCase, type Case } from './helpers';

const NAME = 'mec. Anna Nowak';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const COMMENT_PART_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml';

async function reopened(engine: (typeof ENGINES)[number], bytes: Uint8Array): Promise<Case> {
  return openCase(engine, 'umowa-lo', LAWYER, Buffer.from(bytes));
}

/** The working copy of a case in which the assistant wrote one comment. */
async function commentedBytes(engine: (typeof ENGINES)[number]): Promise<Uint8Array> {
  const source = await openCase(engine, 'umowa-lo');
  try {
    const { anchors } = await inspect(source);
    const answer = await call(source, 'propose_comment', {
      anchorId: anchors[1].anchorId, quote: anchors[1].visibleText.slice(0, 6), body: 'Strategia: ustąpić przy 15%.', category: 'risk',
    });
    assert.equal(answer.status, 'applied', answer.reason);
    return fs.readFileSync(source.workingPath);
  } finally {
    source.cleanup();
  }
}

async function load(file: string): Promise<JSZip> {
  return JSZip.loadAsync(fs.readFileSync(file));
}

const allText = async (zip: JSZip): Promise<string> => (await Promise.all(Object.values(zip.files).filter((entry) => !entry.dir).map((entry) => entry.async('string')))).join('\n');

/** Every internal relationship target of the package that is not a part of it. */
async function danglingTargets(zip: JSZip): Promise<string[]> {
  const missing: string[] = [];
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !entry.name.endsWith('.rels')) continue;
    const xml = await entry.async('string');
    const base = entry.name.replace(/_rels\/[^/]*\.rels$/, '');
    for (const [tag] of xml.matchAll(/<Relationship\b[^>]*>/g)) {
      if (/TargetMode="External"/.test(tag)) continue;
      const target = /Target="([^"]*)"/.exec(tag)?.[1];
      if (!target) continue;
      const resolved = target.startsWith('/') ? target.slice(1) : `${base}${target}`.replace(/[^/]+\/\.\.\//g, '');
      if (!zip.file(resolved)) missing.push(`${entry.name} -> ${resolved}`);
    }
  }
  return missing;
}

for (const engine of ENGINES) {
  test(`[${engine}] R4e-1 a relationship of a custom type that ends in /comments is not a comments part: its target survives both exports`, async (t) => {
    const zip = await JSZip.loadAsync(await commentedBytes(engine));
    zip.file('customXml/workflow.xml', '<workflow xmlns="https://example.test/w"><note>Notatka procesu kancelarii</note></workflow>');
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
    zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>', '<Relationship Id="rIdWorkflow1" Type="https://example.test/workflow/comments" Target="../customXml/workflow.xml"/></Relationships>'));
    const c = await reopened(engine, await zip.generateAsync({ type: 'uint8array' }));
    t.after(c.cleanup);
    for (const mode of ['redline', 'clean'] as const) {
      const out = await c.hub.exportForClient(c.docId, mode, NAME);
      const result = await load(out.outputPath);
      assert.ok(result.file('customXml/workflow.xml'), `${mode}: the custom part is still in the package`);
      assert.match(await allText(result), /Notatka procesu kancelarii/, mode);
      assert.match(await result.file('word/_rels/document.xml.rels')!.async('string'), /https:\/\/example\.test\/workflow\/comments/, `${mode}: and its relationship`);
    }
  });

  test(`[${engine}] R4e-2 a comments part called word/comments.data (relationship and content type changed) is removed by both exports and counted on the redline screen`, async (t) => {
    const zip = await JSZip.loadAsync(await commentedBytes(engine));
    const comments = await zip.file('word/comments.xml')!.async('uint8array');
    zip.remove('word/comments.xml');
    zip.file('word/comments.data', comments);
    zip.file('word/_rels/document.xml.rels', (await zip.file('word/_rels/document.xml.rels')!.async('string')).replace('Target="comments.xml"', 'Target="comments.data"'));
    zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml')!.async('string')).replace('PartName="/word/comments.xml"', 'PartName="/word/comments.data"'));
    const c = await reopened(engine, await zip.generateAsync({ type: 'uint8array' }));
    t.after(c.cleanup);
    const snapshot = await inspect(c) as unknown as { assistantComments?: number };
    assert.equal(snapshot.assistantComments, 1, 'the redline screen counts the comment of the assistant');
    for (const mode of ['redline', 'clean'] as const) {
      const out = await c.hub.exportForClient(c.docId, mode, NAME);
      const result = await load(out.outputPath);
      assert.doesNotMatch(await allText(result), /Strategia/, `${mode}: the text of the comment is nowhere`);
      assert.equal(result.file('word/comments.data'), null, `${mode}: the part is gone`);
      assert.doesNotMatch(await result.file('[Content_Types].xml')!.async('string'), /comments\.data/, mode);
      assert.deepEqual(await danglingTargets(result), [], mode);
    }
  });

  test(`[${engine}] R4e-2 an orphan comments.data with a comment of the assistant (no relationship, no content type) stops both exports and names the part`, async (t) => {
    const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
    zip.file('word/comments.data', `<?xml version="1.0" encoding="UTF-8"?><w:comments xmlns:w="${W}"><w:comment w:id="77" w:author="Asystent"><w:p><w:r><w:t>Ukryte uwagi Asystenta</w:t></w:r></w:p></w:comment></w:comments>`);
    const c = await reopened(engine, await zip.generateAsync({ type: 'uint8array' }));
    t.after(c.cleanup);
    for (const mode of ['redline', 'clean'] as const) {
      await assert.rejects(() => c.hub.exportForClient(c.docId, mode, NAME), /word\/comments\.data/, mode);
    }
  });

  test(`[${engine}] R4e-3 dc:creator written as CDATA is read as the text it is: the assistant name does not leave in either export`, async (t) => {
    const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
    const core = await zip.file('docProps/core.xml')!.async('string');
    const next = core.replace(/<dc:creator>[^<]*<\/dc:creator>/, '<dc:creator><![CDATA[Asystent]]></dc:creator>');
    assert.notEqual(next, core);
    zip.file('docProps/core.xml', next);
    const c = await reopened(engine, await zip.generateAsync({ type: 'uint8array' }));
    t.after(c.cleanup);
    for (const mode of ['redline', 'clean'] as const) {
      let output: string | undefined;
      try {
        output = (await c.hub.exportForClient(c.docId, mode, NAME)).outputPath;
      } catch (error) {
        assert.match(error instanceof Error ? error.message : String(error), /Asystent|tożsamość/, `${mode}: a refusal names the identity`);
        continue;
      }
      const result = await load(output);
      assert.doesNotMatch(await result.file('docProps/core.xml')!.async('string'), /Asystent/i, `${mode}: core.xml no longer names the assistant`);
    }
  });

  test(`[${engine}] R4e-4 a second relationship to the comments part is removed together with it, and the package has no dangling relationship`, async (t) => {
    const zip = await JSZip.loadAsync(await commentedBytes(engine));
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
    zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>', '<Relationship Id="rIdNote1" Type="https://example.test/rel/note" Target="comments.xml"/></Relationships>'));
    const c = await reopened(engine, await zip.generateAsync({ type: 'uint8array' }));
    t.after(c.cleanup);
    for (const mode of ['redline', 'clean'] as const) {
      const out = await c.hub.exportForClient(c.docId, mode, NAME);
      const result = await load(out.outputPath);
      assert.equal(result.file('word/comments.xml'), null, `${mode}: the part is gone`);
      assert.doesNotMatch(await result.file('word/_rels/document.xml.rels')!.async('string'), /comments\.xml/, `${mode}: no relationship points to it`);
      assert.deepEqual(await danglingTargets(result), [], mode);
    }
  });

  test(`[${engine}] R4e-5 a revision of the assistant with w16du:dateUtc gets the same rounded minute in w:date and w16du:dateUtc`, async (t) => {
    const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
    const document = await zip.file('word/document.xml')!.async('string');
    const next = document.replace(/(<w:p\b[^>]*>)/, '$1<w:ins xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du" w:id="905" w:author="Asystent" w:date="2026-01-01T10:15:42Z" w16du:dateUtc="2026-01-01T09:15:42Z"><w:r><w:t>Wstawka</w:t></w:r></w:ins>');
    assert.notEqual(next, document);
    zip.file('word/document.xml', next);
    const c = await reopened(engine, await zip.generateAsync({ type: 'uint8array' }));
    t.after(c.cleanup);
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME);
    const xml = await (await load(out.outputPath)).file('word/document.xml')!.async('string');
    assert.doesNotMatch(xml, /T09:15:42Z|T10:15:42Z/, 'the seconds of the original dates are gone');
    const element = /<w:ins\b[^>]*w:author="mec\. Anna Nowak"[^>]*>/.exec(xml)?.[0] ?? '';
    const date = /w:date="([^"]*)"/.exec(element)?.[1];
    const utc = /dateUtc="([^"]*)"/.exec(element)?.[1];
    assert.ok(date && /:\d\d:00(?:\.000)?Z$/.test(date), `w:date is rounded to the minute: ${element}`);
    assert.equal(utc, date, 'w16du:dateUtc has the same minute as w:date');
  });
}

test('R4e-1 the comment parts are found by the exact relationship types (Transitional and Strict) or content type, never by a suffix', async () => {
  const { findCommentParts } = await import('../../src/core/comment-parts');
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/by-type.data" ContentType="${COMMENT_PART_TYPE}"/></Types>`);
  zip.file('word/document.xml', '<w:document/>');
  for (const name of ['strict.xml', 'custom.xml', 'by-type.data', 'ext.xml']) zip.file(`word/${name}`, '<x/>');
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="a" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/comments" Target="strict.xml"/>' +
    '<Relationship Id="b" Type="https://example.test/workflow/comments" Target="custom.xml"/>' +
    '<Relationship Id="c" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="ext.xml"/></Relationships>');
  const parts = await findCommentParts(zip);
  assert.deepEqual(parts.comments.sort(), ['word/by-type.data', 'word/strict.xml']);
  assert.deepEqual(parts.extended, ['word/ext.xml']);
  assert.ok(![...parts.comments, ...parts.extended, ...parts.ids, ...parts.extensible, ...parts.people].includes('word/custom.xml'));
});

test('R4e-6 the Strict URIs of the known namespaces are canonical too (r, vt, mc, extended properties)', async () => {
  const { namespaceBindingProblems } = await import('../../src/core/namespace-check');
  const strict = '<w:document xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"><w:body/></w:document>';
  assert.deepEqual(namespaceBindingProblems('word/document.xml', strict), []);
  const app = '<Properties xmlns="http://purl.oclc.org/ooxml/officeDocument/extendedProperties" xmlns:vt="http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes"/>';
  assert.deepEqual(namespaceBindingProblems('docProps/app.xml', app), []);
  // Since R4f only a namespace that is USED under an unusual prefix is a problem (and `r`, `vt`, `mc` are not read by prefix).
  const aliased = '<w:document xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:x="http://purl.oclc.org/ooxml/wordprocessingml/main"><x:body/></w:document>';
  assert.deepEqual(namespaceBindingProblems('word/document.xml', aliased).map((problem) => [problem.prefix, problem.expected]), [['x', ['w']]]);
});

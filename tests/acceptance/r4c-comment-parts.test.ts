/**
 * R4c-B (Sol): czesci komentarzy (comments, commentsExtended, commentsIds, commentsExtensible, people) sa znajdowane po
 * TYPIE relacji, nie po nazwie pliku. Pakiet z czescia komentarzy nazwana inaczej (relacja i wpis w typach tresci
 * zmienione, prefiksy typowe) traci komentarze Asystenta w obu eksportach; czesc, jej relacja i wpis Override znikaja,
 * gdy nie zostaje w niej zaden komentarz, a pakiet z czescia komentarzy bez relacji (sierota) jest odrzucany.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, fixtureBytes, inspect, openCase } from './helpers';

const NAME = 'mec. Anna Nowak';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const kinds = /\/(comments|commentsExtended|commentsIds|commentsExtensible)$/;

/** The package with every comment part renamed (`word/x.xml` -> `word/contract-x.xml`), its relationship and its content type changed. */
async function withRenamedCommentParts(bytes: Uint8Array): Promise<{ bytes: Buffer; renamed: string[] }> {
  const zip = await JSZip.loadAsync(bytes);
  let rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
  let types = await zip.file('[Content_Types].xml')!.async('string');
  const renamed: string[] = [];
  for (const [tag] of rels.matchAll(/<Relationship\b[^>]*>/g)) {
    const type = /Type="([^"]*)"/.exec(tag)![1];
    const target = /Target="([^"]*)"/.exec(tag)![1];
    if (!kinds.test(type)) continue;
    const from = `word/${target}`;
    const to = `word/contract-${target}`;
    zip.file(to, await zip.file(from)!.async('uint8array'));
    zip.remove(from);
    rels = rels.replace(`Target="${target}"`, `Target="contract-${target}"`);
    types = types.replace(`PartName="/${from}"`, `PartName="/${to}"`);
    renamed.push(to);
  }
  zip.file('word/_rels/document.xml.rels', rels);
  zip.file('[Content_Types].xml', types);
  return { bytes: Buffer.from(await zip.generateAsync({ type: 'uint8array' })), renamed };
}

async function dump(file: string): Promise<{ names: string[]; all: string; rels: string; types: string }> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const names: string[] = [];
  const texts: string[] = [];
  for (const entry of Object.values(zip.files)) {
    if (entry.dir) continue;
    names.push(entry.name);
    texts.push(await entry.async('string'));
  }
  return { names, all: texts.join('\n'), rels: (await zip.file('word/_rels/document.xml.rels')?.async('string')) ?? '', types: (await zip.file('[Content_Types].xml')?.async('string')) ?? '' };
}

async function renamedCase(engine: (typeof ENGINES)[number], fixture: string) {
  const source = await openCase(engine, fixture);
  const { anchors } = await inspect(source);
  const answer = await call(source, 'propose_comment', {
    anchorId: anchors[1].anchorId, quote: anchors[1].visibleText.slice(0, 6), body: 'Strategia: ustąpić przy 15%.', category: 'risk',
  });
  assert.equal(answer.status, 'applied', answer.reason);
  const { bytes, renamed } = await withRenamedCommentParts(fs.readFileSync(source.workingPath));
  source.cleanup();
  assert.ok(renamed.length >= 1, 'the package has comment parts to rename');
  assert.ok(renamed.every((name) => name.startsWith('word/contract-')));
  return { c: await openCase(engine, fixture, LAWYER, bytes), renamed };
}

for (const engine of ENGINES) {
  test(`[${engine}] R4c a comments part under another name loses the assistant comment in the redline, and the part with its relationship and content type goes when nothing is left in it`, async (t) => {
    const { c, renamed } = await renamedCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME);
    const { names, all, rels, types } = await dump(out.outputPath);
    assert.doesNotMatch(all, /Strategia/, 'the comment text is nowhere in the ZIP');
    assert.deepEqual(names.filter((name) => /contract-/.test(name)), [], 'no comment part is left');
    assert.doesNotMatch(rels, /relationships\/comments|commentsExtended|commentsIds|commentsExtensible/);
    assert.doesNotMatch(types, /contract-/);
    assert.doesNotMatch(all, /commentRangeStart|commentRangeEnd|commentReference/);
    assert.equal(out.assistantCommentsExcluded, 1);
    assert.ok(renamed.length >= 1);
  });

  test(`[${engine}] R4c the clean export leaves no part, relationship or content type of the comments, whatever the part is called`, async (t) => {
    const { c } = await renamedCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const out = await c.hub.exportForClient(c.docId, 'clean', NAME);
    const { names, all, rels, types } = await dump(out.outputPath);
    assert.doesNotMatch(all, /Strategia/);
    assert.deepEqual(names.filter((name) => /contract-/.test(name)), []);
    assert.doesNotMatch(rels, /relationships\/comments|commentsExtended|commentsIds|commentsExtensible/);
    assert.doesNotMatch(types, /contract-/);
  });

  test(`[${engine}] R4c with the assistant comments included the renamed part stays, with the comment under the lawyer's name`, async (t) => {
    const { c } = await renamedCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' });
    const { names, all, rels } = await dump(out.outputPath);
    assert.ok(names.some((name) => /contract-comments\.xml$/.test(name)));
    assert.match(all, /Strategia/);
    assert.doesNotMatch(all, /w:author="Asystent"/);
    assert.match(rels, /contract-comments\.xml/);
  });

  test(`[${engine}] R4c a renamed comments part that still holds a comment of another author is kept, without the assistant's`, async (t) => {
    const { c } = await renamedCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const original = await JSZip.loadAsync(fixtureBytes('recenzja-lo'));
    const foreignText = /<w:t[^>]*>([^<]{6,})<\/w:t>/.exec(await original.file('word/comments.xml')!.async('string'))![1];
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME);
    const { names, all } = await dump(out.outputPath);
    assert.ok(names.some((name) => /contract-comments\.xml$/.test(name)), 'the part stays: a comment of another author is in it');
    assert.doesNotMatch(all, /Strategia/);
    assert.ok(all.includes(foreignText), 'the comment of the other author is untouched');
  });

  test(`[${engine}] R4c a comments part that no relationship points to cannot be handled: both exports refuse and name it`, async (t) => {
    const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
    zip.file('word/hidden.xml', `<w:comments xmlns:w="${W}"><w:comment w:id="77" w:author="Asystent"><w:p><w:r><w:t>Ukryte uwagi Asystenta</w:t></w:r></w:p></w:comment></w:comments>`);
    const c = await openCase(engine, 'umowa-lo', LAWYER, Buffer.from(await zip.generateAsync({ type: 'uint8array' })));
    t.after(c.cleanup);
    for (const mode of ['redline', 'clean'] as const) {
      await assert.rejects(() => c.hub.exportForClient(c.docId, mode, NAME), /word\/hidden\.xml/, mode);
    }
  });
}

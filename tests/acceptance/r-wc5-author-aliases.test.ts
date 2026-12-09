/**
 * R-WC5 (G4, docs/review/sonda-wordcraft.md):
 * When the lawyer edits a document in WordCraft (or another external editor), tracked changes
 * and comments are saved under the default author "WordCraft User" or under a variant of the
 * lawyer's name (e.g. "Anna Nowak" vs "r.pr. Anna Nowak").
 *
 * Without alias detection & explicit confirmation:
 * - Clean export (.final.docx) is hard-blocked with no explanation of a likely alias.
 * - Client redline export (.klient.docx) leaves "WordCraft User" in revisions, comments,
 *   word/people.xml and docProps/core.xml, and leaks Application=WordCraft in docProps/app.xml.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import type { DocumentSnapshot } from '../../src/core/types';
import { checkPackage } from '../helpers/ooxml-integrity';
import { ENGINES, fixtureBytes, inspect, loadParts, openCase, partText, reopenCase } from './helpers';

const LAWYER_ANNA = 'r.pr. Anna Nowak';

interface AliasDocOptions {
  author: string;
  initials: string;
  insertedText: string;
  commentText: string;
  application?: string;
  lastModifiedBy?: string;
  creator?: string;
  extraForeignAuthor?: string;
  extraForeignText?: string;
}

/**
 * Builds a valid synthetic .docx derived from umowa-lo.docx containing:
 * - a tracked insertion authored by `author` (and optionally a second genuine foreign author),
 * - a comment authored by `author` in word/comments.xml (wired in [Content_Types].xml & rels),
 * - a word/people.xml person record for `author` (wired in [Content_Types].xml & rels),
 * - docProps/core.xml (creator + lastModifiedBy) and docProps/app.xml (Application).
 */
export async function buildSyntheticAliasDocx(opts: AliasDocOptions): Promise<Buffer> {
  const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));

  // 1. Add tracked change + comment range markers in word/document.xml
  const docXml = await zip.file('word/document.xml')!.async('string');
  const sectIdx = docXml.lastIndexOf('<w:sectPr');
  assert.ok(sectIdx !== -1, 'expected <w:sectPr in umowa-lo word/document.xml');

  const aliasParagraph =
    `<w:p>` +
    `<w:commentRangeStart w:id="50"/>` +
    `<w:r><w:t xml:space="preserve">Zapis testowy: </w:t></w:r>` +
    `<w:ins w:id="901" w:author="${opts.author}" w:date="2026-12-08T10:15:30Z">` +
    `<w:r><w:t>${opts.insertedText}</w:t></w:r>` +
    `</w:ins>` +
    `<w:commentRangeEnd w:id="50"/>` +
    `<w:r><w:commentReference w:id="50"/></w:r>` +
    `</w:p>`;

  const extraForeignParagraph = opts.extraForeignAuthor
    ? `<w:p>` +
      `<w:r><w:t xml:space="preserve">Klauzula strony przeciwnej: </w:t></w:r>` +
      `<w:ins w:id="902" w:author="${opts.extraForeignAuthor}" w:date="2026-12-08T11:00:00Z">` +
      `<w:r><w:t>${opts.extraForeignText ?? 'propozycja kontrahenta'}</w:t></w:r>` +
      `</w:ins>` +
      `</w:p>`
    : '';

  zip.file(
    'word/document.xml',
    `${docXml.slice(0, sectIdx)}${aliasParagraph}${extraForeignParagraph}${docXml.slice(sectIdx)}`,
  );

  // 2. Add word/comments.xml
  const commentsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:comment w:id="50" w:author="${opts.author}" w:date="2026-12-08T10:16:00Z" w:initials="${opts.initials}">` +
    `<w:p><w:r><w:t>${opts.commentText}</w:t></w:r></w:p>` +
    `</w:comment>` +
    `</w:comments>`;
  zip.file('word/comments.xml', commentsXml);

  // 3. Add word/people.xml
  const extraPerson = opts.extraForeignAuthor
    ? `<w15:person w15:author="${opts.extraForeignAuthor}"><w15:presenceInfo w15:providerId="None" w15:userId="${opts.extraForeignAuthor}"/></w15:person>`
    : '';
  const peopleXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">` +
    `<w15:person w15:author="${opts.author}"><w15:presenceInfo w15:providerId="None" w15:userId="${opts.author}"/></w15:person>` +
    `${extraPerson}` +
    `</w15:people>`;
  zip.file('word/people.xml', peopleXml);

  // 4. Wire relationships in word/_rels/document.xml.rels
  const relsXml = await zip.file('word/_rels/document.xml.rels')!.async('string');
  const addedRels =
    `<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>` +
    `<Relationship Id="rId91" Type="http://schemas.openxmlformats.org/office/2011/relationships/people" Target="people.xml"/>`;
  zip.file('word/_rels/document.xml.rels', relsXml.replace('</Relationships>', `${addedRels}</Relationships>`));

  // 5. Wire overrides in [Content_Types].xml
  const ctXml = await zip.file('[Content_Types].xml')!.async('string');
  const addedOverrides =
    `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>` +
    `<Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/>`;
  zip.file('[Content_Types].xml', ctXml.replace('</Types>', `${addedOverrides}</Types>`));

  // 6. Update docProps/core.xml and docProps/app.xml
  const coreXml = await zip.file('docProps/core.xml')!.async('string');
  const nextCreator = opts.creator ?? opts.author;
  const nextModifiedBy = opts.lastModifiedBy ?? opts.author;
  zip.file(
    'docProps/core.xml',
    coreXml
      .replace(/<dc:creator>[^<]*<\/dc:creator>/, `<dc:creator>${nextCreator}</dc:creator>`)
      .replace(/<cp:lastModifiedBy>[^<]*<\/cp:lastModifiedBy>/, `<cp:lastModifiedBy>${nextModifiedBy}</cp:lastModifiedBy>`),
  );

  const appXml = await zip.file('docProps/app.xml')!.async('string');
  const nextApp = opts.application ?? 'WordCraft';
  zip.file(
    'docProps/app.xml',
    appXml.replace(/<Application>[^<]*<\/Application>/, `<Application>${nextApp}</Application>`),
  );

  return zip.generateAsync({ type: 'nodebuffer' });
}

type SnapshotWithAliases = DocumentSnapshot & {
  authorAliasWarnings?: Array<{
    alias: string;
    kind: 'default_alias' | 'name_variant';
    trackedChangesCount: number;
    commentsCount: number;
    message: string;
  }>;
  confirmedAuthorAliases?: string[];
};

type HubWithAliasAction = {
  setAuthorAlias?: (
    docId: string,
    alias: string,
    treatAsOwn: boolean,
  ) => Promise<{
    confirmedAuthorAliases: string[];
    snapshot: SnapshotWithAliases;
  }>;
};

for (const engine of ENGINES) {
  test(`[${engine}] R-WC5 final export blocked by WordCraft User explains the alias and unblocks after explicit confirmation`, async (t) => {
    const bytes = await buildSyntheticAliasDocx({
      author: 'WordCraft User',
      initials: 'WU',
      insertedText: 'poprawka prawnika z WordCraft',
      commentText: 'Notatka robocza z WordCraft.',
      application: 'WordCraft',
      lastModifiedBy: 'WordCraft User',
      creator: 'WordCraft User',
    });

    const c = await openCase(engine, 'umowa-wordcraft-final', LAWYER_ANNA, bytes);
    t.after(c.cleanup);

    // Without lawyer confirmation: clean export stays fail-closed (hard-blocked),
    // AND the refusal message names "WordCraft User" and explains the alias fix.
    let cleanError: Error | undefined;
    try {
      await c.hub.exportForClient(c.docId, 'clean', LAWYER_ANNA);
    } catch (err) {
      cleanError = err as Error;
    }
    assert.ok(cleanError, 'clean export must stay blocked without alias confirmation');
    assert.match(cleanError.message, /WordCraft User/);
    assert.match(cleanError.message, /alias/i, `clean export refusal must explain alias fix, got: ${cleanError.message}`);

    // Snapshot surfaces authorAliasWarnings for "WordCraft User".
    const before = (await inspect(c)) as unknown as SnapshotWithAliases;
    assert.ok(
      Array.isArray(before.authorAliasWarnings) && before.authorAliasWarnings.length === 1,
      `expected authorAliasWarnings for "WordCraft User", got ${JSON.stringify(before.authorAliasWarnings)}`,
    );
    assert.equal(before.authorAliasWarnings[0].alias, 'WordCraft User');
    assert.equal(before.authorAliasWarnings[0].kind, 'default_alias');
    assert.equal(before.authorAliasWarnings[0].trackedChangesCount, 1);
    assert.equal(before.authorAliasWarnings[0].commentsCount, 1);

    // Explicit lawyer confirmation unblocks .final.docx and scrubs WordCraft docProps.
    const hubWithAlias = c.hub as unknown as HubWithAliasAction;
    assert.equal(typeof hubWithAlias.setAuthorAlias, 'function', 'LexDocxHubService must expose explicit setAuthorAlias action');
    const confirmed = await hubWithAlias.setAuthorAlias!(c.docId, 'WordCraft User', true);
    assert.deepEqual(confirmed.confirmedAuthorAliases, ['WordCraft User']);
    assert.equal(confirmed.snapshot.authorAliasWarnings, undefined);

    const finalOut = await c.hub.exportForClient(c.docId, 'clean', LAWYER_ANNA);
    const finalParts = await loadParts(fs.readFileSync(finalOut.outputPath));
    assert.match(partText(finalParts, 'word/document.xml'), /poprawka prawnika z WordCraft/);
    assert.doesNotMatch(partText(finalParts, 'word/document.xml'), /<w:ins\b/);
    assert.doesNotMatch(partText(finalParts, 'docProps/app.xml'), /WordCraft/i);
    assert.doesNotMatch(partText(finalParts, 'docProps/core.xml'), /WordCraft User/i);
    assert.doesNotMatch(partText(finalParts, 'word/people.xml'), /WordCraft User/i);
  });

  test(`[${engine}] R-WC5 .klient.docx scrubs WordCraft docProps and rewrites confirmed WordCraft User in revisions, comments, people.xml and docProps`, async (t) => {
    const bytes = await buildSyntheticAliasDocx({
      author: 'WordCraft User',
      initials: 'WU',
      insertedText: 'zmiana z WordCraft do klienta',
      commentText: 'Komentarz z WordCraft.',
      application: 'WordCraft',
      lastModifiedBy: 'WordCraft User',
      creator: 'WordCraft User',
    });

    const c = await openCase(engine, 'umowa-wordcraft-klient', LAWYER_ANNA, bytes);
    t.after(c.cleanup);

    // Before confirmation: docProps must not leak Application=WordCraft or lastModifiedBy=WordCraft User,
    // while unconfirmed revisions/comments are NOT silently remapped.
    const unconfirmedClient = await c.hub.exportForClient(c.docId, 'redline', LAWYER_ANNA);
    const unconfirmedParts = await loadParts(fs.readFileSync(unconfirmedClient.outputPath));
    assert.doesNotMatch(
      partText(unconfirmedParts, 'docProps/app.xml'),
      /WordCraft/i,
      'docProps/app.xml in .klient.docx must not leak Application=WordCraft',
    );
    assert.doesNotMatch(
      partText(unconfirmedParts, 'docProps/core.xml'),
      /WordCraft User/i,
      'docProps/core.xml in .klient.docx must not leak lastModifiedBy=WordCraft User',
    );
    assert.match(
      partText(unconfirmedParts, 'word/document.xml'),
      /w:author="WordCraft User"/,
      'unconfirmed alias revisions must not be silently remapped in .klient.docx',
    );

    // After explicit confirmation: .klient.docx rewrites "WordCraft User" to "r.pr. Anna Nowak"
    // across revisions, comments, word/people.xml and docProps.
    const hubWithAlias = c.hub as unknown as HubWithAliasAction;
    assert.equal(typeof hubWithAlias.setAuthorAlias, 'function');
    await hubWithAlias.setAuthorAlias!(c.docId, 'WordCraft User', true);

    const clientOut = await c.hub.exportForClient(c.docId, 'redline', LAWYER_ANNA, { overwrite: true });
    const clientParts = await loadParts(fs.readFileSync(clientOut.outputPath));
    for (const part of ['word/document.xml', 'word/comments.xml', 'word/people.xml', 'docProps/core.xml', 'docProps/app.xml']) {
      assert.doesNotMatch(
        partText(clientParts, part),
        /WordCraft User/i,
        `${part} in .klient.docx must not contain "WordCraft User" after confirmation`,
      );
    }
    assert.doesNotMatch(partText(clientParts, 'docProps/app.xml'), /WordCraft/i);
    assert.match(partText(clientParts, 'word/document.xml'), /w:author="r\.pr\. Anna Nowak"/);
    assert.match(partText(clientParts, 'word/comments.xml'), /w:author="r\.pr\. Anna Nowak"/);
    assert.match(partText(clientParts, 'word/people.xml'), /w15:author="r\.pr\. Anna Nowak"/);
    assert.match(partText(clientParts, 'docProps/core.xml'), /<cp:lastModifiedBy>r\.pr\. Anna Nowak<\/cp:lastModifiedBy>/);
  });

  test(`[${engine}] R-WC5 detects and resolves lawyer name variant ("Anna Nowak" vs "r.pr. Anna Nowak")`, async (t) => {
    const bytes = await buildSyntheticAliasDocx({
      author: 'Anna Nowak',
      initials: 'AN',
      insertedText: 'doprecyzowanie terminu płatności',
      commentText: 'Uwaga bez tytułu zawodowego.',
      application: 'WordCraft',
      lastModifiedBy: 'Anna Nowak',
      creator: 'Anna Nowak',
    });

    const c = await openCase(engine, 'umowa-wariant-nazwiska', LAWYER_ANNA, bytes);
    t.after(c.cleanup);

    // 1. Without confirmation: clean export stays blocked AND names the variant alias.
    let cleanError: Error | undefined;
    try {
      await c.hub.exportForClient(c.docId, 'clean', LAWYER_ANNA);
    } catch (err) {
      cleanError = err as Error;
    }
    assert.ok(cleanError, 'clean export must stay blocked without alias confirmation');
    assert.match(cleanError.message, /Anna Nowak/);
    assert.match(cleanError.message, /alias/i, `clean export refusal must mention alias, got: ${cleanError.message}`);

    // 2. Detected as name_variant at open.
    const before = (await inspect(c)) as unknown as SnapshotWithAliases;
    assert.ok(
      Array.isArray(before.authorAliasWarnings) && before.authorAliasWarnings.length === 1,
      `expected authorAliasWarnings for "Anna Nowak", got ${JSON.stringify(before.authorAliasWarnings)}`,
    );
    assert.equal(before.authorAliasWarnings[0].alias, 'Anna Nowak');
    assert.equal(before.authorAliasWarnings[0].kind, 'name_variant');

    // 3. After confirmation: .klient.docx rewrites "Anna Nowak" to "r.pr. Anna Nowak", and .final.docx succeeds.
    const hubWithAlias = c.hub as unknown as HubWithAliasAction;
    assert.equal(typeof hubWithAlias.setAuthorAlias, 'function');
    await hubWithAlias.setAuthorAlias!(c.docId, 'Anna Nowak', true);

    const clientOut = await c.hub.exportForClient(c.docId, 'redline', LAWYER_ANNA);
    const clientParts = await loadParts(fs.readFileSync(clientOut.outputPath));
    assert.match(partText(clientParts, 'word/document.xml'), /w:author="r\.pr\. Anna Nowak"/);
    assert.doesNotMatch(partText(clientParts, 'word/document.xml'), /w:author="Anna Nowak"/);
    assert.match(partText(clientParts, 'word/comments.xml'), /w:author="r\.pr\. Anna Nowak"/);
    assert.doesNotMatch(partText(clientParts, 'word/comments.xml'), /w:author="Anna Nowak"/);
    assert.match(partText(clientParts, 'word/people.xml'), /w15:author="r\.pr\. Anna Nowak"/);
    assert.doesNotMatch(partText(clientParts, 'word/people.xml'), /w15:author="Anna Nowak"/);
    assert.match(partText(clientParts, 'docProps/core.xml'), /<cp:lastModifiedBy>r\.pr\. Anna Nowak<\/cp:lastModifiedBy>/);

    const finalOut = await c.hub.exportForClient(c.docId, 'clean', LAWYER_ANNA);
    const finalParts = await loadParts(fs.readFileSync(finalOut.outputPath));
    assert.match(partText(finalParts, 'word/document.xml'), /doprecyzowanie terminu płatności/);
    assert.doesNotMatch(partText(finalParts, 'docProps/app.xml'), /WordCraft/i);
  });

  test(`[${engine}] R-WC5 persists confirmedAuthorAliases in sidecar across reopen and revoking restores fail-closed block`, async (t) => {
    const bytes = await buildSyntheticAliasDocx({
      author: 'WordCraft User',
      initials: 'WU',
      insertedText: 'zapis z potwierdzonym aliasem',
      commentText: 'Komentarz pod aliasem.',
      application: 'WordCraft',
      lastModifiedBy: 'WordCraft User',
      creator: 'WordCraft User',
    });

    const c = await openCase(engine, 'umowa-alias-persist', LAWYER_ANNA, bytes);
    t.after(c.cleanup);

    await c.hub.setAuthorAlias(c.docId, 'WordCraft User', true);

    const sessionPath = c.workingPath.replace(/\.asystent\.docx$/, '.asystent.session.json');
    const savedSidecar = JSON.parse(fs.readFileSync(sessionPath, 'utf8')) as {
      confirmedAuthorAliases?: string[];
    };
    assert.deepEqual(savedSidecar.confirmedAuthorAliases, ['WordCraft User']);

    // Reopen in a fresh hub: confirmed alias persists without re-warning, clean export succeeds.
    const reopened = await reopenCase(c, LAWYER_ANNA);
    const inspected = (await inspect(reopened)) as unknown as SnapshotWithAliases;
    assert.equal(inspected.authorAliasWarnings, undefined);
    assert.deepEqual(inspected.confirmedAuthorAliases, ['WordCraft User']);

    const finalOut = await reopened.hub.exportForClient(reopened.docId, 'clean', LAWYER_ANNA);
    const finalBytes = fs.readFileSync(finalOut.outputPath);
    assert.deepEqual(await checkPackage(finalBytes), []);

    const clientOut = await reopened.hub.exportForClient(reopened.docId, 'redline', LAWYER_ANNA);
    const clientBytes = fs.readFileSync(clientOut.outputPath);
    assert.deepEqual(await checkPackage(clientBytes), []);

    // Revoking restores fail-closed block and removes confirmedAuthorAliases from sidecar.
    await reopened.hub.setAuthorAlias(reopened.docId, 'WordCraft User', false);
    const afterRevoke = (await inspect(reopened)) as unknown as SnapshotWithAliases;
    assert.equal(afterRevoke.authorAliasWarnings?.[0]?.alias, 'WordCraft User');
    assert.equal(afterRevoke.confirmedAuthorAliases, undefined);
    const revokedSidecar = JSON.parse(fs.readFileSync(sessionPath, 'utf8')) as Record<string, unknown>;
    assert.equal('confirmedAuthorAliases' in revokedSidecar, false);
    await assert.rejects(
      () => reopened.hub.exportForClient(reopened.docId, 'clean', LAWYER_ANNA, { overwrite: true }),
      /WordCraft User/,
    );
  });

  test(`[${engine}] R-WC5 keeps genuinely different opposing-party authors blocked and untouched when confirming own alias`, async (t) => {
    const bytes = await buildSyntheticAliasDocx({
      author: 'WordCraft User',
      initials: 'WU',
      insertedText: 'własna zmiana prawnika',
      commentText: 'Własna uwaga prawnika.',
      extraForeignAuthor: 'mec. Piotr Wiśniewski',
      extraForeignText: 'zmiana kontrahenta nie do ruszenia',
      application: 'WordCraft',
      lastModifiedBy: 'WordCraft User',
      creator: 'WordCraft User',
    });

    const c = await openCase(engine, 'umowa-obcy-autor', LAWYER_ANNA, bytes);
    t.after(c.cleanup);

    // Only "WordCraft User" is flagged — never "mec. Piotr Wiśniewski".
    const before = (await inspect(c)) as unknown as SnapshotWithAliases;
    assert.deepEqual(before.authorAliasWarnings?.map((w) => w.alias), ['WordCraft User']);

    // Confirm "WordCraft User".
    await c.hub.setAuthorAlias(c.docId, 'WordCraft User', true);

    // Clean export MUST STILL BE BLOCKED by "mec. Piotr Wiśniewski", with NO alias hint.
    let cleanError: Error | undefined;
    try {
      await c.hub.exportForClient(c.docId, 'clean', LAWYER_ANNA);
    } catch (err) {
      cleanError = err as Error;
    }
    assert.ok(cleanError, 'clean export must stay blocked by genuine opposing-party author');
    assert.match(cleanError.message, /mec\. Piotr Wiśniewski/);
    assert.doesNotMatch(cleanError.message, /WordCraft User/);
    assert.doesNotMatch(cleanError.message, /alias/i);

    // .klient.docx rewrites "WordCraft User" -> "r.pr. Anna Nowak", but preserves "mec. Piotr Wiśniewski" verbatim!
    const clientOut = await c.hub.exportForClient(c.docId, 'redline', LAWYER_ANNA);
    const clientParts = await loadParts(fs.readFileSync(clientOut.outputPath));
    assert.match(partText(clientParts, 'word/document.xml'), /w:author="r\.pr\. Anna Nowak"/);
    assert.match(partText(clientParts, 'word/document.xml'), /w:author="mec\. Piotr Wiśniewski"/);
    assert.doesNotMatch(partText(clientParts, 'word/document.xml'), /WordCraft User/);
    assert.match(partText(clientParts, 'word/people.xml'), /w15:author="mec\. Piotr Wiśniewski"/);
    assert.doesNotMatch(partText(clientParts, 'word/people.xml'), /WordCraft User/);
  });

  test(`[${engine}] R-WC5 detects "Author" default alias and Polish diacritics variant ("Lukasz Zolc" vs "r.pr. Łukasz Żółć") and unblocks PDF export`, async (t) => {
    const authorBytes = await buildSyntheticAliasDocx({
      author: 'Author',
      initials: 'AU',
      insertedText: 'poprawka pod domyślnym Author',
      commentText: 'Komentarz domyślny.',
      application: 'WordCraft',
      lastModifiedBy: 'WordCraft User',
      creator: 'Author',
    });
    const c1 = await openCase(engine, 'umowa-default-author', LAWYER_ANNA, authorBytes);
    t.after(c1.cleanup);

    const openMcp = (await c1.hub.executeMcpTool('open_document', { filePath: c1.fileName })) as {
      authorAliasWarnings?: Array<{ alias: string; kind: string }>;
    };
    assert.equal(openMcp.authorAliasWarnings?.[0]?.alias, 'Author');
    assert.equal(openMcp.authorAliasWarnings?.[0]?.kind, 'default_alias');

    const pdfBlocked = await c1.hub.exportPdf(c1.docId, LAWYER_ANNA);
    assert.equal(pdfBlocked.ok, false);
    assert.equal(pdfBlocked.code, 'clean_export_blocked');
    assert.match(pdfBlocked.reason, /Author/);
    assert.match(pdfBlocked.reason, /alias/i);

    await c1.hub.setAuthorAlias(c1.docId, 'Author', true);
    const finalAuthorOut = await c1.hub.exportForClient(c1.docId, 'clean', LAWYER_ANNA);
    const finalAuthorParts = await loadParts(fs.readFileSync(finalAuthorOut.outputPath));
    assert.match(partText(finalAuthorParts, 'word/document.xml'), /poprawka pod domyślnym Author/);
    assert.doesNotMatch(partText(finalAuthorParts, 'docProps/app.xml'), /WordCraft/i);
    assert.doesNotMatch(partText(finalAuthorParts, 'docProps/core.xml'), /WordCraft User/i);

    // Diacritics + title variant: "Lukasz Zolc" vs "r.pr. Łukasz Żółć"
    const lawyerLukasz = 'r.pr. Łukasz Żółć';
    const lukaszBytes = await buildSyntheticAliasDocx({
      author: 'Lukasz Zolc',
      initials: 'LZ',
      insertedText: 'klauzula bez polskich znaków w autorze',
      commentText: 'Uwaga bez diakrytyków.',
      application: 'WordCraft',
      lastModifiedBy: 'Lukasz Zolc',
      creator: 'Lukasz Zolc',
    });
    const c2 = await openCase(engine, 'umowa-diakrytyki', lawyerLukasz, lukaszBytes);
    t.after(c2.cleanup);
    const snap2 = (await inspect(c2)) as unknown as SnapshotWithAliases;
    assert.equal(snap2.authorAliasWarnings?.[0]?.alias, 'Lukasz Zolc');
    assert.equal(snap2.authorAliasWarnings?.[0]?.kind, 'name_variant');

    await c2.hub.setAuthorAlias(c2.docId, 'Lukasz Zolc', true);
    const klientLukasz = await c2.hub.exportForClient(c2.docId, 'redline', lawyerLukasz);
    const klientLukaszParts = await loadParts(fs.readFileSync(klientLukasz.outputPath));
    assert.match(partText(klientLukaszParts, 'word/document.xml'), /w:author="r\.pr\. Łukasz Żółć"/);
    assert.doesNotMatch(partText(klientLukaszParts, 'word/document.xml'), /w:author="Lukasz Zolc"/);
  });
}

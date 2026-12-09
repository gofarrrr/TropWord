/**
 * R7a: a check that never fails proves nothing. The base package below is valid; every test breaks it in exactly one way
 * and requires the finding that names that way (and no other finding, so one breakage is not blamed on another check).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { checkPackage, newFindings, resolveTarget, sourceOfRels, type Finding } from './ooxml-integrity';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
const CEX = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const root = (tag: string, body: string, extra = ''): string => `${XML}<w:${tag} xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="${W14}" xmlns:w15="${W15}" xmlns:mc="${MC}" mc:Ignorable="w14 w15"${extra}>${body}</w:${tag}>`;

const PARTS: Record<string, string> = {
  '[Content_Types].xml': `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>` +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  '_rels/.rels': `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  'word/_rels/document.xml.rels': `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="${R}/comments" Target="comments.xml"/><Relationship Id="rId2" Type="${R}/footnotes" Target="footnotes.xml"/>` +
    `<Relationship Id="rId3" Type="${R}/commentsExtended" Target="commentsExtended.xml"/><Relationship Id="rId4" Type="${R}/image" Target="media/a.png"/>` +
    `<Relationship Id="rId5" Type="${R}/hyperlink" Target="https://example.test/" TargetMode="External"/></Relationships>`,
  'word/document.xml': root('document',
    '<w:body>' +
    '<w:p w14:paraId="00000001" w14:textId="77777777"><w:bookmarkStart w:id="0" w:name="a"/><w:commentRangeStart w:id="0"/><w:r><w:t>Tekst</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:bookmarkEnd w:id="0"/></w:p>' +
    '<w:p w14:paraId="00000002"><w:ins w:id="10" w:author="Jan Kowalski" w:date="2026-01-01T00:00:00Z"><w:r><w:t>dodane</w:t></w:r></w:ins><w:del w:id="11" w:author="Jan Kowalski" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>usuniete</w:delText></w:r></w:del>' +
    '<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="5" name="Obraz"/></wp:inline></w:drawing></w:r><w:r r:id="rId4"/></w:p>' +
    '<w:sdt><w:sdtPr><w:id w:val="77"/></w:sdtPr><w:sdtContent><w:p w14:paraId="00000003"/></w:sdtContent></w:sdt></w:body>'),
  'word/comments.xml': root('comments', '<w:comment w:id="0" w:author="Prawnik" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="0A000001"><w:r><w:t>Uwaga</w:t></w:r></w:p></w:comment>'),
  'word/commentsExtended.xml': `${XML}<w15:commentsEx xmlns:w15="${W15}"><w15:commentEx w15:paraId="0A000001" w15:done="0"/></w15:commentsEx>`,
  'word/footnotes.xml': root('footnotes',
    '<w:footnote w:type="separator" w:id="-1"><w:p/></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p/></w:footnote>' +
    '<w:footnote w:id="1"><w:p w14:paraId="0B000001"><w:r><w:t>Przypis</w:t></w:r></w:p></w:footnote>'),
  'word/media/a.png': 'PNG',
};

async function pack(mutate?: (parts: Record<string, string | null>) => void): Promise<Uint8Array> {
  const parts: Record<string, string | null> = { ...PARTS };
  mutate?.(parts);
  const zip = new JSZip();
  for (const [name, content] of Object.entries(parts)) if (content !== null) zip.file(name, content);
  return zip.generateAsync({ type: 'uint8array' });
}

const codes = (findings: Finding[]): string[] => findings.map((finding) => finding.code).sort();

async function broken(mutate: (parts: Record<string, string | null>) => void): Promise<string[]> {
  return codes(await checkPackage(await pack(mutate)));
}

const replace = (parts: Record<string, string | null>, name: string, from: string, to: string): void => {
  const text = parts[name]!;
  assert.ok(text.includes(from), `the base part ${name} contains ${from}`);
  parts[name] = text.replace(from, to);
};

test('the base package is valid: no finding at all', async () => {
  assert.deepEqual(await checkPackage(await pack()), []);
});

test('wellformed: a part cut in the middle, an undeclared prefix, an unreadable archive', async () => {
  // (the part that cannot be read has no references any more, so the dangling-reference findings follow from it)
  assert.ok((await broken((p) => { p['word/document.xml'] = p['word/document.xml']!.slice(0, -40); })).includes('xml-not-well-formed'));
  assert.ok((await broken((p) => replace(p, 'word/document.xml', '<w:t>Tekst', '<x:t>Tekst'))).includes('xml-not-well-formed'));
  assert.deepEqual(codes(await checkPackage(new TextEncoder().encode('to nie jest zip'))), ['zip-unreadable']);
});

test('relationships: a missing target, a duplicate Id, an unresolved r:id, a part without .rels', async () => {
  assert.deepEqual(await broken((p) => { p['word/comments.xml'] = null; p['word/commentsExtended.xml'] = null; }).then((c) => c.filter((code) => code === 'relationship-target-missing')), ['relationship-target-missing', 'relationship-target-missing']);
  assert.ok((await broken((p) => replace(p, 'word/_rels/document.xml.rels', 'Id="rId2"', 'Id="rId1"'))).includes('relationship-id-duplicate'));
  assert.ok((await broken((p) => replace(p, 'word/document.xml', 'r:id="rId4"', 'r:id="rId99"'))).includes('relationship-reference-unresolved'));
  assert.ok((await broken((p) => { p['word/_rels/document.xml.rels'] = null; })).includes('relationship-reference-unresolved'));
});

test('content-types: a part without a type, an Override that names nothing', async () => {
  assert.deepEqual(await broken((p) => { p['word/data.bin'] = 'x'; }), ['part-without-content-type']);
  assert.deepEqual(await broken((p) => replace(p, '[Content_Types].xml', '/word/document.xml', '/word/document2.xml')), ['override-without-part']);
  assert.deepEqual(await broken((p) => { p['[Content_Types].xml'] = null; }), ['content-types-missing']);
});

test('ids: duplicates and out-of-range values', async () => {
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', 'w:id="11"', 'w:id="10"')), ['revision-id-duplicate']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', 'w14:paraId="00000002"', 'w14:paraId="00000001"')), ['paraid-duplicate']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', 'w14:paraId="00000002"', 'w14:paraId="80000002"')), ['paraid-out-of-range']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', 'w14:paraId="00000002"', 'w14:paraId="0000002"')), ['paraid-malformed']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', 'w14:textId="77777777"', 'w14:textId="FFFFFFFF"')), ['textid-out-of-range']);
  // a paraId shared by a body paragraph and a comment paragraph (Docxodus: package-unique, not part-unique)
  assert.deepEqual(await broken((p) => replace(p, 'word/comments.xml', 'w14:paraId="0A000001"', 'w14:paraId="00000003"')).then((c) => c.filter((code) => code === 'paraid-duplicate')), ['paraid-duplicate']);
  assert.ok((await broken((p) => { p['word/document.xml'] = p['word/document.xml']!.replace('<w:bookmarkStart w:id="0" w:name="a"/>', '<w:bookmarkStart w:id="0" w:name="a"/><w:bookmarkStart w:id="0" w:name="b"/>'); })).includes('bookmark-id-duplicate'));
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:id w:val="77"/>', '<w:id w:val="77"/></w:sdtPr><w:sdtContent/></w:sdt><w:sdt><w:sdtPr><w:id w:val="77"/>')), ['sdt-id-duplicate']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '</w:body>', '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="5" name="Drugi"/></wp:inline></w:drawing></w:r></w:p></w:body>')), ['docpr-id-duplicate']);
  assert.deepEqual(await broken((p) => replace(p, 'word/footnotes.xml', '</w:footnotes>', '<w:footnote w:id="1"><w:p/></w:footnote></w:footnotes>')), ['note-id-duplicate']);
  assert.deepEqual(await broken((p) => { p['word/comments.xml'] = p['word/comments.xml']!.replace('</w:comments>', '<w:comment w:id="0" w:author="x"><w:p/></w:comment></w:comments>'); }).then((c) => c.filter((code) => code === 'comment-id-duplicate')), ['comment-id-duplicate']);
});

test('ids: durableId is unique and below 7FFFFFFF in commentsIds', async () => {
  const ids = (a: string, b = ''): string => `${XML}<w16cid:commentsIds xmlns:w16cid="${CID}"><w16cid:commentId w16cid:paraId="0A000001" w16cid:durableId="${a}"/>${b}</w16cid:commentsIds>`;
  const withIds = (parts: Record<string, string | null>, content: string): void => {
    parts['word/commentsIds.xml'] = content;
    parts['word/_rels/document.xml.rels'] = parts['word/_rels/document.xml.rels']!.replace('</Relationships>', `<Relationship Id="rId6" Type="${R}/x" Target="commentsIds.xml"/></Relationships>`);
  };
  assert.deepEqual(await broken((p) => withIds(p, ids('1B1B1B01'))), []);
  assert.deepEqual(await broken((p) => withIds(p, ids('80000001'))), ['durableid-out-of-range']);
  assert.deepEqual(await broken((p) => withIds(p, ids('1B1B1B01', '<w16cid:commentId w16cid:paraId="0A000001" w16cid:durableId="1B1B1B01"/>'))), ['durableid-duplicate']);
  assert.deepEqual(await broken((p) => withIds(p, ids('1B1B1B01').replace('0A000001', '0A0000FF'))), ['threading-paraid-unresolved']);
  const extensible = (id: string): string => `${XML}<w16cex:commentsExtensible xmlns:w16cex="${CEX}"><w16cex:commentExtensible w16cex:durableId="${id}" w16cex:dateUtc="2026-01-01T00:00:00Z"/></w16cex:commentsExtensible>`;
  const withExtensible = (parts: Record<string, string | null>, id: string): void => {
    withIds(parts, ids('1B1B1B01'));
    parts['word/commentsExtensible.xml'] = extensible(id);
    parts['word/_rels/document.xml.rels'] = parts['word/_rels/document.xml.rels']!.replace('</Relationships>', `<Relationship Id="rId7" Type="${R}/y" Target="commentsExtensible.xml"/></Relationships>`);
  };
  assert.deepEqual(await broken((p) => withExtensible(p, '1B1B1B01')), []);
  assert.deepEqual(await broken((p) => withExtensible(p, '1B1B1B02')), ['threading-durableid-unresolved']);
});

test('references: comments and notes resolve both ways, threading names comment paragraphs, bookmarks close', async () => {
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:commentReference w:id="0"/>', '<w:commentReference w:id="7"/>')).then((c) => c.filter((code) => code !== 'comment-without-reference')), ['comment-reference-dangling']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:r><w:commentReference w:id="0"/></w:r>', '')), ['comment-without-reference']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:commentRangeEnd w:id="0"/>', '')), ['comment-range-without-end']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:commentRangeStart w:id="0"/>', '')), ['comment-range-without-start']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:footnoteReference w:id="1"/>', '<w:footnoteReference w:id="9"/>')).then((c) => c.sort()), ['note-reference-dangling', 'note-without-reference']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:r><w:footnoteReference w:id="1"/></w:r>', '')), ['note-without-reference']);
  assert.deepEqual(await broken((p) => replace(p, 'word/commentsExtended.xml', 'w15:paraId="0A000001"', 'w15:paraId="0A0000EE"')), ['threading-paraid-unresolved']);
  assert.deepEqual(await broken((p) => replace(p, 'word/commentsExtended.xml', 'w15:done="0"', 'w15:paraIdParent="0A0000EE" w15:done="0"')), ['threading-paraid-unresolved']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:bookmarkEnd w:id="0"/>', '')), ['bookmark-start-without-end']);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:bookmarkStart w:id="0" w:name="a"/>', '')), ['bookmark-end-without-start']);
});

test('namespaces: mc:Ignorable prefixes declared on the root, extension namespaces covered, Requires resolved', async () => {
  // the prefix is listed but declared only on a child (the p3: trap of Docxodus)
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', ' mc:Ignorable="w14 w15"', ' mc:Ignorable="w14 w15 w16cid"')), ['ignorable-prefix-not-declared-on-root']);
  // w14 declared but not listed as ignorable: w14:paraId then breaks consumers that do not know w14
  assert.ok((await broken((p) => replace(p, 'word/document.xml', ' mc:Ignorable="w14 w15"', ' mc:Ignorable="w15"'))).includes('extension-attribute-not-ignorable'));
  // an extension attribute under an invented prefix declared on a child
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:ins w:id="10"', `<w:ins xmlns:p3="http://schemas.microsoft.com/office/word/2016/wordml/cid" p3:durableId="1" w:id="10"`)), ['extension-attribute-not-ignorable']);
  // an extension attribute is fine when mc:Choice Requires it
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:r><w:t>dodane</w:t></w:r>', `<mc:AlternateContent><mc:Choice Requires="p3" xmlns:p3="${CID}"><w:r p3:durableId="1"><w:t>dodane</w:t></w:r></mc:Choice><mc:Fallback><w:r><w:t>dodane</w:t></w:r></mc:Fallback></mc:AlternateContent>`)), []);
  assert.deepEqual(await broken((p) => replace(p, 'word/document.xml', '<w:r><w:t>dodane</w:t></w:r>', '<mc:AlternateContent><mc:Choice Requires="w99"><w:r><w:t>dodane</w:t></w:r></mc:Choice></mc:AlternateContent>')), ['choice-requires-unresolved']);
});

test('newFindings: only what the output has and the original did not', async () => {
  const original = await checkPackage(await pack((p) => replace(p, 'word/document.xml', 'w:id="11"', 'w:id="10"')));
  const same = await checkPackage(await pack((p) => replace(p, 'word/document.xml', 'w:id="11"', 'w:id="10"')));
  const worse = await checkPackage(await pack((p) => { replace(p, 'word/document.xml', 'w:id="11"', 'w:id="10"'); replace(p, 'word/document.xml', 'w14:paraId="00000002"', 'w14:paraId="00000001"'); }));
  assert.deepEqual(newFindings(original, same), []);
  assert.deepEqual(codes(newFindings(original, worse)), ['paraid-duplicate']);
});

test('path helpers', () => {
  assert.equal(resolveTarget('word/document.xml', 'media/a.png'), 'word/media/a.png');
  assert.equal(resolveTarget('word/document.xml', '../customXml/item1.xml'), 'customXml/item1.xml');
  assert.equal(resolveTarget('word/document.xml', '/docProps/app.xml'), 'docProps/app.xml');
  assert.equal(sourceOfRels('word/_rels/document.xml.rels'), 'word/document.xml');
  assert.equal(sourceOfRels('_rels/.rels'), '');
});

test('every real Word fixture of R7a passes all checks except the known quirks recorded here', async () => {
  const dir = path.join(import.meta.dirname, '..', 'fixtures', 'word');
  const known: Record<string, string[]> = {
    // Word keeps a [trash] folder entry in packages that went through a repair of its own; no relationship points at it.
    'regulamin-pracy-kprm.docx': ['part-without-content-type'],
  };
  for (const file of fs.readdirSync(dir).filter((name) => name.endsWith('.docx'))) {
    assert.deepEqual(codes(await checkPackage(fs.readFileSync(path.join(dir, file)))), known[file] ?? [], file);
  }
});

/** R7a-B5: a header the base package does not have, reached from document.xml. */
function withHeader(p: Record<string, string | null>, headerBody: string): void {
  p['word/header1.xml'] = root('hdr', headerBody);
  replace(p, '[Content_Types].xml', '</Types>', '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>');
  replace(p, 'word/_rels/document.xml.rels', '</Relationships>', `<Relationship Id="rId6" Type="${R}/header" Target="header1.xml"/></Relationships>`);
}

test('R7a-B5 a comment range starts and ends in the same story: a start in the body and an end in a header is no range', async () => {
  assert.deepEqual(await broken((p) => withHeader(p, '<w:p><w:r><w:t>Nagłówek</w:t></w:r></w:p>')), [], 'the base with a header is valid');
  const split = await broken((p) => {
    withHeader(p, '<w:p><w:commentRangeEnd w:id="0"/></w:p>');
    replace(p, 'word/document.xml', '<w:commentRangeEnd w:id="0"/>', '');
  });
  assert.deepEqual(split, ['comment-range-without-end', 'comment-range-without-start']);
  // a whole range in the header does not make up for the body start without an end
  const both = await broken((p) => {
    withHeader(p, '<w:p><w:commentRangeStart w:id="0"/><w:commentRangeEnd w:id="0"/></w:p>');
    replace(p, 'word/document.xml', '<w:commentRangeEnd w:id="0"/>', '');
  });
  assert.deepEqual(both, ['comment-range-without-end']);
});

test('R7a-B5 newFindings compares counts: a third bookmark with an id that was already duplicated is new', async () => {
  const twice = (p: Record<string, string | null>): void => replace(p, 'word/document.xml', '<w:bookmarkEnd w:id="0"/></w:p>', '<w:bookmarkEnd w:id="0"/><w:bookmarkStart w:id="0" w:name="b"/><w:bookmarkEnd w:id="0"/></w:p>');
  const thrice = (p: Record<string, string | null>): void => replace(p, 'word/document.xml', '<w:bookmarkEnd w:id="0"/></w:p>', '<w:bookmarkEnd w:id="0"/><w:bookmarkStart w:id="0" w:name="b"/><w:bookmarkEnd w:id="0"/><w:bookmarkStart w:id="0" w:name="c"/><w:bookmarkEnd w:id="0"/></w:p>');
  const original = await checkPackage(await pack(twice));
  assert.deepEqual(codes(original), ['bookmark-id-duplicate'], 'the original has one duplicate id');
  assert.deepEqual(newFindings(original, await checkPackage(await pack(twice))), [], 'nothing changed: nothing new');
  assert.deepEqual(codes(newFindings(original, await checkPackage(await pack(thrice)))), ['bookmark-id-duplicate'], 'a third bookmark with that id is a new finding');
  // the same for a duplicate reported by another check (comment ids)
  const comment = (paraId: string) => `<w:comment w:id="0" w:author="Prawnik" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="${paraId}"/></w:comment>`;
  const comments2 = (p: Record<string, string | null>): void => replace(p, 'word/comments.xml', '</w:comments>', `${comment('0A000002')}</w:comments>`);
  const comments3 = (p: Record<string, string | null>): void => replace(p, 'word/comments.xml', '</w:comments>', `${comment('0A000002')}${comment('0A000003')}</w:comments>`);
  const base2 = await checkPackage(await pack(comments2));
  assert.ok(newFindings(base2, await checkPackage(await pack(comments3))).some((finding) => finding.code === 'comment-id-duplicate'));
});

test('R7a-C2 the encoding an XML part declares is the encoding of its bytes', async () => {
  const withPart = async (name: string, content: Uint8Array): Promise<string[]> => {
    const zip = await JSZip.loadAsync(await pack());
    zip.file(name, content);
    return codes(await checkPackage(await zip.generateAsync({ type: 'uint8array' })));
  };
  const item = (declaration: string) => `<?xml version="1.0" encoding="${declaration}"?><a>zażółć</a>`;
  const utf8 = (text: string) => new TextEncoder().encode(text);
  const utf16le = (text: string, bom: boolean) => Buffer.concat([...(bom ? [Buffer.from([0xff, 0xfe])] : []), Buffer.from(text, 'utf16le')]);
  // consistent parts: no finding
  assert.deepEqual(await withPart('customXml/item1.xml', utf8(item('UTF-8'))), []);
  assert.deepEqual(await withPart('customXml/item1.xml', utf16le(item('utf-16'), true)), []);
  assert.deepEqual(await withPart('customXml/item1.xml', utf16le(item('UTF-16LE'), false)), []);
  assert.deepEqual(await withPart('customXml/item1.xml', utf8('<a/>')), [], 'no declaration, UTF-8');
  // UTF-8 bytes under a declaration of UTF-16 (what a rewrite of a UTF-16 part as a string leaves behind)
  assert.deepEqual(await withPart('customXml/item1.xml', utf8(item('UTF-16'))), ['encoding-declaration-mismatch']);
  // UTF-16 bytes under a declaration of UTF-8
  assert.deepEqual(await withPart('customXml/item1.xml', utf16le(item('UTF-8'), true)), ['encoding-declaration-mismatch']);
  // the wrong byte order for an explicit one
  assert.deepEqual(await withPart('customXml/item1.xml', utf16le(item('UTF-16BE'), true)), ['encoding-declaration-mismatch']);
});

// R7a-C known limits of the helper (crafted XML only). The assertions below say what SHOULD be found; the tests are
// marked todo because the helper does not find it yet. When one starts to pass, node reports it and the todo mark goes.
test('R7a-C known limit (B5): a comment range that starts in one footnote and ends in another is not a range', { todo: 'ranges are checked per part, not per footnote' }, async () => {
  const found = await broken((p) => {
    replace(p, 'word/document.xml', '<w:commentRangeStart w:id="0"/>', '');
    replace(p, 'word/document.xml', '<w:commentRangeEnd w:id="0"/>', '');
    replace(p, 'word/footnotes.xml', '<w:r><w:t>Przypis</w:t></w:r></w:p></w:footnote>', '<w:commentRangeStart w:id="0"/><w:r><w:t>Przypis</w:t></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p w14:paraId="0B000002"><w:commentRangeEnd w:id="0"/><w:r><w:footnoteReference w:id="2"/></w:r></w:p></w:footnote>');
  });
  assert.ok(found.includes('comment-range-without-end') || found.includes('comment-range-without-start'));
});

test('R7a-C known limit (B5): two starts of one comment id and a single end are not a range', { todo: 'ranges are compared as sets of ids, not counted' }, async () => {
  const found = await broken((p) => replace(p, 'word/document.xml', '<w:commentRangeStart w:id="0"/>', '<w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="0"/>'));
  assert.ok(found.some((code) => code.startsWith('comment-range')));
});

test('TC-13b checkPackage validates w:fldChar begin/separate/end balance (including nested fields)', async () => {
  const withField = async (fieldXml: string): Promise<string[]> =>
    codes(await checkPackage(await pack((p) => replace(p, 'word/document.xml', '</w:p>', `${fieldXml}</w:p>`))));

  // Balanced simple field (with and without separate) and nested IF/PAGE field: 0 findings
  assert.deepEqual(
    await withField('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'),
    [],
  );
  assert.deepEqual(
    await withField('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'),
    [],
  );
  assert.deepEqual(
    await withField(
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> IF </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' +
      '<w:r><w:instrText> = 1 "A" "B" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>A</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>',
    ),
    [],
  );

  // Unbalanced cases
  assert.deepEqual(
    await withField('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>'),
    ['field-begin-without-end'],
  );
  assert.deepEqual(
    await withField('<w:r><w:fldChar w:fldCharType="end"/></w:r>'),
    ['field-end-without-begin'],
  );
  assert.deepEqual(
    await withField('<w:r><w:fldChar w:fldCharType="separate"/></w:r>'),
    ['field-separate-without-begin'],
  );
  assert.deepEqual(
    await withField('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'),
    ['field-duplicate-separate'],
  );
});

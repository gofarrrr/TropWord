import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import {
  canonicalizeBlocks,
  canonicalizeXml,
  compareParts,
  diffCanonical,
  diffPackages,
  extractRawRevisionElements,
  listComments,
  listRevisions,
  nonTextInventory,
  replaceTextInBlocks,
  visibleParagraphTexts,
  type PackageParts,
} from './canon-xml';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const doc = (body: string, extraNs = '') => `<?xml version="1.0"?><w:document ${W} ${W14} ${extraNs}><w:body>${body}</w:body></w:document>`;
const enc = (xml: string) => new TextEncoder().encode(xml);

function same(a: string, b: string, opt = {}): boolean {
  return compareParts(doc(a), doc(b), opt).equal;
}

test('CX1 attribute order, namespace prefixes, rsid, paraId, textId and xml:space do not matter', () => {
  const a = `<w:p w:rsidR="00AA11" w14:paraId="0000AAAA" w14:textId="1111BBBB"><w:r w:rsidRPr="00BB22"><w:t xml:space="preserve">Tekst</w:t></w:r></w:p>`;
  const b = `<w:p w14:paraId="FFFF0001"><w:r><w:t>Tekst</w:t></w:r></w:p>`;
  assert.equal(same(a, b), true);
  const otherPrefix = `<?xml version="1.0"?><x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:body><x:p><x:r><x:t>Tekst</x:t></x:r></x:p></x:body></x:document>`;
  assert.equal(compareParts(doc(`<w:p><w:r><w:t>Tekst</w:t></w:r></w:p>`), otherPrefix).equal, true);
  const attrsA = `<w:p><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>`;
  const attrsB = `<w:p><w:pPr><w:ind w:hanging="360" w:left="720"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>`;
  assert.equal(same(attrsA, attrsB), true);
});

test('CX2 a different attribute value or text is a difference and the diff names the paragraph', () => {
  const a = `<w:p><w:r><w:t>Jeden</w:t></w:r></w:p><w:p><w:pPr><w:ind w:left="720"/></w:pPr><w:r><w:t>Dwa</w:t></w:r></w:p>`;
  const b = `<w:p><w:r><w:t>Jeden</w:t></w:r></w:p><w:p><w:pPr><w:ind w:left="721"/></w:pPr><w:r><w:t>Dwa</w:t></w:r></w:p>`;
  const result = compareParts(doc(a), doc(b));
  assert.equal(result.equal, false);
  assert.equal(result.diffs[0].where, '1:P.pPr');
  assert.equal(same(`<w:p><w:r><w:t>Jeden</w:t></w:r></w:p>`, `<w:p><w:r><w:t>Jedna</w:t></w:r></w:p>`), false);
});

test('CX3 adjacent runs with identical rPr merge, different rPr and property order are handled', () => {
  const split = `<w:p><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>Ala </w:t></w:r><w:r><w:rPr><w:i/><w:b/></w:rPr><w:t>ma </w:t></w:r><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>kota</w:t></w:r></w:p>`;
  const whole = `<w:p><w:r><w:rPr><w:i/><w:b/></w:rPr><w:t>Ala ma kota</w:t></w:r></w:p>`;
  assert.equal(same(split, whole), true);
  const differentFormat = `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Ala </w:t></w:r><w:r><w:t>ma kota</w:t></w:r></w:p>`;
  const flattened = `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Ala ma kota</w:t></w:r></w:p>`;
  assert.equal(same(differentFormat, flattened), false);
});

test('CX4 an empty rPr or pPr equals a missing one and empty runs are dropped', () => {
  const a = `<w:p><w:pPr><w:rPr/></w:pPr><w:r><w:rPr></w:rPr><w:t>X</w:t></w:r><w:r><w:t></w:t></w:r></w:p>`;
  const b = `<w:p><w:r><w:t>X</w:t></w:r></w:p>`;
  assert.equal(same(a, b), true);
});

test('CX5 non-text run children are separate ordered items and a lost one is detected', () => {
  const withNote = `<w:p><w:r><w:t>A</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:tab/><w:t>B</w:t></w:r></w:p>`;
  const lostNote = `<w:p><w:r><w:t>A</w:t></w:r><w:r><w:tab/><w:t>B</w:t></w:r></w:p>`;
  const reordered = `<w:p><w:r><w:t>A</w:t></w:r><w:r><w:tab/></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t>B</w:t></w:r></w:p>`;
  assert.equal(same(withNote, lostNote), false);
  assert.equal(same(withNote, reordered), false);
  assert.deepEqual(nonTextInventory(doc(withNote)), { 'w:footnoteReference': 1, 'w:tab': 1 });
});

test('CX6 revision ids, authors and dates are significant unless ids are ignored', () => {
  const a = `<w:p><w:ins w:id="5" w:author="Jan" w:date="2026-01-01T10:00:00Z"><w:r><w:t>X</w:t></w:r></w:ins></w:p>`;
  const otherId = a.replace('w:id="5"', 'w:id="6"');
  const otherAuthor = a.replace('Jan', 'Anna');
  assert.equal(same(a, a), true);
  assert.equal(same(a, otherId), false);
  assert.equal(same(a, otherId, { ignoreRevIds: true }), true);
  assert.equal(same(a, otherAuthor), false);
});

test('CX7 comment anchors can be ignored and mc:Ignorable is compared as a set', () => {
  const withMarks = `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>X</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`;
  const without = `<w:p><w:r><w:t>X</w:t></w:r></w:p>`;
  assert.equal(same(withMarks, without), false);
  assert.equal(same(withMarks, without, { ignoreComments: true }), true);
  const mcA = `<?xml version="1.0"?><w:document ${W} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15"><w:body/></w:document>`;
  const mcB = mcA.replace('"w14 w15"', '"w15  w14"');
  assert.equal(compareParts(mcA, mcB).equal, true);
  assert.equal(canonicalizeXml(mcA), canonicalizeXml(mcB));
});

test('CX8 views show the text before or after the revisions and diff reports struktura on size mismatch', () => {
  const body = `<w:p><w:r><w:t>Termin </w:t></w:r><w:del w:id="1" w:author="J" w:date="2026-01-01T10:00:00Z"><w:r><w:delText>14</w:delText></w:r></w:del><w:ins w:id="2" w:author="J" w:date="2026-01-01T10:00:00Z"><w:r><w:t>30</w:t></w:r></w:ins><w:r><w:t> dni</w:t></w:r></w:p>`;
  assert.deepEqual(visibleParagraphTexts(doc(body), 'after'), ['Termin 30 dni']);
  assert.deepEqual(visibleParagraphTexts(doc(body), 'before'), ['Termin 14 dni']);
  const longer = body + `<w:p><w:r><w:t>Nowy</w:t></w:r></w:p>`;
  const r = diffCanonical(canonicalizeBlocks(doc(body)), canonicalizeBlocks(doc(longer)));
  assert.equal(r.equal, false);
  assert.equal(r.diffs[0].where, 'struktura');
});

test('CX9 tables are compared structurally including cell properties', () => {
  const table = (width: string) => `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Komórka</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
  assert.equal(same(table('4500'), table('4500')), true);
  const r = compareParts(doc(table('4500')), doc(table('4600')));
  assert.equal(r.equal, false);
  assert.match(r.diffs[0].where, /r0c0\.tcPr/);
});

test('CX10 replaceTextInBlocks gives the expected state after accepting a text replacement', () => {
  const orig = canonicalizeBlocks(doc(`<w:p><w:r><w:t>Kara 10% wynagrodzenia</w:t></w:r></w:p>`));
  const expected = replaceTextInBlocks(orig, '10%', '20%');
  const actual = canonicalizeBlocks(doc(`<w:p><w:r><w:t>Kara </w:t></w:r><w:r><w:t>20%</w:t></w:r><w:r><w:t> wynagrodzenia</w:t></w:r></w:p>`));
  assert.equal(diffCanonical(expected, actual).equal, true);
  assert.throws(() => replaceTextInBlocks(orig, 'brak', 'x'), /nie znaleziono/);
});

test('CX11 non-document parts use the children of the root and rPr set semantics', () => {
  const comments = (author: string) => `<?xml version="1.0"?><w:comments ${W}><w:comment w:id="0" w:author="${author}"><w:p><w:r><w:t>Tekst</w:t></w:r></w:p></w:comment></w:comments>`;
  assert.equal(compareParts(comments('Jan'), comments('Jan')).equal, true);
  assert.equal(compareParts(comments('Jan'), comments('Anna')).equal, false);
});

test('CX12 package diff separates byte-level and canonical differences and lists missing parts', () => {
  const a: PackageParts = new Map([
    ['word/document.xml', enc(doc(`<w:p w14:paraId="0001"><w:r><w:t>X</w:t></w:r></w:p>`))],
    ['word/styles.xml', enc(`<w:styles ${W}/>`)],
    ['word/gone.xml', enc(`<w:x ${W}/>`)],
    ['word/media/a.png', new Uint8Array([1, 2, 3])],
  ]);
  const b: PackageParts = new Map([
    ['word/document.xml', enc(doc(`<w:p w14:paraId="0002"><w:r><w:t>X</w:t></w:r></w:p>`))],
    ['word/styles.xml', enc(`<w:styles ${W}><w:docDefaults/></w:styles>`)],
    ['word/new.xml', enc(`<w:x ${W}/>`)],
    ['word/media/a.png', new Uint8Array([1, 2, 3])],
  ]);
  const result = diffPackages(a, b);
  assert.deepEqual(result.missing, ['word/gone.xml']);
  assert.deepEqual(result.added, ['word/new.xml']);
  assert.deepEqual(result.byteDiff, ['word/document.xml', 'word/styles.xml']);
  assert.deepEqual(result.canonDiff, ['word/styles.xml']);
  assert.equal(result.same, 1);
});

test('CX13 revisions, comment threads and raw foreign revision bytes are read from a real LibreOffice fixture', async () => {
  const zip = await JSZip.loadAsync(fs.readFileSync(new URL('../../tests/fixtures/edytor/recenzja-lo.docx', import.meta.url)));
  const parts: PackageParts = new Map();
  for (const [name, entry] of Object.entries(zip.files)) if (!entry.dir) parts.set(name, await entry.async('uint8array'));
  const revisions = listRevisions(parts).filter((revision) => revision.author === 'Jan Kowalski');
  assert.equal(revisions.length, 3);
  assert.deepEqual(revisions.map((revision) => revision.kind).sort(), ['w:del', 'w:ins', 'w:ins']);
  const comments = listComments(parts);
  assert.equal(comments.length, 2);
  const reply = comments.find((comment) => comment.parent !== null);
  assert.ok(reply);
  assert.equal(reply.author, 'Jan Kowalski');
  assert.equal(comments.find((comment) => comment.id === reply.parent)?.author, 'Recenzent Testowy');
  assert.equal(comments[0].anchors.rangeStart, 1);
  const xml = new TextDecoder().decode(parts.get('word/document.xml'));
  const raw = extractRawRevisionElements(xml, 'Jan Kowalski');
  assert.equal(raw.length, 3);
  for (const element of raw) assert.ok(xml.includes(element), 'raw element is a verbatim substring');
  assert.equal(extractRawRevisionElements(xml, 'Nikt').length, 0);
});

test('CX14 canonical form of a fixture is stable and equals itself after a re-serialisation with another attribute order', async () => {
  const zip = await JSZip.loadAsync(fs.readFileSync(new URL('../../tests/fixtures/edytor/umowa-lo.docx', import.meta.url)));
  const xml = await zip.file('word/document.xml')!.async('string');
  const shuffled = xml.replace(/<w:ind ([^>]*?)\/>/g, (_m, attrs: string) => `<w:ind ${attrs.split(/\s+/).reverse().join(' ')}/>`);
  assert.equal(compareParts(xml, shuffled).equal, true);
  assert.equal(compareParts(xml, xml.replace('Kara umowna', 'Kara umowną')).equal, false);
});

test('CX15 footnotes and comments are compared per container with paragraph run merging (extension over canon.py)', () => {
  const notes = (body: string) => `<?xml version="1.0"?><w:footnotes ${W}><w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>${body}</w:p></w:footnote></w:footnotes>`;
  const whole = notes(`<w:r><w:t>Przypis syntetyczny.</w:t></w:r>`);
  const split = notes(`<w:r><w:t>Przypis </w:t></w:r><w:r><w:t>syntetyczny.</w:t></w:r>`);
  assert.equal(compareParts(whole, split).equal, true);
  const changed = notes(`<w:r><w:t>Przypis inny.</w:t></w:r>`);
  const result = compareParts(whole, changed);
  assert.equal(result.equal, false);
  assert.match(result.diffs[0].where, /^0\/0:P\.items$/);
  const comment = (text: string, author = 'Jan') => `<?xml version="1.0"?><w:comments ${W}><w:comment w:id="0" w:author="${author}"><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:comment></w:comments>`;
  assert.equal(compareParts(comment('A'), comment('A')).equal, true);
  assert.equal(compareParts(comment('A'), comment('A', 'Anna')).equal, false);
  assert.deepEqual(visibleParagraphTexts(whole), ['Przypis syntetyczny.']);
});

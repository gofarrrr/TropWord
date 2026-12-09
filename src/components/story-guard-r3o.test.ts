/**
 * R3o B5 (Sol's review of R3n): the window guard compared the comments of others and of the assistant as a multiset of
 * (author, text), so a save could swap the bodies of two assistant comments between their threads, or change an
 * assistant comment's date, and pass. Now every comment of another author or of the assistant is protected by identity
 * (w14:paraId), bound to its text, author, date, initials, anchor in the body and thread; the lawyer's own comments and
 * replies stay free. Synthetic fixture: tests/fixtures/edytor/recenzja-lo.docx plus two assistant comments built here.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { docxForeignPartChanges as guard } from './story-guard';

/** Set to { todo: '…' } to see the refusal tests as todo (they failed before the R3o-B5b fix). */
const REPRO: { todo?: string } = {};

const LAWYER = 'Jan Kowalski';

const fixture = fs.readFileSync(path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'recenzja-lo.docx'));

const assistantComment = (id: number, paraId: string, text: string, initials = 'A') =>
  `<w:comment w:id="${id}" w:author="Asystent" w:date="2026-12-04T10:00:00Z" w:initials="${initials}"><w:p w14:paraId="${paraId}"><w:r><w:annotationRef/></w:r><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;
const anchoredParagraph = (paraId: string, id: number, before: string, anchored: string, after: string) =>
  `<w:p w14:paraId="${paraId}"><w:r><w:t xml:space="preserve">${before}</w:t></w:r><w:commentRangeStart w:id="${id}"/><w:r><w:t>${anchored}</w:t></w:r><w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r><w:r><w:t xml:space="preserve">${after}</w:t></w:r></w:p>`;

/** recenzja-lo with two assistant comments (ids 10 and 11) on two new paragraphs at the start of the body. */
async function baseline(): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(fixture);
  const comments = await zip.file('word/comments.xml')!.async('string');
  zip.file('word/comments.xml', comments.replace('</w:comments>', `${assistantComment(10, '0A100000', 'Strategia: ustąpić przy 15%.')}${assistantComment(11, '0A200000', 'Ryzyko: brak limitu kary.')}</w:comments>`));
  const doc = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', doc.replace('<w:body>', `<w:body>${anchoredParagraph('0B100000', 10, 'Pierwszy akapit: ', 'kara umowna', ' jest płatna.')}${anchoredParagraph('0B200000', 11, 'Drugi akapit: ', 'limit odpowiedzialności', ' nie istnieje.')}`));
  const extended = await zip.file('word/commentsExtended.xml')!.async('string');
  zip.file('word/commentsExtended.xml', extended.replace('</w15:commentsEx>', '<w15:commentEx w15:paraId="0A100000" w15:done="0"/><w15:commentEx w15:paraId="0A200000" w15:done="0"/></w15:commentsEx>'));
  return zip.generateAsync({ type: 'arraybuffer' });
}

async function variant(base: ArrayBuffer, name: string, change: (xml: string) => string): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(base);
  const xml = await zip.file(name)!.async('string');
  const next = change(xml);
  assert.notEqual(next, xml, `${name} changed`);
  zip.file(name, next);
  return zip.generateAsync({ type: 'arraybuffer' });
}

const refused = (changed: string[] | null) => assert.ok(changed && changed.includes('word/comments.xml'), `the guard names word/comments.xml, got ${JSON.stringify(changed)}`);

test('R3o B5 the baseline with two assistant comments is unchanged: the guard passes', async () => {
  const base = await baseline();
  assert.deepEqual(await guard(base, base, LAWYER), []);
});

test('R3o B5 swapping the bodies of two assistant comments between their threads is refused', REPRO, async () => {
  const base = await baseline();
  const swapped = await variant(base, 'word/comments.xml', (xml) => xml
    .replace('Strategia: ustąpić przy 15%.', '@@A@@').replace('Ryzyko: brak limitu kary.', 'Strategia: ustąpić przy 15%.').replace('@@A@@', 'Ryzyko: brak limitu kary.'));
  refused(await guard(swapped, base, LAWYER));
});

test('R3o B5 a changed date of an assistant comment is refused', REPRO, async () => {
  const base = await baseline();
  refused(await guard(await variant(base, 'word/comments.xml', (xml) => xml.replace('w:date="2026-12-04T10:00:00Z"', 'w:date="2000-01-01T00:00:00Z"')), base, LAWYER));
});

test('R3o B5 changed initials of an assistant comment are refused', REPRO, async () => {
  const base = await baseline();
  refused(await guard(await variant(base, 'word/comments.xml', (xml) => xml.replace('w:initials="A"', 'w:initials="ZZ"')), base, LAWYER));
});

test('R3o B5 an assistant comment given another author, or the same name in another case, is refused', async () => {
  const base = await baseline();
  refused(await guard(await variant(base, 'word/comments.xml', (xml) => xml.replace(/w:author="Asystent"/, 'w:author="asystent"')), base, LAWYER));
  refused(await guard(await variant(base, 'word/comments.xml', (xml) => xml.replace(/w:author="Asystent"/, `w:author="${LAWYER}"`)), base, LAWYER));
});

test('R3o B5 an assistant comment moved to the other paragraph (its range and reference) is refused', REPRO, async () => {
  const base = await baseline();
  // The ranges swap: comment 10 now covers the second paragraph's text and comment 11 the first one's.
  const moved = await variant(base, 'word/document.xml', (xml) => xml.replace(/w:id="10"/g, 'w:id="@@"').replace(/w:id="11"/g, 'w:id="10"').replace(/w:id="@@"/g, 'w:id="11"'));
  refused(await guard(moved, base, LAWYER));
});

test('R3o B5 an assistant comment whose range was narrowed to other text is refused', REPRO, async () => {
  const base = await baseline();
  refused(await guard(await variant(base, 'word/document.xml', (xml) => xml.replace('<w:r><w:t>kara umowna</w:t></w:r><w:commentRangeEnd w:id="10"/>', '<w:r><w:t>kara</w:t></w:r><w:commentRangeEnd w:id="10"/><w:r><w:t xml:space="preserve"> umowna</w:t></w:r>')), base, LAWYER));
});

test('R3o B5 the paraIds of two assistant comments swapped (each text stays with its old paraId elsewhere) is refused', REPRO, async () => {
  const base = await baseline();
  refused(await guard(await variant(base, 'word/comments.xml', (xml) => xml.replace(/0A100000/g, '@@').replace(/0A200000/g, '0A100000').replace(/@@/g, '0A200000')), base, LAWYER));
});

test('R3o B5 an assistant comment removed from the body (range and reference) while the comment stays is refused', REPRO, async () => {
  const base = await baseline();
  refused(await guard(await variant(base, 'word/document.xml', (xml) => xml.replace('<w:r><w:commentReference w:id="10"/></w:r>', '')), base, LAWYER));
});

test('R3o B5 the lawyer still adds, edits and deletes their own comments and replies next to assistant comments', async () => {
  const base = await baseline();
  const added = await variant(base, 'word/comments.xml', (xml) => xml.replace('</w:comments>', `<w:comment w:id="20" w:author="${LAWYER}" w:date="2026-12-04T11:00:00Z" w:initials="JK"><w:p w14:paraId="0C100000"><w:r><w:annotationRef/></w:r><w:r><w:t>Moja odpowiedź.</w:t></w:r></w:p></w:comment></w:comments>`));
  const withReply = await variant(added, 'word/commentsExtended.xml', (xml) => xml.replace('</w15:commentsEx>', '<w15:commentEx w15:paraId="0C100000" w15:paraIdParent="0A100000"/></w15:commentsEx>'));
  assert.deepEqual(await guard(withReply, base, LAWYER), []);
  // Edited and then deleted by the lawyer (the fixture's own reply, w:id 1).
  assert.deepEqual(await guard(await variant(base, 'word/comments.xml', (xml) => xml.replace('uzgodniono z Zamawiającym', 'ustalono ustnie')), base, LAWYER), []);
  assert.deepEqual(await guard(await variant(base, 'word/comments.xml', (xml) => xml.replace(/<w:comment w:id="1"[\s\S]*?<\/w:comment>/, '')), base, LAWYER), []);
});

test('R3o B5 the lawyer types (tracked) inside the commented text of an assistant comment: the guard passes', async () => {
  const base = await baseline();
  const typed = await variant(base, 'word/document.xml', (xml) => xml.replace(
    '<w:r><w:t>kara umowna</w:t></w:r><w:commentRangeEnd w:id="10"/>',
    `<w:r><w:t>kara umowna</w:t></w:r><w:ins w:id="9001" w:author="${LAWYER}" w:date="2026-12-04T11:00:00Z"><w:r><w:t xml:space="preserve"> w pełnej wysokości</w:t></w:r></w:ins><w:commentRangeEnd w:id="10"/>`));
  assert.deepEqual(await guard(typed, base, LAWYER), []);
  // And a tracked deletion of the commented words: the words move to w:delText inside the range.
  const deleted = await variant(base, 'word/document.xml', (xml) => xml.replace(
    '<w:r><w:t>kara umowna</w:t></w:r>',
    `<w:del w:id="9002" w:author="${LAWYER}" w:date="2026-12-04T11:00:00Z"><w:r><w:delText>kara umowna</w:delText></w:r></w:del>`));
  assert.deepEqual(await guard(deleted, base, LAWYER), []);
});

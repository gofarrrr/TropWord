/**
 * R7a-B6: the content checks (g) and (h) must FAIL on a deliberately broken output. Each test builds a package, breaks it
 * in one way and requires the check to notice; the harmless rewrites (run split, attribute order, an own revision) must not.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { assistantTraces, foreignContent } from './word-output-checks';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const D1 = '2026-01-01T00:00:00Z';
const JAN = `w:author="Jan Kowalski" w:date="${D1}"`;

const document = (body: string, declaration = XML): string => `${declaration}<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`;
const comments = (...items: string[]): string => `${XML}<w:comments xmlns:w="${W}">${items.join('')}</w:comments>`;
const comment = (id: number, text: string, author = 'Jan Kowalski'): string =>
  `<w:comment w:id="${id}" w:author="${author}" w:date="${D1}"><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;

const BASE_BODY =
  `<w:p><w:ins w:id="1" ${JAN}><w:r><w:t>Dodane</w:t></w:r></w:ins><w:r><w:t>Przed </w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:t>Zakres</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t> po</w:t></w:r></w:p>` +
  `<w:p><w:del w:id="2" ${JAN}><w:r><w:delText>Usuniete</w:delText></w:r></w:del></w:p>`;

type Parts = Record<string, string | Uint8Array>;
async function pack(parts: Parts): Promise<Uint8Array> {
  const zip = new JSZip();
  for (const [name, content] of Object.entries(parts)) zip.file(name, content);
  return zip.generateAsync({ type: 'uint8array' });
}
const base = (over: Parts = {}): Promise<Uint8Array> => pack({ 'word/document.xml': document(BASE_BODY), 'word/comments.xml': comments(comment(0, 'Uwaga')), ...over });
const utf16 = (text: string, bom: boolean): Uint8Array => Buffer.concat([...(bom ? [Buffer.from([0xff, 0xfe])] : []), Buffer.from(text, 'utf16le')]);
const utf16be = (text: string): Uint8Array => Buffer.concat([Buffer.from([0xfe, 0xff]), Buffer.from(text, 'utf16le').swap16()]);

test('R7a-B6 (h) a package compares equal to itself, and to a harmless rewrite of itself', async () => {
  const before = await foreignContent(await base());
  assert.ok(before.revisions.length === 2 && before.comments.length === 1, 'the base has two foreign revisions and one foreign comment');
  const rewritten = document(
    `<w:p><w:ins ${JAN} w:id="1"><w:r><w:t>Dod</w:t></w:r><w:r><w:t>ane</w:t></w:r></w:ins><w:r><w:t>Prz</w:t></w:r><w:r><w:t>ed </w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:rPr/><w:t>Zakres</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t> po</w:t></w:r>` +
    `<w:ins w:id="9" w:author="Asystent" w:date="${D1}"><w:r><w:t>moje</w:t></w:r></w:ins></w:p>` +
    `<w:p><w:del ${JAN} w:id="2"><w:r><w:delText>Usuniete</w:delText></w:r></w:del></w:p>`,
  );
  assert.deepEqual(await foreignContent(await base({ 'word/document.xml': rewritten })), before);
});

test('R7a-B6 (h) the TEXT of a foreign tracked change is compared, not only its author and date', async () => {
  const before = await foreignContent(await base());
  const insertion = document(BASE_BODY.replace('<w:t>Dodane</w:t>', '<w:t>Zmienione</w:t>'));
  assert.notDeepEqual((await foreignContent(await base({ 'word/document.xml': insertion }))).revisions, before.revisions, 'an insertion with other text');
  const deletion = document(BASE_BODY.replace('<w:delText>Usuniete</w:delText>', '<w:delText>Zachowane</w:delText>'));
  assert.notDeepEqual((await foreignContent(await base({ 'word/document.xml': deletion }))).revisions, before.revisions, 'a deletion with other text');
});

test('R7a-B6 (h) the POSITION of a foreign comment (the text its range covers) is compared, not only its body', async () => {
  const before = await foreignContent(await base());
  const moved = document(BASE_BODY.replace('<w:commentRangeEnd w:id="0"/>', '').replace('<w:r><w:commentReference', '<w:r><w:t> po</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference').replace('<w:r><w:t> po</w:t></w:r></w:p>', '</w:p>'));
  assert.notDeepEqual((await foreignContent(await base({ 'word/document.xml': moved }))).comments, before.comments, 'the range now covers other text');
  const gone = document(BASE_BODY.replace('<w:commentRangeStart w:id="0"/>', '').replace('<w:commentRangeEnd w:id="0"/>', ''));
  assert.notDeepEqual((await foreignContent(await base({ 'word/document.xml': gone }))).comments, before.comments, 'the range markers are gone');
  const body = await foreignContent(await base({ 'word/comments.xml': comments(comment(0, 'Inna uwaga')) }));
  assert.notDeepEqual(body.comments, before.comments, 'the body changed');
});

test('R7a-B6 (h) the comment of the lawyer or the assistant is not foreign, but all of it is listed when nobody is own', async () => {
  const mixed = await base({
    'word/comments.xml': comments(comment(0, 'Uwaga'), comment(5, 'Moja uwaga', 'Asystent')),
    'word/document.xml': document(BASE_BODY + `<w:p><w:ins w:id="8" w:author="Asystent" w:date="${D1}"><w:r><w:t>moje</w:t></w:r></w:ins></w:p>`),
  });
  assert.deepEqual(await foreignContent(mixed), await foreignContent(await base()), 'the assistant is not foreign');
  const all = await foreignContent(mixed, []);
  assert.equal(all.revisions.length, 3, 'with nobody own, every revision is listed (the check "none left" of the final export)');
  assert.equal(all.comments.length, 2);
});

test('R7a-B6 (h) a part stored in UTF-16 is read as it is declared', async () => {
  const before = await foreignContent(await base());
  const asUtf16 = await base({ 'word/document.xml': utf16(document(BASE_BODY, XML.replace('UTF-8', 'UTF-16')), true), 'word/comments.xml': utf16(comments(comment(0, 'Uwaga')).replace('UTF-8', 'UTF-16'), false) });
  assert.deepEqual(await foreignContent(asUtf16), before, 'the same content in UTF-16 gives the same list');
  const changed = await base({ 'word/document.xml': utf16(document(BASE_BODY.replace('Dodane', 'Zmienione'), XML.replace('UTF-8', 'UTF-16')), true) });
  assert.notDeepEqual((await foreignContent(changed)).revisions, before.revisions, 'and a change inside it is noticed');
});

test('R7a-B6 (g) "Asystent" is found in a part in UTF-8 and in a part in UTF-16, with or without a BOM, in either byte order', async () => {
  assert.deepEqual(await assistantTraces(await base()), [], 'the base has none');
  assert.deepEqual(await assistantTraces(await base({ 'word/people.xml': `${XML}<w15:people xmlns:w15="x"><w15:person w15:author="Asystent"/></w15:people>` })), ['word/people.xml']);
  const item = (text: string) => `<?xml version="1.0" encoding="utf-16"?><a>${text}</a>`;
  assert.deepEqual(await assistantTraces(await base({ 'customXml/item1.xml': utf16(item('Asystent'), true) })), ['customXml/item1.xml'], 'UTF-16 LE with a BOM');
  assert.deepEqual(await assistantTraces(await base({ 'customXml/item1.xml': utf16(item('Asystent'), false) })), ['customXml/item1.xml'], 'UTF-16 LE without a BOM');
  assert.deepEqual(await assistantTraces(await base({ 'customXml/item1.xml': utf16be(item('Asystent')) })), ['customXml/item1.xml'], 'UTF-16 BE');
  assert.deepEqual(await assistantTraces(await base({ 'customXml/item1.xml': utf16(item('Nikt'), true) })), [], 'a UTF-16 part without the word');
});

test('R7a-C (h) the instruction of a deleted field is content: DATE against AUTHOR is a change', async () => {
  const field = (instruction: string) => document(`<w:p><w:del w:id="3" ${JAN}><w:r><w:delInstrText>${instruction}</w:delInstrText></w:r></w:del></w:p>`);
  const before = await foreignContent(await base({ 'word/document.xml': field('DATE') }));
  assert.deepEqual(await foreignContent(await base({ 'word/document.xml': field('DATE') })), before);
  assert.notDeepEqual((await foreignContent(await base({ 'word/document.xml': field('AUTHOR') }))).revisions, before.revisions);
});

test('R7a-C known limit (h): a comment range that moves between two identical phrases of one paragraph is not noticed', { todo: 'the position is the text the range covers, not its offset in the paragraph' }, async () => {
  const twice = (first: boolean) => {
    const range = (text: string, on: boolean) => (on ? `<w:commentRangeStart w:id="0"/><w:r><w:t>${text}</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>` : `<w:r><w:t>${text}</w:t></w:r>`);
    return document(`<w:p>${range('Zakres', first)}<w:r><w:t> i </w:t></w:r>${range('Zakres', !first)}</w:p>`);
  };
  const a = await foreignContent(await base({ 'word/document.xml': twice(true) }));
  const b = await foreignContent(await base({ 'word/document.xml': twice(false) }));
  assert.notDeepEqual(a.comments, b.comments);
});

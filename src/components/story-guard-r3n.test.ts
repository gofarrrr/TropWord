/**
 * R3n: the window saves the lawyer's own comments. The part guard (story-guard.ts) treated every comments part as
 * read-only, so adding a comment blocked the save and the export with it. Now only the comments of OTHER authors (and
 * of the assistant) are protected; headers, footers, footnotes and endnotes stay read-only.
 * Synthetic fixture: tests/fixtures/edytor/recenzja-lo.docx (a comment of "Recenzent Testowy" and the reply of "Jan Kowalski").
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { docxForeignPartChanges as guard, FOREIGN_PART_MESSAGE } from './story-guard';

const LAWYER = 'Jan Kowalski';

const fixture = fs.readFileSync(path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'recenzja-lo.docx'));
const original = fixture.buffer.slice(fixture.byteOffset, fixture.byteOffset + fixture.byteLength) as ArrayBuffer;

async function variant(change: (zip: JSZip) => Promise<void> | void, source: ArrayBuffer = original): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(source);
  await change(zip);
  return zip.generateAsync({ type: 'arraybuffer' });
}

const edit = (name: string, change: (xml: string) => string) => async (zip: JSZip) => {
  const xml = await zip.file(name)!.async('string');
  const next = change(xml);
  assert.notEqual(next, xml, `${name} changed`);
  zip.file(name, next);
};

const comment = (id: number, author: string, text: string, paraId: string) =>
  `<w:comment w:id="${id}" w:author="${author}" w:date="2026-12-04T10:00:00Z" w:initials="X"><w:p w14:paraId="${paraId}"><w:r><w:annotationRef/></w:r><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;
const addComment = (author: string, text: string) => edit('word/comments.xml', (xml) => xml.replace('</w:comments>', `${comment(7, author, text, '0A000000')}</w:comments>`));


test('R3n the lawyer adds a comment: the guard lets it through', async () => {
  assert.deepEqual(await guard(await variant(addComment(LAWYER, 'Nowy komentarz prawnika.')), original, LAWYER), []);
});

test('R3n the lawyer edits and deletes their own comment: the guard lets it through', async () => {
  const edited = await variant(edit('word/comments.xml', (xml) => xml.replace('uzgodniono z Zamawiającym', 'uzgodniono e-mailem')));
  assert.deepEqual(await guard(edited, original, LAWYER), []);
  const deleted = await variant(edit('word/comments.xml', (xml) => xml.replace(/<w:comment w:id="1"[\s\S]*?<\/w:comment>/, '')));
  assert.deepEqual(await guard(deleted, original, LAWYER), []);
});

test('R3n the lawyer adds a reply to the comment of another author: the guard lets it through', async () => {
  const reply = await variant(async (zip) => {
    await addComment(LAWYER, 'Druga odpowiedź.')(zip);
    await edit('word/commentsExtended.xml', (xml) => xml.replace('</w15:commentsEx>', '<w15:commentEx w15:paraId="0A000000" w15:paraIdParent="01000000"/></w15:commentsEx>'))(zip);
  });
  assert.deepEqual(await guard(reply, original, LAWYER), []);
});

test('R3n the first comment of a document without comments parts: new parts of the lawyer pass', async () => {
  const bare = await variant((zip) => { zip.remove('word/comments.xml'); zip.remove('word/commentsExtended.xml'); });
  const added = await variant(async (zip) => {
    zip.file('word/comments.xml', `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${comment(0, LAWYER, 'Pierwszy.', '0B000000')}</w:comments>`);
  }, bare);
  assert.deepEqual(await guard(added, bare, LAWYER), []);
});

test('R3n without the lawyer\'s name the guard stays strict (as before)', async () => {
  assert.deepEqual(await guard(await variant(addComment(LAWYER, 'Nowy.')), original), ['word/comments.xml']);
});

const ASSISTANT = 'Asystent';
/** The fixture, but the first comment is the assistant's (the reply of the lawyer stays the lawyer's). */
const withAssistant = () => variant(edit('word/comments.xml', (xml) => xml.replace('w:author="Recenzent Testowy"', `w:author="${ASSISTANT}"`)));

test('R3n protected: the text of a comment of another author or of the assistant cannot change', async () => {
  const other = await variant(edit('word/comments.xml', (xml) => xml.replace('Czy 10% to właściwa wysokość kary?', 'Zmienione cudze zdanie.')));
  assert.deepEqual(await guard(other, original, LAWYER), ['word/comments.xml']);
  const base = await withAssistant();
  const assistant = await variant(edit('word/comments.xml', (xml) => xml.replace('Czy 10% to właściwa wysokość kary?', 'Zmienione zdanie Asystenta.')), base);
  assert.deepEqual(await guard(assistant, base, LAWYER), ['word/comments.xml']);
});

test('R3n protected: a comment of another author or of the assistant cannot be removed (also by taking the author away)', async () => {
  const removed = await variant(edit('word/comments.xml', (xml) => xml.replace(/<w:comment w:id="0"[\s\S]*?<\/w:comment>/, '')));
  assert.deepEqual(await guard(removed, original, LAWYER), ['word/comments.xml']);
  const base = await withAssistant();
  const taken = await variant(edit('word/comments.xml', (xml) => xml.replace(`w:author="${ASSISTANT}"`, `w:author="${LAWYER}"`)), base);
  assert.deepEqual(await guard(taken, base, LAWYER), ['word/comments.xml'], 'an assistant comment re-signed as the lawyer is a changed comment');
});

test('R3n protected: the lawyer cannot add a comment signed by another person or by the assistant', async () => {
  assert.deepEqual(await guard(await variant(addComment('Ktoś Inny', 'Podszyte.')), original, LAWYER), ['word/comments.xml']);
  assert.deepEqual(await guard(await variant(addComment(ASSISTANT, 'Podszyte.')), original, LAWYER), ['word/comments.xml']);
});

test('R3n protected: the entry of another author\'s comment in commentsExtended (thread link, done flag) cannot change', async () => {
  const resolved = await variant(edit('word/commentsExtended.xml', (xml) => xml.replace('/>', ' w15:done="1"/>')));
  assert.deepEqual(await guard(resolved, original, LAWYER), []); // the entry belongs to the lawyer's reply (02000000): the lawyer's own
  const base = await variant(edit('word/commentsExtended.xml', (xml) => xml.replace('</w15:commentsEx>', '<w15:commentEx w15:paraId="01000000" w15:done="0"/></w15:commentsEx>')));
  const done = await variant(edit('word/commentsExtended.xml', (xml) => xml.replace('w15:paraId="01000000" w15:done="0"', 'w15:paraId="01000000" w15:done="1"')), base);
  assert.deepEqual(await guard(done, base, LAWYER), ['word/commentsExtended.xml']);
});

test('R3n the lawyer\'s own reply to a comment of the assistant is allowed', async () => {
  const base = await withAssistant();
  const reply = await variant(async (zip) => {
    await addComment(LAWYER, 'Moja odpowiedź Asystentowi.')(zip);
    await edit('word/commentsExtended.xml', (xml) => xml.replace('</w15:commentsEx>', '<w15:commentEx w15:paraId="0A000000" w15:paraIdParent="01000000"/></w15:commentsEx>'))(zip);
  }, base);
  assert.deepEqual(await guard(reply, base, LAWYER), []);
});

test('R3n headers, footers and footnotes stay read-only even with the lawyer\'s name; a footnote change next to a comment is named', async () => {
  const footnote = await variant(async (zip) => {
    await edit('word/footnotes.xml', (xml) => xml.replace('</w:t>', ' przypisq</w:t>'))(zip);
    await addComment(LAWYER, 'Własny.')(zip);
  });
  assert.deepEqual(await guard(footnote, original, LAWYER), ['word/footnotes.xml']);
  const header = await variant((zip) => { zip.file('word/header9.xml', '<w:hdr/>'); });
  assert.deepEqual(await guard(header, original, LAWYER), ['word/header9.xml']);
});

test('R3n the author is compared as the hub does: exactly, after trimming (a look-alike name is another author)', async () => {
  assert.deepEqual(await guard(await variant(addComment(`  ${LAWYER} `, 'Własny, z odstępami wokół nazwiska.')), original, LAWYER), []);
  assert.deepEqual(await guard(await variant(addComment('jan KOWALSKI', 'Podobne nazwisko.')), original, LAWYER), ['word/comments.xml']);
});

test('R3n the refusal about a comment is a Polish sentence that names who may do what', () => {
  const text = FOREIGN_PART_MESSAGE(['word/comments.xml']);
  assert.match(text, /komentarz innego autora lub Asystenta/);
  assert.match(text, /tylko własne komentarze i odpowiedzi/);
  assert.match(text, /panelu TropWord/);
  assert.match(FOREIGN_PART_MESSAGE(['word/footnotes.xml']), /nagłówki, stopki, przypisy/);
});

import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { NO_UTF16_PARTS, fromFolioView, isUtf16Xml, toFolioView, utf16Parts } from './folio-input';

const xml = '<?xml version="1.0" encoding="utf-16"?><a>zażółć gęślą jaźń</a>';
const le = (text: string) => Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(text, 'utf16le')]);
const be = (text: string) => Buffer.concat([Buffer.from([0xfe, 0xff]), Buffer.from(text, 'utf16le').swap16()]);

async function pack(parts: Record<string, Uint8Array | string>): Promise<Uint8Array> {
  const zip = new JSZip();
  for (const [name, content] of Object.entries(parts)) zip.file(name, content);
  return zip.generateAsync({ type: 'uint8array' });
}
const read = async (bytes: Uint8Array, name: string): Promise<Buffer> => Buffer.from(await (await JSZip.loadAsync(bytes)).file(name)!.async('uint8array'));

test('isUtf16Xml: BOMs and a bare "<" in UTF-16, not UTF-8', () => {
  assert.equal(isUtf16Xml(le('<a/>')), true);
  assert.equal(isUtf16Xml(be('<a/>')), true);
  assert.equal(isUtf16Xml(Buffer.from('<\0a\0', 'latin1')), true);
  assert.equal(isUtf16Xml(Buffer.from('<a/>')), false);
  assert.equal(isUtf16Xml(Buffer.from([0xef, 0xbb, 0xbf, 0x3c])), false);
});

test('a package without a UTF-16 part is passed through untouched (same object)', async () => {
  const bytes = await pack({ 'word/document.xml': '<a/>', 'customXml/item1.xml': '<b/>' });
  const parts = await utf16Parts(bytes);
  assert.equal(parts.size, 0);
  assert.equal(await toFolioView(bytes), bytes);
  assert.equal(await fromFolioView(bytes, NO_UTF16_PARTS), bytes);
});

test('the folio view holds UTF-8 with the declaration changed; the saved package gets the original bytes back, other parts are untouched', async () => {
  for (const original of [le(xml), be(xml)]) {
    const bytes = await pack({ 'word/document.xml': '<a/>', 'customXml/item5.xml': original, 'customXml/other.xml': '<c/>' });
    const parts = await utf16Parts(bytes);
    assert.deepEqual([...parts.keys()], ['customXml/item5.xml']);
    const view = await toFolioView(bytes);
    const shown = (await read(view, 'customXml/item5.xml')).toString('utf8');
    assert.equal(shown, '<?xml version="1.0" encoding="utf-8"?><a>zażółć gęślą jaźń</a>');
    const saved = await fromFolioView(view, parts);
    assert.deepEqual(await read(saved, 'customXml/item5.xml'), original);
    assert.equal((await read(saved, 'word/document.xml')).toString(), '<a/>');
  }
});

test('a UTF-16 part that folio changed stays as folio wrote it', async () => {
  const bytes = await pack({ 'word/document.xml': '<a/>', 'customXml/item5.xml': le(xml) });
  const parts = await utf16Parts(bytes);
  const edited = await pack({ 'word/document.xml': '<a/>', 'customXml/item5.xml': '<?xml version="1.0" encoding="utf-8"?><a>inny</a>' });
  assert.equal((await read(await fromFolioView(edited, parts), 'customXml/item5.xml')).toString(), '<?xml version="1.0" encoding="utf-8"?><a>inny</a>');
});

test('R7a-B2 the view is made from the bytes it is given: a part the engine rewrote as UTF-8 is not replaced by the view taken at the opening', async () => {
  const opened = await pack({ 'word/document.xml': '<a/>', 'word/comments.xml': le(xml) });
  const parts = await utf16Parts(opened);
  const view = await toFolioView(opened);
  // folio saves a changed comments part (UTF-8); the original of that part must not come back
  const saved = await pack({ 'word/document.xml': '<a/>', 'word/comments.xml': '<?xml version="1.0" encoding="utf-8"?><a>pierwszy</a>' });
  const afterFirst = await fromFolioView(saved, parts);
  assert.equal((await read(afterFirst, 'word/comments.xml')).toString(), '<?xml version="1.0" encoding="utf-8"?><a>pierwszy</a>');
  // the next reviewer is opened on those bytes: the part stays as the engine wrote it
  assert.equal(await toFolioView(afterFirst), afterFirst);
  assert.equal((await read(await toFolioView(afterFirst), 'word/comments.xml')).toString(), '<?xml version="1.0" encoding="utf-8"?><a>pierwszy</a>');
  // an untouched part is restored to its original bytes and viewed again, identically, at every reopening
  const untouched = await fromFolioView(view, parts);
  assert.deepEqual(await read(untouched, 'word/comments.xml'), le(xml));
  assert.deepEqual(await read(await toFolioView(untouched), 'word/comments.xml'), await read(view, 'word/comments.xml'));
});

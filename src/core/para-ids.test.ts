/**
 * R2e (item 4): paraIds assigned on open are unique in the whole package, not only in word/document.xml.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { paraIdAt, withParaIds } from './para-ids';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';

test('R2e para-ids (item 4): an assigned paraId is not one that comments, commentsExtended or a header already use', async () => {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${W}><w:body><w:p><w:r><w:t>Alfa</w:t></w:r></w:p><w:p><w:r><w:t>Beta</w:t></w:r></w:p></w:body></w:document>`);
  zip.file('word/comments.xml', `<w:comments ${W}><w:comment w:id="0"><w:p w14:paraId="10000001"/></w:comment></w:comments>`);
  zip.file('word/commentsExtended.xml', '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="10000002" w15:done="0"/></w15:commentsEx>');
  zip.file('word/header1.xml', `<w:hdr ${W}><w:p w14:paraId="10000003"/></w:hdr>`);
  const out = await JSZip.loadAsync(await withParaIds(await zip.generateAsync({ type: 'uint8array' })));
  const xml = await out.file('word/document.xml')!.async('string');
  const ids = [...xml.matchAll(/w14:paraId="([0-9A-F]+)"/g)].map((m) => m[1]);
  assert.equal(ids.length, 2);
  for (const id of ids) assert.ok(!['10000001', '10000002', '10000003'].includes(id), `${id} is already used in another part`);
  assert.equal(new Set(ids).size, 2);
});

test('R2f para-ids (item 5): the w14 namespace is found by its URI, whatever the prefix', async () => {
  const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x14="${W14}"><w:body><w:p x14:paraId="10000005"><w:r><w:t>Alfa</w:t></w:r></w:p><w:p><w:r><w:t>Beta</w:t></w:r></w:p></w:body></w:document>`);
  zip.file('word/header1.xml', `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:ooxml.v14="${W14}"><w:p ooxml.v14:paraId="10000001"/></w:hdr>`);
  const out = await JSZip.loadAsync(await withParaIds(await zip.generateAsync({ type: 'uint8array' })));
  const xml = await out.file('word/document.xml')!.async('string');
  const alfa = /<w:p\b[^>]*>(?=<w:r><w:t>Alfa)/.exec(xml)![0];
  assert.equal((alfa.match(/paraId=/g) ?? []).length, 1, `a paragraph with an x14 paraId gets no second one: ${alfa}`);
  const beta = /<w:p\b[^>]*>(?=<w:r><w:t>Beta)/.exec(xml)![0];
  const id = /paraId="([0-9A-F]+)"/.exec(beta)?.[1];
  assert.ok(id && id !== '10000001' && id !== '10000005', `Beta got ${id}`);
});

test('R2g para-ids (finding 3): paraIdAt reads the w14 namespace only, not a paraId in another namespace', () => {
  const xml = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:ext="urn:example:lexdocx-test"><w:body><w:p ext:paraId="AAAA0001" w14:paraId="BBBB0002"/></w:body></w:document>';
  assert.equal(paraIdAt(xml, xml.indexOf('<w:p ')), 'BBBB0002');
});

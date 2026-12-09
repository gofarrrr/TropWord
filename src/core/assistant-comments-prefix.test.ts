import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { countAssistantComments, excludeAssistantComments } from './assistant-comments';

/**
 * R4b-2 (Sol): the namespaces of comments are resolved by their URI, never by a prefix. The same package with other
 * prefixes (`x` for WordprocessingML, `q14`, `q15`, `c16`, `e16` for the extensions) must lose the assistant comments
 * exactly as the one with `w`, `w14`, `w15`, `w16cid`, `w16cex`, and a trace that the removal cannot reach stops the export.
 */
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const W16CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
const W16CEX = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';

interface Prefixes { w: string; w14: string; w15: string; cid: string; cex: string }
const canonical: Prefixes = { w: 'w', w14: 'w14', w15: 'w15', cid: 'w16cid', cex: 'w16cex' };
const aliased: Prefixes = { w: 'x', w14: 'q14', w15: 'q15', cid: 'c16', cex: 'e16' };

function comment(p: Prefixes, id: string, author: string, paraId: string, text: string): string {
  return `<${p.w}:comment ${p.w}:id="${id}" ${p.w}:author="${author}" ${p.w}:initials="AS"><${p.w}:p ${p.w14}:paraId="${paraId}"><${p.w}:r><${p.w}:t>${text}</${p.w}:t></${p.w}:r></${p.w}:p></${p.w}:comment>`;
}

async function pack(p: Prefixes, extra: Record<string, string> = {}): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    `<${p.w}:document xmlns:${p.w}="${W}"><${p.w}:body><${p.w}:p>` +
      `<${p.w}:commentRangeStart ${p.w}:id="0"/><${p.w}:r><${p.w}:t>Umowa</${p.w}:t></${p.w}:r><${p.w}:commentRangeEnd ${p.w}:id="0"/><${p.w}:r><${p.w}:commentReference ${p.w}:id="0"/></${p.w}:r>` +
      `<${p.w}:commentRangeStart ${p.w}:id="1"/><${p.w}:r><${p.w}:t> o współpracy</${p.w}:t></${p.w}:r><${p.w}:commentRangeEnd ${p.w}:id="1"/><${p.w}:r><${p.w}:commentReference ${p.w}:id="1"/></${p.w}:r>` +
      `</${p.w}:p></${p.w}:body></${p.w}:document>`,
  );
  zip.file(
    'word/comments.xml',
    `<${p.w}:comments xmlns:${p.w}="${W}" xmlns:${p.w14}="${W14}">${comment(p, '0', 'Asystent', '0000000A', 'Uwaga Asystenta')}${comment(p, '1', 'Anna Kowalska', '0000000B', 'Uwaga prawnika')}</${p.w}:comments>`,
  );
  zip.file(
    'word/commentsExtended.xml',
    `<${p.w15}:commentsEx xmlns:${p.w15}="${W15}"><${p.w15}:commentEx ${p.w15}:paraId="0000000A" ${p.w15}:done="0"/><${p.w15}:commentEx ${p.w15}:paraId="0000000B" ${p.w15}:done="0"/></${p.w15}:commentsEx>`,
  );
  zip.file(
    'word/commentsIds.xml',
    `<${p.cid}:commentsIds xmlns:${p.cid}="${W16CID}"><${p.cid}:commentId ${p.cid}:paraId="0000000A" ${p.cid}:durableId="0AAAAAAA"/><${p.cid}:commentId ${p.cid}:paraId="0000000B" ${p.cid}:durableId="0BBBBBBB"/></${p.cid}:commentsIds>`,
  );
  zip.file(
    'word/commentsExtensible.xml',
    `<${p.cex}:commentsExtensible xmlns:${p.cex}="${W16CEX}"><${p.cex}:commentExtensible ${p.cex}:durableId="0AAAAAAA" ${p.cex}:dateUtc="2026-01-01T00:00:00Z"/><${p.cex}:commentExtensible ${p.cex}:durableId="0BBBBBBB" ${p.cex}:dateUtc="2026-01-01T00:00:00Z"/></${p.cex}:commentsExtensible>`,
  );
  for (const [name, xml] of Object.entries(extra)) zip.file(name, xml);
  return zip.generateAsync({ type: 'uint8array' });
}

async function texts(bytes: Uint8Array): Promise<Map<string, string>> {
  const zip = await JSZip.loadAsync(bytes);
  const out = new Map<string, string>();
  for (const entry of Object.values(zip.files)) if (!entry.dir) out.set(entry.name, await entry.async('string'));
  return out;
}

for (const [label, prefixes] of [['canonical prefixes', canonical], ['other prefixes bound to the same URIs', aliased]] as const) {
  test(`R4b-2 ${label}: the assistant comment is counted and removed with its markers, its reference and every entry of the extension parts`, async () => {
    const bytes = await pack(prefixes);
    assert.deepEqual(await countAssistantComments(bytes), { total: 1, withForeignReplies: 0 });
    const { buffer, removed } = await excludeAssistantComments(bytes);
    assert.equal(removed, 1);
    const parts = await texts(buffer);
    const all = [...parts.values()].join('\n');
    assert.equal(all.includes('Uwaga Asystenta'), false, 'the body of the comment is gone');
    assert.equal(/commentRangeStart[^>]*"0"|commentRangeEnd[^>]*"0"|commentReference[^>]*"0"/.test(all), false, 'markers and reference of the removed comment are gone');
    assert.equal(all.includes('0000000A'), false, 'no entry of the removed comment in commentsExtended or commentsIds');
    assert.equal(all.includes('0AAAAAAA'), false, 'no entry of the removed comment in commentsIds or commentsExtensible');
    assert.equal(all.includes('Uwaga prawnika'), true, 'the comment of the other author stays');
    assert.equal(all.includes('0000000B') && all.includes('0BBBBBBB'), true);
  });
}

test('R4b-2 a trace of an excluded comment that the removal does not reach stops the export with a sentence', async () => {
  const bytes = await pack(canonical, {
    'customXml/item1.xml': `<w:x xmlns:w="${W}"><w:commentReference w:id="0"/></w:x>`,
  });
  await assert.rejects(
    excludeAssistantComments(bytes),
    /Nie można wyłączyć komentarzy Asystenta z wersji dla drugiej strony: po usunięciu w pliku zostały ślady komentarza \(liczba śladów: 1, części: customXml\/item1\.xml\)\./,
  );
});

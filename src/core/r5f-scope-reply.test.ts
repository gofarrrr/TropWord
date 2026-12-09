/**
 * R5b-F: the scope guard's exception for the range folio writes for a Word reply (R5b-E, E6).
 * F1: a w:id is data, never a pattern: a reply id with regular-expression characters strips nothing else, and a stripped
 * reference run may carry no run properties but a character style.
 * F4: a thread with two replies: the second reply's markers may stand next to the first reply's (already in the file, or
 * listed first), not only next to the parent's. Anything else in a paragraph outside the operation is still refused.
 * Synthetic data only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { describeScopeViolation } from './scope-guard';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const doc = (...paragraphs: string[]) => `<?xml version="1.0"?><w:document ${W}><w:body>${paragraphs.join('')}</w:body></w:document>`;
const S = (id: string) => `<w:commentRangeStart w:id="${id}"/>`;
const E = (id: string) => `<w:commentRangeEnd w:id="${id}"/>`;
const R = (id: string, rPr = '') => `<w:r>${rPr}<w:commentReference w:id="${id}"/></w:r>`;
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const P = (...parts: string[]) => `<w:p>${parts.join('')}</w:p>`;
const comment = (id: string, paraId: string) =>
  `<w:comment w:id="${id}" w:author="Recenzent" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="${paraId}">${run(`Uwaga ${id}`)}</w:p></w:comment>`;

/** Comments 0 (parent) and the replies, each `[w:id, paraId]`, listed in commentsExtended in the given order. */
async function pkg(documentXml: string, replies: Array<[string, string]>): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('word/document.xml', documentXml);
  zip.file('word/comments.xml', `<?xml version="1.0"?><w:comments ${W}>${comment('0', '1A000001')}${replies.map(([id, paraId]) => comment(id, paraId)).join('')}</w:comments>`);
  zip.file('word/commentsExtended.xml', `<?xml version="1.0"?><w15:commentsEx ${W}><w15:commentEx w15:paraId="1A000001" w15:done="0"/>${replies
    .map(([, paraId]) => `<w15:commentEx w15:paraId="${paraId}" w15:paraIdParent="1A000001" w15:done="0"/>`).join('')}</w15:commentsEx>`);
  return zip.generateAsync({ type: 'uint8array' });
}

const OTHER = P(run('Inny akapit'));
const scope = { parts: ['word/document.xml'], paragraphs: new Set<string>(), repack: false };

test('R5b-F (F1): a reply id with pattern characters does not strip an untracked change between reference runs', async () => {
  const replies: Array<[string, string]> = [['1.*', '1A000002']];
  const before = await pkg(doc(P(S('0'), run('Umowa'), E('0'), R('0')), OTHER), replies);
  const after = await pkg(doc(P(S('0'), run('Umowa'), E('0'), R('0'), R('1'), run('DOPISANE'), R('1')), OTHER), replies);
  assert.notEqual(await describeScopeViolation(before, after, scope), null);
});

test('R5b-F (F1): a reply reference run with run properties other than a character style is not left out', async () => {
  const replies: Array<[string, string]> = [['1', '1A000002']];
  const before = await pkg(doc(P(S('0'), run('Umowa'), E('0'), R('0')), OTHER), replies);
  const after = await pkg(doc(P(S('0'), S('1'), run('Umowa'), E('0'), E('1'), R('0'), R('1', '<w:rPr><w:b/></w:rPr>')), OTHER), replies);
  assert.notEqual(await describeScopeViolation(before, after, scope), null);
});

test('R5b-F: the reply range folio writes (next to the parent, character style only) is still left out', async () => {
  const replies: Array<[string, string]> = [['1', '1A000002']];
  const before = await pkg(doc(P(S('0'), run('Umowa'), E('0'), R('0')), OTHER), replies);
  const style = '<w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>';
  const after = await pkg(doc(P(S('0'), S('1'), run('Umowa'), E('0'), E('1'), R('0'), R('1', style)), OTHER), replies);
  assert.equal(await describeScopeViolation(before, after, scope), null);
});

test('R5b-F (F4): a second reply next to a first reply that already has markers', async () => {
  const replies: Array<[string, string]> = [['1', '1A000002'], ['2', '1A000003']];
  const before = await pkg(doc(P(S('0'), S('1'), run('Umowa'), E('0'), E('1'), R('0'), R('1')), OTHER), replies);
  const after = await pkg(doc(P(S('0'), S('1'), S('2'), run('Umowa'), E('0'), E('1'), E('2'), R('0'), R('1'), R('2')), OTHER), replies);
  assert.equal(await describeScopeViolation(before, after, scope), null);
});

test('R5b-F (F4): two replies, the second listed first in commentsExtended', async () => {
  const replies: Array<[string, string]> = [['2', '1A000003'], ['1', '1A000002']];
  const before = await pkg(doc(P(S('0'), run('Umowa'), E('0'), R('0')), OTHER), replies);
  const after = await pkg(doc(P(S('0'), S('1'), S('2'), run('Umowa'), E('0'), E('1'), E('2'), R('0'), R('1'), R('2')), OTHER), replies);
  assert.equal(await describeScopeViolation(before, after, scope), null);
});

test('R5b-F (F4): a reply marker away from its thread is still a change', async () => {
  const replies: Array<[string, string]> = [['1', '1A000002'], ['2', '1A000003']];
  const before = await pkg(doc(P(S('0'), run('Umowa koniec'), E('0'), R('0')), OTHER), replies);
  const after = await pkg(doc(P(S('0'), run('Umowa '), S('2'), run('koniec'), E('0'), E('2'), R('0'), R('2')), OTHER), replies);
  assert.notEqual(await describeScopeViolation(before, after, scope), null);
});

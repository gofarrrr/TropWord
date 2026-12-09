import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { countAssistantComments, excludeAssistantComments, listAssistantThreads } from './assistant-comments';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';

function comment(id: string, author: string, paraId: string, text: string): string {
  return `<w:comment w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="${paraId}"><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;
}

async function pack(options: { foreignReply: boolean }): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    `<w:document ${W}><w:body><w:p>` +
      `<w:commentRangeStart w:id="0"/><w:r><w:t>Umowa</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>` +
      `<w:commentRangeStart w:id="1"/><w:r><w:t> o współpracy</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>` +
      `</w:p></w:body></w:document>`,
  );
  const replies = options.foreignReply ? comment('2', 'Anna Kowalska', '00000003', 'Odpowiedź') : '';
  zip.file('word/comments.xml', `<w:comments ${W} ${W14}>${comment('0', 'Asystent', '00000001', 'Uwaga Asystenta')}${comment('1', 'Anna Kowalska', '00000002', 'Uwaga prawnika')}${replies}</w:comments>`);
  zip.file(
    'word/commentsExtended.xml',
    `<w15:commentsEx ${W15}><w15:commentEx w15:paraId="00000001" w15:done="0"/><w15:commentEx w15:paraId="00000002" w15:done="0"/>` +
      (options.foreignReply ? '<w15:commentEx w15:paraId="00000003" w15:paraIdParent="00000001" w15:done="0"/>' : '') +
      '</w15:commentsEx>',
  );
  return zip.generateAsync({ type: 'uint8array' });
}

test('R4 KOM-05 the count covers only the comments of the assistant, and says which of them were answered by another author', async () => {
  assert.deepEqual(await countAssistantComments(await pack({ foreignReply: false })), { total: 1, withForeignReplies: 0 });
  assert.deepEqual(await countAssistantComments(await pack({ foreignReply: true })), { total: 1, withForeignReplies: 1 });
  assert.deepEqual(await countAssistantComments(await new JSZip().generateAsync({ type: 'uint8array' })), { total: 0, withForeignReplies: 0 });
});

test('R4 KOM-05 leaving the assistant comments out removes the comment, its markers, its reference and its extended entry, and nothing of the lawyer', async () => {
  const { buffer, removed } = await excludeAssistantComments(await pack({ foreignReply: false }));
  assert.equal(removed, 1);
  const zip = await JSZip.loadAsync(buffer);
  const comments = await zip.file('word/comments.xml')!.async('string');
  assert.equal(comments.includes('Uwaga Asystenta'), false);
  assert.equal(comments.includes('Uwaga prawnika'), true);
  const body = await zip.file('word/document.xml')!.async('string');
  assert.equal(body.includes('<w:commentRangeStart w:id="0"/>'), false);
  assert.equal(body.includes('<w:commentRangeEnd w:id="0"/>'), false);
  assert.equal(body.includes('<w:commentReference w:id="0"/>'), false);
  assert.equal(body.includes('<w:commentReference w:id="1"/>'), true);
  assert.equal(body.includes('<w:t>Umowa</w:t>'), true, 'the text under the removed comment stays');
  const extended = await zip.file('word/commentsExtended.xml')!.async('string');
  assert.equal(extended.includes('00000001'), false);
  assert.equal(extended.includes('00000002'), true);
});

test('R4g D9 a comment of the assistant that another author answered leaves as a whole thread, the reply with it; the thread can also stay as a whole', async () => {
  const bytes = await pack({ foreignReply: true });
  const [thread] = await listAssistantThreads(bytes);
  assert.deepEqual({ id: thread.id, comments: thread.comments, repliesByOthers: thread.repliesByOthers, memberIds: thread.memberIds }, { id: 'c_0', comments: 1, repliesByOthers: 1, memberIds: ['c_0', 'c_2'] });
  assert.match(thread.fingerprint, /^[0-9a-f]{64}$/);
  const left = await excludeAssistantComments(bytes);
  assert.equal(left.removed, 2);
  assert.equal(left.removedAssistant, 1);
  const comments = await (await JSZip.loadAsync(left.buffer)).file('word/comments.xml')!.async('string');
  assert.equal(comments.includes('Odpowiedź'), false, 'no reply is left without its comment');
  assert.equal(comments.includes('Uwaga prawnika'), true);
  const kept = await excludeAssistantComments(bytes, 'Asystent', { keep: new Set(['c_0']) });
  assert.equal(kept.removed, 0);
  assert.equal(kept.buffer, bytes);
});

test('R4 KOM-05 a file without assistant comments comes back as it is', async () => {
  const empty = await new JSZip().file('word/document.xml', `<w:document ${W}/>`).generateAsync({ type: 'uint8array' });
  const result = await excludeAssistantComments(empty);
  assert.equal(result.removed, 0);
  assert.equal(result.buffer, empty);
});

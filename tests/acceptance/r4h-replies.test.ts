/**
 * R4h D: odpowiedz osoby trzeciej w watku Asystenta. Odznaczony watek wychodzi z pliku w calosci (tak mowi ekran), takze z
 * odpowiedzia osoby trzeciej, a eksport sie udaje. Z wychodzacej odpowiedzi znika tez wpis tej osoby w people.xml, gdy nie
 * zostal jej zaden komentarz.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, call, inspect, loadParts, openCase, partText, type Case } from './helpers';

const NAME = 'mec. Anna Nowak';
const THIRD = 'Anna Kowalska';
const PEOPLE_TYPE = 'http://schemas.microsoft.com/office/2011/relationships/people';

async function threadWithThirdPartyReply(c: Case): Promise<void> {
  const { anchors } = await inspect(c);
  const root = await call(c, 'propose_comment', { anchorId: anchors[0].anchorId, quote: anchors[0].visibleText.slice(0, 6), body: 'Strategia: wątek z osobą trzecią.', category: 'risk' });
  assert.equal(root.status, 'applied', root.reason);
  const reply = await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, anchorId: 'p_001', quote: 'x', body: 'Odpowiedź osoby trzeciej.', replyToCommentId: root.commentId }) as { status: string; reason?: string };
  assert.equal(reply.status, 'applied', reply.reason);
  // The window saves the package with that reply written by another person, who has a record in people.xml.
  const { bytes, docRevision } = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(bytes);
  const comments = await zip.file('word/comments.xml')!.async('string');
  const changed = comments.replace(/<w:comment\b[^>]*>(?:(?!<\/w:comment>)[\s\S])*?Odpowiedź osoby trzeciej[\s\S]*?<\/w:comment>/, (comment) => comment.replace(/w:author="[^"]*"/, `w:author="${THIRD}"`));
  assert.notEqual(changed, comments, 'the reply is written by the third person');
  zip.file('word/comments.xml', changed);
  // A reply written by another person is a new comment: it has an identifier (w14:paraId) of its own, which the thread link names too.
  const replyId = /<w:comment\b[^>]*>(?:(?!<\/w:comment>)[\s\S])*?w14:paraId="([0-9A-Fa-f]+)"(?:(?!<\/w:comment>)[\s\S])*?Odpowiedź osoby trzeciej/.exec(changed)?.[1];
  if (replyId) {
    for (const name of Object.keys(zip.files).filter((file) => /^word\/comments[^/]*\.xml$/.test(file))) {
      zip.file(name, (await zip.file(name)!.async('string')).split(`"${replyId}"`).join('"7A1B2C3D"'));
    }
  }
  zip.file('word/people.xml', `<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="${THIRD}"><w15:presenceInfo w15:providerId="None" w15:userId="${THIRD}"/></w15:person></w15:people>`);
  const types = await zip.file('[Content_Types].xml')!.async('string');
  if (!types.includes('/word/people.xml')) zip.file('[Content_Types].xml', types.replace('</Types>', '<Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/></Types>'));
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
  if (!rels.includes('people.xml')) zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>', `<Relationship Id="rIdPeople9" Type="${PEOPLE_TYPE}" Target="people.xml"/></Relationships>`));
  const saved = await c.hub.editorSave(c.docId, docRevision, await zip.generateAsync({ type: 'uint8array' }));
  assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
}

for (const engine of ENGINES) {
  test(`[${engine}] R4h D an unchecked assistant thread with a reply of a third person leaves as a whole and the export succeeds`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await threadWithThirdPartyReply(c);
    const lists = await inspect(c) as unknown as { clientExportBlockers: string[] };
    assert.deepEqual(lists.clientExportBlockers, [], 'the list of blockers does not refuse it either');
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME);
    const parts = await loadParts(fs.readFileSync(out.outputPath));
    const comments = partText(parts, 'word/comments.xml');
    assert.equal((comments.match(/<w:comment\b/g) ?? []).length, 0, 'the thread and the reply of the third person are out');
    assert.equal(comments.includes('Odpowiedź osoby trzeciej'), false);
    assert.equal(partText(parts, 'word/people.xml').includes(THIRD), false, 'no record of a person who has no comment left');
  });
}

/**
 * R4h A: tozsamosc komentarza nie moze byc numerem w:id pakietu (okno go przenumerowuje przy zapisie, a numer mozna uzyc
 * ponownie). Znacznik "wewnetrzny" i wybor watkow do eksportu wiaza sie z trwala tozsamoscia komentarza, a wybor watku jest
 * zwiazany z odciskiem jego tresci. Czego nie da sie odnalezc, tego eksport nie wypuszcza.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, call, inspect, loadParts, openCase, partText, reopenCase, workingParts, type Case } from './helpers';

const NAME = 'mec. Anna Nowak';
interface Thread { id: string; stableId?: string; fingerprint?: string; author: string; body: string; internal?: boolean; replies: Array<{ id: string; author: string; body: string }> }
const threadsOf = async (c: Case): Promise<Thread[]> => (await inspect(c)).comments as unknown as Thread[];
const commentCount = (xml: string): number => (xml.match(/<w:comment\b/g) ?? []).length;
const keyOf = (thread: Thread): string => thread.stableId ?? thread.id;

async function lawyerComment(c: Case, anchorIndex: number, body: string): Promise<void> {
  const { anchors } = await inspect(c);
  const anchor = anchors[anchorIndex];
  await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body, category: 'risk' });
}

async function assistantComment(c: Case, anchorIndex: number, body: string): Promise<void> {
  const { anchors } = await inspect(c);
  const anchor = anchors[anchorIndex];
  const answer = await call(c, 'propose_comment', { anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body, category: 'risk' });
  assert.equal(answer.status, 'applied', answer.reason);
}

/** What the window does on save: the package comes back with every comment number moved (w:id of comments, ranges and references). */
async function renumberedByWindow(c: Case, shift = 40): Promise<Uint8Array> {
  const { bytes } = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(bytes);
  const move = (xml: string): string => xml
    .replace(/(<w:comment\b[^>]*?\sw:id=")(\d+)(")/g, (_m, a: string, n: string, z: string) => `${a}${Number(n) + shift}${z}`)
    .replace(/(<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*?\sw:id=")(\d+)(")/g, (_m, a: string, n: string, z: string) => `${a}${Number(n) + shift}${z}`);
  for (const name of ['word/comments.xml', 'word/document.xml']) zip.file(name, move(await zip.file(name)!.async('string')));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

// R4j: marks and thread selections need the paraId identity, which only the folio engine writes (the refusal on ooxml is tested in r4j-explicit-identity).
for (const engine of ENGINES.filter((candidate) => candidate === 'folio')) {
  test(`[${engine}] R4h A B5 a comment marked internal keeps its mark when the window renumbers the comments and saves`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await lawyerComment(c, 0, 'Prywatna notatka prawnika.');
    await lawyerComment(c, 1, 'Uwaga do przekazania drugiej stronie.');
    const mine = (await threadsOf(c)).find((thread) => thread.body.includes('Prywatna'))!;
    await c.hub.setCommentInternal(c.docId, keyOf(mine), true);

    const { docRevision } = await c.hub.getWorkingCopy(c.docId);
    const saved = await c.hub.editorSave(c.docId, docRevision, await renumberedByWindow(c));
    assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
    const again = await reopenCase(c);
    const after = await threadsOf(again);
    const badge = after.find((thread) => thread.body.includes('Prywatna'))!;
    assert.equal(badge.internal, true, 'the panel still shows the mark');
    assert.notEqual(badge.id, mine.id, 'the package number did change');

    const out = await again.hub.exportForClient(again.docId, 'redline', NAME, { assistantComments: 'include' });
    const comments = partText(await loadParts(fs.readFileSync(out.outputPath)), 'word/comments.xml');
    assert.equal(comments.includes('Prywatna notatka'), false, 'the internal comment stays out after the renumbering');
    assert.ok(comments.includes('Uwaga do przekazania'));

    await again.hub.setCommentInternal(again.docId, badge.id, false);
    assert.equal((await threadsOf(again)).find((thread) => thread.body.includes('Prywatna'))?.internal, undefined, 'clearing by the new id works');
    const open = await again.hub.exportForClient(again.docId, 'redline', NAME, { assistantComments: 'include' });
    assert.ok(partText(await loadParts(fs.readFileSync(open.outputPath)), 'word/comments.xml').includes('Prywatna notatka'));
  });

  test(`[${engine}] R4h A B5 a mark that cannot be found any more fails closed: the redline export is refused with a sentence`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await lawyerComment(c, 0, 'Prywatna notatka prawnika.');
    const mine = (await threadsOf(c)).find((thread) => thread.body.includes('Prywatna'))!;
    await c.hub.setCommentInternal(c.docId, keyOf(mine), true);
    // The window rewrites the comment (other text, other number, a new paragraph without the old paraId): nothing identifies it as the marked one.
    const { bytes, docRevision } = await c.hub.getWorkingCopy(c.docId);
    const zip = await JSZip.loadAsync(bytes);
    zip.file('word/comments.xml', (await zip.file('word/comments.xml')!.async('string')).replace(/\sw14:paraId="[^"]*"/g, '').replace('Prywatna notatka prawnika.', 'Zupełnie inny tekst.').replace(/(<w:comment\b[^>]*?\sw:id=")(\d+)(")/, (_m, a: string, n: string, z: string) => `${a}${Number(n) + 70}${z}`));
    zip.file('word/document.xml', (await zip.file('word/document.xml')!.async('string')).replace(/(<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*?\sw:id=")(\d+)(")/g, (_m, a: string, n: string, z: string) => `${a}${Number(n) + 70}${z}`));
    const saved = await c.hub.editorSave(c.docId, docRevision, await zip.generateAsync({ type: 'uint8array' }));
    assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
    const lists = await inspect(c) as unknown as { clientExportBlockers: string[] };
    const sentence = /Komentarz oznaczony jako wewnętrzny nie został odnaleziony w pliku/;
    assert.ok(lists.clientExportBlockers.some((entry) => sentence.test(entry)), JSON.stringify(lists.clientExportBlockers));
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' }), sentence);
    assert.equal(fs.existsSync(`${c.dir}/umowa-lo.klient.docx`), false, 'nothing was written');
  });

  test(`[${engine}] R4h A D6 a selection of threads is bound to the thread, not to a package number: a replacement with the same number is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await assistantComment(c, 0, 'Strategia: oryginał.');
    await assistantComment(c, 1, 'Strategia: drugi.');
    const first = (await threadsOf(c)).find((thread) => thread.body.includes('oryginał'))!;
    const fingerprints = { [keyOf(first)]: first.fingerprint ?? '' };
    assert.ok(first.fingerprint, 'the snapshot gives the fingerprint of the thread');

    const ok = await c.hub.exportForClient(c.docId, 'redline', NAME, { includeAssistantCommentIds: [keyOf(first)], includeAssistantCommentFingerprints: fingerprints } as never);
    assert.equal(commentCount(partText(await loadParts(fs.readFileSync(ok.outputPath)), 'word/comments.xml')), 1);
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { includeAssistantCommentIds: [keyOf(first)] } as never), /odcisk/);

    // Delete the thread, then write a replacement: it may take the package number of the deleted one.
    await c.hub.deleteAssistantCommentThread(c.docId, keyOf(first), true);
    await assistantComment(c, 0, 'Strategia: zamiennik zajmujący numer.');
    await assert.rejects(
      () => c.hub.exportForClient(c.docId, 'redline', NAME, { includeAssistantCommentIds: [keyOf(first)], includeAssistantCommentFingerprints: fingerprints } as never),
      /Nie ma komentarza Asystenta o identyfikatorze|Wątek komentarzy zmienił się po wyborze/,
    );
    const replacement = (await threadsOf(c)).find((thread) => thread.body.includes('zamiennik'))!;
    await assert.rejects(
      () => c.hub.exportForClient(c.docId, 'redline', NAME, { includeAssistantCommentIds: [keyOf(replacement)], includeAssistantCommentFingerprints: { [keyOf(replacement)]: fingerprints[keyOf(first)] } } as never),
      /Wątek komentarzy zmienił się po wyborze/,
    );
    void workingParts;
  });
}

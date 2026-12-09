/**
 * R4h A (wzorzec Docxodus: watek komentarzy laczy w14:paraId akapitu komentarza, nie w:id): komentarz z paraId zachowuje tozsamosc,
 * gdy okno przenumeruje w:id i zmieni jego tresc. Powtorzony paraId w pakiecie i paraId od 0x80000000 nie sluza do rozpoznawania
 * (sprawdzamy sami, bo walidator duplikatow nie wylapie).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, inspect, loadParts, openCase, partText, type Case } from './helpers';

const NAME = 'mec. Anna Nowak';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const REFUSAL = /Komentarz oznaczony jako wewnętrzny nie został odnaleziony w pliku/;
interface Thread { id: string; stableId?: string; body: string; internal?: boolean }
const threadsOf = async (c: Case): Promise<Thread[]> => (await inspect(c)).comments as unknown as Thread[];

async function lawyerComment(c: Case, anchorIndex: number, body: string): Promise<void> {
  const { anchors } = await inspect(c);
  await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, anchorId: anchors[anchorIndex].anchorId, quote: anchors[anchorIndex].visibleText.slice(0, 6), body, category: 'risk' });
}

/** Rewrites the comments part as the window does: paraIds given to the comments in order, optionally the numbers moved and a text changed. */
async function saveComments(c: Case, paraIds: string[], options: { shift?: number; replace?: [string, string]; expectRefusal?: boolean } = {}): Promise<void> {
  const { bytes, docRevision } = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(bytes);
  let comments = await zip.file('word/comments.xml')!.async('string');
  if (!comments.includes(`xmlns:w14="${W14}"`)) comments = comments.replace(/<w:comments\b/, `<w:comments xmlns:w14="${W14}"`);
  let index = 0;
  comments = comments.replace(/<w:comment\b[\s\S]*?<\/w:comment>/g, (comment) => {
    const id = paraIds[index++];
    if (!id) return comment;
    // The paraId the engine wrote (folio does) is replaced by the one given.
    return comment.replace(/\sw14:paraId="[^"]*"/g, '').replace(/<w:p(?=[\s>])/, `<w:p w14:paraId="${id}"`);
  });
  let document = await zip.file('word/document.xml')!.async('string');
  if (options.shift) {
    const shift = options.shift;
    const move = (xml: string): string => xml.replace(/(<w:comment(?:RangeStart|RangeEnd|Reference)?\b[^>]*?\sw:id=")(\d+)(")/g, (_m, a: string, n: string, z: string) => `${a}${Number(n) + shift}${z}`);
    comments = move(comments);
    document = move(document);
  }
  if (options.replace) comments = comments.replace(options.replace[0], options.replace[1]);
  zip.file('word/comments.xml', comments);
  zip.file('word/document.xml', document);
  const saved = await c.hub.editorSave(c.docId, docRevision, await zip.generateAsync({ type: 'uint8array' }));
  if (options.expectRefusal) {
    assert.equal(saved.status, 'rejected');
    assert.match('reason' in saved ? saved.reason : '', /w14:paraId/, 'the save that changes the paraId of a comment is refused with the reason');
    return;
  }
  assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
}

const CHANGED: [string, string] = ['Prywatna notatka prawnika.', 'Prywatna notatka prawnika, poprawiona w oknie.'];

async function markedThenMovedAndChanged(c: Case): Promise<{ before: Thread }> {
  await lawyerComment(c, 0, 'Prywatna notatka prawnika.');
  await lawyerComment(c, 1, 'Uwaga do przekazania drugiej stronie.');
  const mine = (await threadsOf(c)).find((thread) => thread.body.includes('Prywatna'))!;
  await c.hub.setCommentInternal(c.docId, mine.stableId ?? mine.id, true);
  await saveComments(c, [], { shift: 40, replace: CHANGED });
  return { before: mine };
}

// R4j: marks and thread selections need the paraId identity, which only the folio engine writes (the refusal on ooxml is tested in r4j-explicit-identity).
for (const engine of ENGINES.filter((candidate) => candidate === 'folio')) {
  test(`[${engine}] R4h A a comment keeps its identity (its own paraId) when the window moves its number and changes its text`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const { before } = await markedThenMovedAndChanged(c);
    const after = (await threadsOf(c)).find((thread) => thread.body.includes('poprawiona w oknie'))!;
    assert.ok(after, 'the changed comment is there');
    assert.notEqual(after.id, before.id, 'the number moved');
    assert.equal(after.internal, true, 'the mark followed the paraId although number and text changed');
    const out = await c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' });
    const text = partText(await loadParts(fs.readFileSync(out.outputPath)), 'word/comments.xml');
    assert.equal(text.includes('Prywatna notatka'), false);
    assert.ok(text.includes('Uwaga do przekazania'));
  });

  test(`[${engine}] R4h A a save that gives two comments the same paraId is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await lawyerComment(c, 0, 'Prywatna notatka prawnika.');
    await lawyerComment(c, 1, 'Uwaga do przekazania drugiej stronie.');
    await saveComments(c, ['3C4D5E6F', '3C4D5E6F'], { expectRefusal: true });
  });

  test(`[${engine}] R4h A a save that gives a comment a paraId from 0x80000000 up is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await lawyerComment(c, 0, 'Prywatna notatka prawnika.');
    await lawyerComment(c, 1, 'Uwaga do przekazania drugiej stronie.');
    await saveComments(c, ['90000001', 'A0000002'], { expectRefusal: true });
  });
}

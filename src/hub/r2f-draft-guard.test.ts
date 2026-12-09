/**
 * R2f (item 2): in draft mode a foreign comment's markers must move exactly as far as the edit moved the text. A
 * serializer that leaves them at their old offsets (so the comment covers different text) is refused.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { call, inspect, openCase } from '../../tests/acceptance/helpers';
import { a1WithForeignComment } from '../../tests/acceptance/commented-a1';
import type { EngineSession } from '../core/engine-session';

const foreign = 'nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (Recenzent Testowy) w miejscu p_002.';

test('R2f folio (item 2): draft mode, markers left at their old offsets after an edit before the comment are refused', async (t) => {
  const c = await openCase('folio', 'a1-lo', undefined, await a1WithForeignComment());
  t.after(c.cleanup);
  await c.hub.setWorkMode(c.docId, 'draft');
  const session = (c.hub as unknown as { sessions: Map<string, EngineSession> }).sessions.get(c.docId)!;
  const serialize = session.serialize.bind(session);
  let mutated = false;
  session.serialize = async () => {
    const zip = await JSZip.loadAsync(await serialize());
    const xml = await zip.file('word/document.xml')!.async('string');
    // Correct after "Żetony" → "ŻetonyX": the comment covers "czekają w" (offsets 8–17). The mutant keeps 7–16.
    const next = xml.replace(
      '<w:r><w:rPr/><w:t xml:space="preserve"> </w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:rPr/><w:t>czekają w</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>',
      '<w:commentRangeStart w:id="0"/><w:r><w:rPr/><w:t xml:space="preserve"> </w:t></w:r><w:r><w:rPr/><w:t xml:space="preserve">czekają </w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r><w:r><w:rPr/><w:t>w</w:t></w:r>',
    );
    mutated ||= next !== xml;
    zip.file('word/document.xml', next);
    return zip.generateAsync({ type: 'uint8array' });
  };
  const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'Żetony', occurrence: 1, newText: 'ŻetonyX', reason: 'Test.' });
  session.serialize = serialize;
  assert.ok(mutated, 'the mutant left the markers at their old offsets');
  assert.equal(answer.reason, foreign);
});

test('R2f folio (item 2): draft mode, the same edit without the mutant is applied and the comment still covers "czekają w"', async (t) => {
  const c = await openCase('folio', 'a1-lo', undefined, await a1WithForeignComment());
  t.after(c.cleanup);
  await c.hub.setWorkMode(c.docId, 'draft');
  const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'Żetony', occurrence: 1, newText: 'ŻetonyX', reason: 'Test.' });
  assert.equal(answer.status, 'applied', answer.reason);
  assert.equal((await inspect(c)).anchors.find((a) => a.anchorId === 'p_002')!.visibleText, 'ŻetonyX czekają w kasetce.');
});

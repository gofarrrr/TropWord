/**
 * R7a-3: Word zapisuje znacznik wlasnego komentarza (przebieg z w:annotationRef w comments.xml) ze stylem znakowym o
 * identyfikatorze zalezym od pliku: "a5" w pliku z Worda w innej wersji jezykowej, "Odwoaniedokomentarza" w polskim
 * Wordzie. folio przy zapisie czesci komentarzy zastepuje ten styl stylem "CommentReference". Straznik cudzych elementow
 * uznawal to za zmiane cudzego komentarza i odmawial KAZDEGO nowego komentarza w akapicie, w ktorym stoi komentarz
 * z Worda ("ta operacja zmieniłaby zmianę lub komentarz innego autora"). Wyglad znacznika (glif odwolania) nie jest
 * trescia komentarza; tresc, autor, data i zakres komentarza maja zostac bez zmian.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, inspect, loadParts, openCase, partText } from './helpers';

const word = (name: string): Buffer => fs.readFileSync(path.join(import.meta.dirname, '..', 'fixtures', 'word', `${name}.docx`));

/** The same file with the comment mark in the style a Polish Word names it. */
async function polishStyle(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(word('komentarz-poi'));
  for (const part of ['word/comments.xml', 'word/document.xml']) {
    const xml = await zip.file(part)!.async('string');
    zip.file(part, xml.replace(/<w:rStyle w:val="a5"\/>/g, '<w:rStyle w:val="Odwoaniedokomentarza"/>'));
  }
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

for (const engine of ENGINES) {
  for (const [label, bytes] of [['a5 (the file as Word wrote it)', () => word('komentarz-poi')], ['Odwoaniedokomentarza (Polish Word)', polishStyle]] as const) {
    test(`[${engine}] R7a-3 a comment can be added in a paragraph that holds a Word comment whose mark has the style ${label}`, async (t) => {
      const c = await openCase(engine, 'komentarz-poi', LAWYER, await bytes());
      t.after(c.cleanup);
      const answer = await call(c, 'propose_comment', { anchorId: 'p_001', quote: 'this', body: 'Uwaga testowa.', category: 'question' });
      assert.equal(answer.status, 'applied', answer.reason);
      await c.hub.saveWorkingCopy(c.docId);
      const comments = partText(await loadParts(fs.readFileSync(c.workingPath)), 'word/comments.xml');
      assert.match(comments, /w:author="poi"/, 'the foreign comment is still there');
      assert.match(comments.replace(/<[^>]+>/g, ''), /comment content/, 'with its text');
      const shown = (await inspect(c)).comments;
      assert.deepEqual(shown.map((comment) => comment.author).sort(), ['Asystent', 'poi']);
    });
  }
}

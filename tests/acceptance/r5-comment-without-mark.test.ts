/**
 * R5-1: a foreign comment written without the reference mark (`<w:annotationRef/>`, which python-docx, the sample contracts
 * of the hub and some converters leave out) made folio refuse EVERY later write of the document: folio gives the comment
 * paragraph the mark run when it saves, and the guard of foreign changes took the new run for a change of the other author's
 * comment ("ta operacja zmieniłaby zmianę lub komentarz innego autora ... w miejscu komentarz"). R7a-3 and R7a-B4 had
 * dealt only with a mark that was there and whose character style differed.
 *
 * The mark is a hint for the comment pane, not words of the comment. Adding or removing the run that holds only it is not a
 * change of the comment; every other run, property and word still is (the last test).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { canonicalForeignXml } from '../../src/core/foreign-invariant';
import { validPackage } from '../helpers/valid-package';
import { ENGINES, call, inspect, openCase, partText, workingParts } from './helpers';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const comment = (mark: string) =>
  `<w:comment w:id="1" w:author="Anna Nowak" w:date="2026-01-02T10:00:00Z" w:initials="AN"><w:p>${mark}<w:r><w:t>Uwaga Anny do pierwszego akapitu.</w:t></w:r></w:p></w:comment>`;

async function documentWithComment(mark: string): Promise<Buffer> {
  return validPackage({
    'word/document.xml': `${HEAD}<w:document ${W}><w:body>` +
      `<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Pierwszy akapit umowy o dzieło.</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>` +
      `<w:p><w:r><w:t>Drugi akapit umowy z kwotą 1000 PLN i terminem 14 dni.</w:t></w:r></w:p></w:body></w:document>`,
    'word/comments.xml': `${HEAD}<w:comments ${W}>${comment(mark)}</w:comments>`,
  });
}

for (const engine of ENGINES) {
  for (const [label, mark] of [['no reference mark', ''], ['a reference mark without a style', '<w:r><w:annotationRef/></w:r>']] as const) {
    test(`[${engine}] R5-1 a new comment and an edit are applied next to a foreign comment with ${label}`, async (t) => {
      const c = await openCase(engine, 'a1-lo', 'r.pr. Jan Kowalski', await documentWithComment(mark));
      t.after(c.cleanup);
      const { anchors } = await inspect(c);
      const second = anchors.find((anchor) => /Drugi akapit/.test(anchor.visibleText))!;
      const commented = await call(c, 'propose_comment', { anchorId: second.anchorId, quote: 'Drugi akapit', body: 'Pytanie asystenta.', category: 'question' });
      assert.equal(commented.status, 'applied', commented.reason);
      const edited = await call(c, 'propose_edit', { anchorId: second.anchorId, oldText: '1000 PLN', occurrence: 1, newText: '2000 PLN', reason: 'Test.' });
      assert.equal(edited.status, 'applied', edited.reason);
      const comments = partText(await workingParts(c), 'word/comments.xml');
      assert.match(comments, /Uwaga Anny do pierwszego akapitu\./);
      assert.match(comments, /w:author="Anna Nowak"/);
    });
  }
}

test('R5-1 only the run that holds nothing but the mark is ignored in the identity of a comment', () => {
  const identity = (mark: string) => canonicalForeignXml(comment(mark));
  const none = identity('');
  assert.equal(identity('<w:r><w:annotationRef/></w:r>'), none, 'a bare mark');
  assert.equal(identity('<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>'), none, 'a mark with a style');
  assert.equal(identity('<w:r><w:rPr><w:rStyle w:val="a5"/></w:rPr><w:annotationRef/></w:r>'), none, 'a mark with the style of another language');
  assert.notEqual(identity('<w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:annotationRef/></w:r>'), none, 'a mark that carries a colour is another run');
  assert.notEqual(identity('<w:r><w:annotationRef/><w:t>x</w:t></w:r>'), none, 'a run with text next to the mark');
  assert.notEqual(canonicalForeignXml(comment('').replace('Uwaga Anny', 'Uwaga Piotra')), none, 'a changed word');
  assert.notEqual(canonicalForeignXml(comment('').replace('w:author="Anna Nowak"', 'w:author="Piotr"')), none, 'a changed author');
});


/**
 * R4h B4: the export screen shows the start of each hidden text with its place before the lawyer picks "keep" or "remove",
 * and its sentence says which kinds of text were checked.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';

test('R4h B4 the hidden text fieldset lists the previews with their places', () => {
  const html = renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx', defaultAuthor: 'r.pr. Jan Kowalski', openVerificationFlags: 0, trackedChanges: [], comments: [],
    assistantCommentCount: 0, initialMode: 'redline',
    hiddenText: { places: 2, locations: ['treść główna: 1', 'nagłówek (word/header1.xml): 1'], message: 'x', fingerprint: 'f', previews: ['treść główna: „TAJNE-A…”', 'nagłówek (word/header1.xml): „TAJNE-B”'] },
    onClose: () => undefined, onExport: () => Promise.reject(new Error('nie')),
    onAcceptChange: () => Promise.resolve(), onRejectChange: () => Promise.resolve(), onAcceptAllByAuthor: () => Promise.resolve(), onRejectAllByAuthor: () => Promise.resolve(),
  }));
  assert.match(html, /id="hidden-text-previews"/);
  assert.ok(html.includes('treść główna: „TAJNE-A…”'));
  assert.ok(html.includes('nagłówek (word/header1.xml): „TAJNE-B”'));
  assert.ok(html.includes('tekst, tekst usunięty, kody pól, symbole i tekst równań'));
});

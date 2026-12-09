/**
 * R4g D6/D9: the export screen lists the threads of the assistant, none picked by default; a thread is picked as a whole
 * (the sentence names the replies of other authors that go with it), and the options the screen sends name the picked threads.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import { exportOptionsWithConfirmation } from '../core/export-gate';
import type { CommentThread } from '../core/types';

const thread = (id: string, author: string, body: string, replies: CommentThread['replies'] = []): CommentThread => ({
  id, anchorId: 'p_001', quote: '', author, initials: 'A', date: '2026-01-01T00:00:00Z', body, category: 'risk', replies,
});

const comments = [
  thread('c_1', 'Asystent', 'Strategia: ustąpić przy 15%.', [{ id: 'c_2', author: 'r.pr. Jan Kowalski', initials: 'JK', date: '2026-01-01T00:00:00Z', body: 'Zgoda.' }]),
  thread('c_3', 'Asystent', 'Drugi komentarz.'),
  thread('c_4', 'Anna Nowak', 'Uwaga innego autora.'),
];

test('R4g D6 D9 the redline screen lists each thread of the assistant, none picked, and names the replies of other authors', () => {
  const html = renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx', defaultAuthor: 'r.pr. Jan Kowalski', openVerificationFlags: 0, trackedChanges: [], comments,
    assistantCommentCount: 2, initialMode: 'redline',
    onClose: () => undefined, onExport: () => Promise.reject(new Error('nie')),
    onAcceptChange: () => Promise.resolve(), onRejectChange: () => Promise.resolve(), onAcceptAllByAuthor: () => Promise.resolve(), onRejectAllByAuthor: () => Promise.resolve(),
  }));
  assert.match(html, /id="include-thread-c_1"/);
  assert.match(html, /id="include-thread-c_3"/);
  assert.doesNotMatch(html, /id="include-thread-c_4"/, 'a thread of another author is not offered');
  assert.doesNotMatch(html, /id="include-thread-c_\d"[^>]*checked/, 'none is picked by default');
  // R4k: the count is of ALL comments of the thread (the assistant's root and one reply of a lawyer are two).
  assert.match(html, /komentarze w wątku: 2, w tym odpowiedzi innych autorów: 1/);
  assert.match(html, /Drugi komentarz\.” \(komentarze w wątku: 1\)/);
  assert.match(html, /wątek idzie w całości, razem z odpowiedziami/);
});

test('R4g D6 the options the screen sends name the picked threads, and all or none keep the old values', () => {
  const base = { mode: 'redline' as const, flagged: { changeIds: [], docRevision: 1 }, confirmation: null };
  assert.deepEqual(exportOptionsWithConfirmation({ ...base, includeAssistantComments: false, includeThreadIds: ['c_1'], includeThreadFingerprints: { c_1: 'abc' } }), { includeAssistantCommentIds: ['c_1'], includeAssistantCommentFingerprints: { c_1: 'abc' } });
  assert.deepEqual(exportOptionsWithConfirmation({ ...base, includeAssistantComments: false, includeThreadIds: [] }), { assistantComments: 'exclude' });
  assert.deepEqual(exportOptionsWithConfirmation({ ...base, includeAssistantComments: true, includeThreadIds: ['c_1'] }), { assistantComments: 'include' });
});

test('R4g B4 the screen shows the hidden text, keeps the sentence as a blocker until the lawyer decides and sends the decision with its fingerprint', () => {
  const hiddenText = { places: 2, locations: ['treść główna: 1', 'stopka (word/footer1.xml): 1'], message: 'Dokument zawiera tekst ukryty (liczba miejsc: 2).', fingerprint: 'abc' };
  const html = renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx', defaultAuthor: 'r.pr. Jan Kowalski', openVerificationFlags: 0, trackedChanges: [], comments: [],
    clientExportBlockers: [hiddenText.message], hiddenText, initialMode: 'redline',
    onClose: () => undefined, onExport: () => Promise.reject(new Error('nie')),
    onAcceptChange: () => Promise.resolve(), onRejectChange: () => Promise.resolve(), onAcceptAllByAuthor: () => Promise.resolve(), onRejectAllByAuthor: () => Promise.resolve(),
  }));
  assert.match(html, /Tekst ukryty w dokumencie \(liczba miejsc: 2\)/);
  assert.match(html, /id="hidden-text-remove"/);
  assert.match(html, /id="hidden-text-keep"/);
  assert.match(html, /Dokument zawiera tekst ukryty \(liczba miejsc: 2\)\./, 'the blocker stays until a decision');
  const button = html.match(/<button(?=\s)[^>]*\stype="submit"[^>]*>/)?.[0] ?? '';
  assert.match(button.replace(/"[^"]*"|'[^']*'/g, ''), /\sdisabled(?=[=\s>])/);
  const base = { mode: 'clean' as const, includeAssistantComments: false, flagged: { changeIds: [], docRevision: 1 }, confirmation: null };
  assert.deepEqual(exportOptionsWithConfirmation({ ...base, hiddenText: { action: 'remove', fingerprint: 'abc' } }), { confirmFlaggedAcceptance: false, hiddenText: { action: 'remove', fingerprint: 'abc' } });
  assert.deepEqual(exportOptionsWithConfirmation(base), { confirmFlaggedAcceptance: false });
});

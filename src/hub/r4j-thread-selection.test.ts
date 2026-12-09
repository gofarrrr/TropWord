/**
 * R4j E: the selection of a thread binds to the fingerprint the lawyer SAW when ticking. A thread that changes while the
 * dialog is open (a reply arrives) is unticked and marked "zmienił się — sprawdź ponownie"; a refreshed fingerprint is never
 * sent under the old tick.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import { threadSelection } from '../core/export-gate';
import type { CommentThread } from '../core/types';

const thread = (id: string, body: string, fingerprint: string, replies: CommentThread['replies'] = []): CommentThread => ({
  id, anchorId: 'p_001', quote: '', author: 'Asystent', initials: 'A', date: '2026-01-01T00:00:00Z', body, category: 'risk', replies, fingerprint, stableId: id,
});

test('R4j E a tick keeps the fingerprint the lawyer saw; a changed thread is not chosen and is reported as changed', () => {
  const seen = { cm_1: 'stary', cm_2: 'drugi' };
  const now = [{ id: 'cm_1', fingerprint: 'nowy' }, { id: 'cm_2', fingerprint: 'drugi' }, { id: 'cm_3', fingerprint: 'trzeci' }];
  const selection = threadSelection(seen, now);
  assert.deepEqual(selection.chosen, ['cm_2']);
  assert.deepEqual(selection.changed, ['cm_1']);
  assert.deepEqual(selection.fingerprints, { cm_2: 'drugi' }, 'never the refreshed fingerprint of cm_1');
  assert.deepEqual(threadSelection({ cm_9: 'x' }, now).chosen, [], 'a thread that is gone is dropped');
});

test('R4j E the dialog shows a thread that changed after the tick unticked, with the sentence, and does not send it', () => {
  const html = renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx', defaultAuthor: 'r.pr. Jan Kowalski', openVerificationFlags: 0, trackedChanges: [],
    comments: [thread('cm_1', 'Strategia: A.', 'nowy'), thread('cm_2', 'Strategia: B.', 'drugi')],
    assistantCommentCount: 2, initialMode: 'redline', initialSelection: { cm_1: 'stary', cm_2: 'drugi' },
    onClose: () => undefined, onExport: () => Promise.reject(new Error('nie')),
    onAcceptChange: () => Promise.resolve(), onRejectChange: () => Promise.resolve(), onAcceptAllByAuthor: () => Promise.resolve(), onRejectAllByAuthor: () => Promise.resolve(),
  }));
  assert.match(html, /<input id="include-thread-cm_1" type="checkbox"(?![^>]*checked)/);
  assert.match(html, /<input id="include-thread-cm_2" type="checkbox"[^>]*checked/);
  assert.ok(html.includes('zmienił się — sprawdź ponownie'));
  assert.ok(html.includes('Do drugiej strony pójdą wątki: 1 z 2'));
});

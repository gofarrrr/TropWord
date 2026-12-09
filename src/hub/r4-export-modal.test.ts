import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import { exportOptionsWithConfirmation, flagConfirmationStillHolds, flaggedChangeIds } from '../core/export-gate';
import type { ExportMode, ExportResult } from '../core/types';

/**
 * R4, the export screen: KOM-05 / A24 (the choice of the assistant comments, with their number), DEC-04 (the
 * confirmation goes to the hub), EKS-12 / A30 (the confirmation is void when flags are added; "ready to download" is
 * about the current file). Every sentence below is backed by a hub test that fails when the sentence is false:
 * tests/acceptance/r4-comments-choice.test.ts (the number and the choice) and r4-flag-gate.test.ts (the gate).
 */
const noop = () => Promise.resolve();

function modal(props: Record<string, unknown> = {}): string {
  return renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor: 'r.pr. Jan Kowalski',
    openVerificationFlags: 0,
    trackedChanges: [],
    initialMode: 'redline' as ExportMode,
    onClose: () => undefined,
    onExport: () => Promise.reject(new Error('eksport nie powinien ruszyć')),
    onAcceptChange: noop,
    onRejectChange: noop,
    onAcceptAllByAuthor: noop,
    onRejectAllByAuthor: noop,
    ...props,
  } as never));
}

const submitDisabled = (html: string): boolean => {
  const button = html.match(/<button(?=\s)[^>]*\stype="submit"[^>]*>/)?.[0] ?? '';
  return /\sdisabled(?=[=\s>])/.test(button.replace(/"[^"]*"|'[^']*'/g, ''));
};

test('R4 T-15 the redline screen gives the number of assistant comments and says they stay internal by default', () => {
  const html = modal({ assistantCommentCount: 2 });
  assert.match(html, /Komentarze Asystenta w tej wersji: 2\./);
  assert.match(html, /Domyślnie są wewnętrzne i nie trafią do drugiej strony\./);
  assert.match(html, /Dołącz komentarze Asystenta do wersji dla drugiej strony \(liczba komentarzy: 2\)/);
  assert.doesNotMatch(html, /zostaną wysłane do drugiej strony/);
  assert.doesNotMatch(html.match(/<input[^>]*include-assistant-comments[^>]*>/)?.[0] ?? '', /checked/, 'internal is the default');
});

test('R4 T-15 choosing to include them says exactly that they go to the other side, under the lawyer name', () => {
  const html = modal({ assistantCommentCount: 2, initialIncludeAssistantComments: true });
  assert.match(html, /Komentarze Asystenta \(liczba komentarzy: 2\) zostaną wysłane do drugiej strony pod nazwiskiem prawnika\./);
  assert.match(html.match(/<input[^>]*include-assistant-comments[^>]*>/)?.[0] ?? '', /checked/);
});

test('R4 T-15 a file with no assistant comment says so and offers no choice; the clean screen does not offer it either', () => {
  const none = modal({ assistantCommentCount: 0 });
  assert.match(none, /Liczba komentarzy Asystenta w pliku: 0\./);
  assert.doesNotMatch(none, /include-assistant-comments/);
  const clean = modal({ assistantCommentCount: 2, initialMode: 'clean' });
  assert.doesNotMatch(clean, /include-assistant-comments/);
});

test('R4 EKS-08 the button follows the list for the chosen comment option', () => {
  const lists = { clientExportBlockers: [], clientExportBlockersWithComments: ['Eksport z komentarzami Asystenta jest zablokowany: zdanie z hubu.'], assistantCommentCount: 2 };
  assert.equal(submitDisabled(modal(lists)), false);
  const withComments = modal({ ...lists, initialIncludeAssistantComments: true });
  assert.equal(submitDisabled(withComments), true);
  assert.match(withComments, /Eksport z komentarzami Asystenta jest zablokowany: zdanie z hubu\./);
});

const result = (mode: ExportMode): ExportResult => ({
  mode, outputFileName: mode === 'clean' ? 'Umowa.final.docx' : 'Umowa.klient.docx', outputPath: '/x', authorMappedFrom: 'Asystent',
  authorMappedTo: 'r.pr. Jan Kowalski', exportDateMinute: '2026-01-01T10:00:00Z', authorRemappedCount: 1, revisionDateUpdatedCount: 1,
  rsidStrippedCount: 0, originalSha256: 'a'.repeat(64), originalIntact: true, assistantLeakCount: 0,
  leakAudit: { passed: true, scannedFiles: 10, leaks: [], reported: [] }, sizeBytes: 2048, downloadUrl: '/api/documents/doc_1/export/redline/download',
  assistantCommentsExcluded: 2, assistantCommentsIncluded: 0,
});

test('R4 A30 "ready to download" is about the current file: after a change of the document the panel asks for a new export', () => {
  const current = modal({ initialResult: result('redline'), docRevision: 4, initialResultRevision: 4 });
  assert.match(current, /Pobierz Umowa\.klient\.docx/);
  assert.match(current, /Komentarze Asystenta pominięte w pliku: 2\./);
  const stale = modal({ initialResult: result('redline'), docRevision: 5, initialResultRevision: 4 });
  assert.doesNotMatch(stale, /Pobierz Umowa\.klient\.docx/);
  assert.match(stale, /Dokument zmienił się po wygenerowaniu tego pliku\. Wygeneruj go ponownie\./);
});

test('R4 A5 the panel reports words of the contract that matched the control list, and says that they do not block', () => {
  const reported = { ...result('redline'), leakAudit: { passed: true, scannedFiles: 10, leaks: [], reported: [
    { file: 'word/document.xml', pattern: 'Asystent', positionClass: 'text' as const, addedOccurrences: 1, forbiddenOccurrences: 0, exportCount: 1, originalCount: 0 },
  ] } };
  const html = modal({ initialResult: reported, docRevision: 1, initialResultRevision: 1 });
  assert.match(html, /W treści lub w nazwach stylów pliku występują ciągi z listy kontrolnej \(liczba par plik–ciąg: 1\)\. To nie blokuje eksportu\./);
});

test('R4 EKS-08 until the lists are known for this revision both exports stay off and the screen says what it waits for', () => {
  for (const initialMode of ['redline', 'clean'] as const) {
    const html = modal({ exportListsReady: false, initialMode });
    assert.equal(submitDisabled(html), true, initialMode);
    assert.match(html, /Sprawdzam, czy eksport jest możliwy…/);
  }
  assert.doesNotMatch(modal({ exportListsReady: true }), /Sprawdzam, czy eksport jest możliwy/);
  assert.equal(submitDisabled(modal({})), false, 'a screen that is given no information about the lists behaves as before');
});

const flaggedChange = (changeId: string, author = 'Asystent') => ({
  changeId, anchorId: 'p_001', locationLabel: 'Akapit 1', kind: 'edit', author, date: '2026-01-01T00:00:00Z', oldText: 'a', newText: 'b',
  reason: 'r', legalBasis: [], needsVerification: true, detectedCitations: ['art. 1 k.c.'], verifications: [], fingerprint: `f_${changeId}`,
});

test('R4b DEC-04 the confirmation is bound to the flagged change ids and to the revision the lawyer saw', () => {
  const at = (changeIds: string[], docRevision: number) => ({ changeIds, docRevision });
  assert.equal(flagConfirmationStillHolds(null, at(['chg_1'], 3)), false);
  assert.equal(flagConfirmationStillHolds(at(['chg_1'], 3), at(['chg_1'], 3)), true);
  assert.equal(flagConfirmationStillHolds(at(['chg_1'], 3), at(['chg_1', 'chg_2'], 3)), false, 'one more flagged change');
  assert.equal(flagConfirmationStillHolds(at(['chg_1'], 3), at(['chg_2'], 3)), false, 'another change in place of the confirmed one, the same count');
  assert.equal(flagConfirmationStillHolds(at(['chg_1'], 3), at(['chg_1'], 4)), false, 'the same change in another revision');
  const own = new Set(['Asystent', 'r.pr. Jan Kowalski']);
  assert.deepEqual(flaggedChangeIds([flaggedChange('chg_2'), flaggedChange('chg_1'), flaggedChange('chg_9', 'Anna Nowak'), { ...flaggedChange('chg_3'), needsVerification: false }], own), ['chg_1', 'chg_2']);
});

test('R4b DEC-04 the screen sends the ids and the revision that were confirmed, not the current ones', () => {
  const confirmation = { changeIds: ['chg_1'], docRevision: 3 };
  assert.deepEqual(
    exportOptionsWithConfirmation({ mode: 'clean', includeAssistantComments: false, flagged: { changeIds: ['chg_1'], docRevision: 3 }, confirmation }),
    { confirmFlaggedAcceptance: true, confirmedChangeIds: ['chg_1'], confirmedDocRevision: 3 },
  );
  assert.deepEqual(
    exportOptionsWithConfirmation({ mode: 'clean', includeAssistantComments: false, flagged: { changeIds: ['chg_1'], docRevision: 3 }, confirmation: null }),
    { confirmFlaggedAcceptance: false },
  );
  assert.deepEqual(
    exportOptionsWithConfirmation({ mode: 'clean', includeAssistantComments: false, flagged: { changeIds: [], docRevision: 3 }, confirmation: null }),
    { confirmFlaggedAcceptance: false },
  );
  assert.deepEqual(exportOptionsWithConfirmation({ mode: 'redline', includeAssistantComments: true, flagged: { changeIds: [], docRevision: 3 }, confirmation: null }), { assistantComments: 'include' });
});

test('R4b EKS-12 the screen switches the button off when the flagged changes or the revision are not those that were confirmed', () => {
  const trackedChanges = [flaggedChange('chg_1'), flaggedChange('chg_2')];
  const common = { openVerificationFlags: 2, initialMode: 'clean', trackedChanges, docRevision: 4 };
  assert.equal(submitDisabled(modal({ ...common, initialFlagConfirmation: { changeIds: ['chg_1', 'chg_2'], docRevision: 4, fingerprints: { chg_1: 'f_chg_1', chg_2: 'f_chg_2' } } })), false, 'confirmed for exactly these changes');
  assert.equal(submitDisabled(modal({ ...common, initialFlagConfirmation: { changeIds: ['chg_1'], docRevision: 4, fingerprints: { chg_1: 'f_chg_1' } } })), true, 'one more flagged change');
  assert.equal(submitDisabled(modal({ ...common, initialFlagConfirmation: { changeIds: ['chg_1', 'chg_3'], docRevision: 4, fingerprints: { chg_1: 'f_chg_1', chg_3: 'f_chg_3' } } })), true, 'another change in place of one');
  assert.equal(submitDisabled(modal({ ...common, initialFlagConfirmation: { changeIds: ['chg_1', 'chg_2'], docRevision: 3, fingerprints: { chg_1: 'f_chg_1', chg_2: 'f_chg_2' } } })), true, 'another revision');
  const source = fs.readFileSync(new URL('../components/ExportClientModal.tsx', import.meta.url), 'utf8');
  assert.match(source, /exportOptionsWithConfirmation\(/);
  assert.match(source, /flagConfirmationStillHolds\(/);
});

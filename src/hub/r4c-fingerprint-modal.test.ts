import test from 'node:test';
import assert from 'node:assert/strict';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import { exportOptionsWithConfirmation, flagConfirmationStillHolds } from '../core/export-gate';
import type { ExportMode } from '../core/types';

/**
 * R4c-C: the confirmation of the flagged changes is bound to their content (the fingerprint the hub sent with each change).
 * The hub side is tested in tests/acceptance/r4c-fingerprint.test.ts.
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

const flaggedChange = (changeId: string, fingerprint: string) => ({
  changeId, anchorId: 'p_001', locationLabel: 'Akapit 1', kind: 'edit', author: 'Asystent', date: '2026-01-01T00:00:00Z', oldText: 'a', newText: 'b',
  reason: 'r', legalBasis: [], needsVerification: true, detectedCitations: ['art. 1 k.c.'], verifications: [], fingerprint,
});

test('R4c-C the confirmation is bound to the content of the flagged changes: the same id and revision with another content is void', () => {
  const at = (fingerprints: Record<string, string>) => ({ changeIds: Object.keys(fingerprints).sort(), docRevision: 3, fingerprints });
  assert.equal(flagConfirmationStillHolds(at({ chg_1: 'aaa' }) as never, at({ chg_1: 'aaa' }) as never), true);
  assert.equal(flagConfirmationStillHolds(at({ chg_1: 'aaa' }) as never, at({ chg_1: 'bbb' }) as never), false, 'the text of the change changed');
  assert.equal(flagConfirmationStillHolds({ changeIds: ['chg_1'], docRevision: 3 } as never, at({ chg_1: 'aaa' }) as never), false, 'a confirmation without fingerprints');
  assert.deepEqual(
    exportOptionsWithConfirmation({ mode: 'clean', includeAssistantComments: false, flagged: at({ chg_1: 'bbb' }) as never, confirmation: at({ chg_1: 'aaa' }) as never }),
    { confirmFlaggedAcceptance: true, confirmedChangeIds: ['chg_1'], confirmedDocRevision: 3, confirmedFingerprints: { chg_1: 'aaa' } },
    'the screen sends the fingerprints that were confirmed, not the current ones',
  );
});

test('R4c-C the export screen switches the button off when the content under the same id and revision is not the confirmed one', () => {
  const at = (fingerprints: Record<string, string>) => ({ changeIds: Object.keys(fingerprints).sort(), docRevision: 3, fingerprints });
  const common = { openVerificationFlags: 1, initialMode: 'clean', trackedChanges: [flaggedChange('chg_1', 'bbb')], docRevision: 3 };
  assert.equal(submitDisabled(modal({ ...common, initialFlagConfirmation: at({ chg_1: 'bbb' }) })), false, 'the content that was confirmed');
  assert.equal(submitDisabled(modal({ ...common, initialFlagConfirmation: at({ chg_1: 'aaa' }) })), true, 'another content under the same id and revision');
});

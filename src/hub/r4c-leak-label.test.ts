import test from 'node:test';
import assert from 'node:assert/strict';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import type { ExportMode, ExportResult } from '../core/types';

/**
 * R4c-D: the number on the result panel is the number of ENTRIES of the scan that block the export, each entry a pair
 * "part of the package - forbidden string" (LeakEntry), not the number of occurrences of forbidden data. An entry can
 * stand for many occurrences (forbiddenOccurrences), so the old sentence "wystąpień niedozwolonych danych" was false.
 * The hub side: leakAudit.leaks is what blocks the export (hub-service refuses when it is not empty), and
 * assistantLeakCount is the number of those entries whose string is the name of the assistant (export-layer).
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

const entry = (file: string, pattern: string, occurrences: number) => ({
  file, pattern, positionClass: 'metadata' as const, addedOccurrences: occurrences, forbiddenOccurrences: occurrences, exportCount: occurrences, originalCount: 0,
});

const withLeaks = (leaks: ReturnType<typeof entry>[], assistantLeakCount: number): ExportResult => ({
  mode: 'redline', outputFileName: 'Umowa.klient.docx', outputPath: '/x', authorMappedFrom: 'Asystent',
  authorMappedTo: 'r.pr. Jan Kowalski', exportDateMinute: '2026-01-01T10:00:00Z', authorRemappedCount: 1, revisionDateUpdatedCount: 1,
  rsidStrippedCount: 0, originalSha256: 'a'.repeat(64), originalIntact: true, assistantLeakCount,
  leakAudit: { passed: leaks.length === 0, scannedFiles: 10, leaks, reported: [] }, sizeBytes: 2048, downloadUrl: '/api/documents/doc_1/export/redline/download',
  assistantCommentsExcluded: 0, assistantCommentsIncluded: 0,
} as ExportResult);

test('R4c-D the panel names the count what it is: the blocking findings of the scan (pairs part - string), not occurrences', () => {
  // Two findings with 7 and 5 occurrences between them: the count the panel gives is 2, so it must not say "occurrences".
  const html = modal({
    initialResult: withLeaks([entry('docProps/core.xml', 'Asystent', 7), entry('word/settings.xml', 'folio:', 5)], 1),
    docRevision: 1, initialResultRevision: 1,
  });
  assert.match(html, /Liczba blokujących wyników skanu pakietu \(pary część–ciąg\): <strong>2<\/strong>, w tym dotyczących nazwy „Asystent”: <strong>1<\/strong>\./);
  assert.doesNotMatch(html, /wystąpień niedozwolonych danych/);
});

test('R4c-D the panel of a file the scan passed gives the zero of the same count', () => {
  const html = modal({ initialResult: withLeaks([], 0), docRevision: 1, initialResultRevision: 1 });
  assert.match(html, /Liczba blokujących wyników skanu pakietu \(pary część–ciąg\): <strong>0<\/strong>, w tym dotyczących nazwy „Asystent”: <strong>0<\/strong>\./);
});

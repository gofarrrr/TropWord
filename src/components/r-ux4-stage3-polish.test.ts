import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type { CommentThread, LegalAuditReport, TrackedChangeSummary } from '../core/types';
import { LexDocxHubService } from '../hub/hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { buildActiveRevisionStyleCss, FOLIO_NON_BODY_SELECTOR } from './active-revision-style';
import { collapseCompanionParagraphMarks } from './review-flow';
import { ExportClientModal } from './ExportClientModal';
import { InspectorPanel, type ReviewHandoffExportInfo } from './InspectorPanel';

const noop = () => undefined;
const noopAsync = () => Promise.resolve();
const lawyer = 'r.pr. Jan Kowalski';

function makeChange(id: string, overrides: Partial<TrackedChangeSummary> = {}): TrackedChangeSummary {
  return {
    changeId: id,
    anchorId: `p_${id}`,
    locationLabel: `§ 1 (${id})`,
    kind: 'edit',
    author: 'Asystent',
    date: '2026-12-10T10:00:00Z',
    oldText: '14 dni',
    newText: '21 dni',
    reason: 'Wydłużenie terminu.',
    legalBasis: [],
    needsVerification: false,
    detectedCitations: [],
    verifications: [],
    ...overrides,
  };
}

function makeComment(id: string, author: string, body: string, fingerprint = `fp_${id}`): CommentThread {
  return {
    id,
    stableId: id,
    fingerprint,
    anchorId: 'p_001',
    quote: 'klauzula',
    author,
    initials: 'AS',
    date: '2026-12-10T10:00:00Z',
    body,
    category: 'risk',
    replies: [],
  };
}

function makeAudit(total: number, preSend: number, openVerificationFlags = 0): LegalAuditReport {
  return {
    docId: 'doc_1',
    docRevision: 1,
    generatedAt: '2026-12-10T10:00:00Z',
    checksRun: ['definitions', 'cross_refs', 'citations', 'pre_send'],
    crossRefSummary: {
      totalReferencesFound: 0,
      checkedReferences: 0,
      brokenReferences: 0,
      uncheckedReferences: 0,
      uncheckedAutoNumberedCount: 0,
      summarySentence: 'Nie znaleziono odesłań wewnętrznych.',
    },
    summary: {
      total,
      definitions: Math.max(0, total - preSend),
      crossRefs: 0,
      citations: 0,
      preSend,
      openVerificationFlags,
    },
    findings: [],
  };
}

test('Stage 3 #1a: FolioEngineSession populates revisionIds (both del & ins w:id) for body replacements and omits it for non-body/special changes', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-stage3-revids-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));

  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
      '<w:p><w:r><w:t>Termin płatności wynosi 14 dni od daty doręczenia.</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:rPr><w:del w:id="50" w:author="Anna Nowak" w:date="2026-12-10T09:00:00Z"/></w:rPr></w:pPr><w:r><w:t>Drugi akapit.</w:t></w:r></w:p>' +
      '</w:body></w:document>',
  );
  zip.file(
    'word/header1.xml',
    '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:ins w:id="60" w:author="Anna Nowak" w:date="2026-12-10T09:00:00Z"><w:r><w:t>Nagłówek</w:t></w:r></w:ins></w:p></w:hdr>',
  );
  fs.writeFileSync(
    path.join(dir, 'Umowa.docx'),
    await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }),
  );

  const hub = new LexDocxHubService(dir, lawyer, 'folio');
  t.after(() => hub.close());
  const opened = await hub.openDocument('Umowa.docx');
  const targetAnchor = opened.snapshot.anchors.find((a) => a.visibleText.includes('14 dni'));
  assert.ok(targetAnchor, 'expected target anchor');

  const res = (await hub.executeMcpTool('propose_edit', {
    docId: opened.docId,
    anchorId: targetAnchor.anchorId,
    oldText: '14 dni',
    newText: '21 dni',
    reason: 'Wydłużenie terminu płatności.',
  })) as { status: string; changeId?: string; reason?: string };
  assert.equal(res.status, 'applied', res.reason);

  const after = await hub.openDocument('Umowa.docx');
  const bodyReplacement = after.snapshot.trackedChanges.find(
    (c) => c.author === 'Asystent' && c.oldText.includes('14') && c.newText.includes('21'),
  );
  assert.ok(bodyReplacement, 'expected body replacement summary');
  assert.ok(Array.isArray(bodyReplacement.revisionIds), 'body replacement must include revisionIds');
  assert.equal(bodyReplacement.revisionIds!.length, 2, 'replacement spanning w:del + w:ins must include both numeric w:ids');
  assert.ok(bodyReplacement.revisionIds!.every((id) => Number.isInteger(id) && id >= 0));

  const headerChange = after.snapshot.trackedChanges.find((c) => c.partName === 'word/header1.xml');
  assert.ok(headerChange, 'expected header story change');
  assert.equal(headerChange.revisionIds, undefined, 'non-body story change must omit revisionIds');

  const paraMarkChange = after.snapshot.trackedChanges.find((c) => c.changeId.startsWith('part:'));
  if (paraMarkChange) {
    assert.equal(paraMarkChange.revisionIds, undefined, 'paragraph-mark part: change must omit revisionIds');
  }
});

test('Stage 3 #1a: buildActiveRevisionStyleCss scopes Trop P3 outline to body .layout-page-content and resets NON_BODY', () => {
  assert.equal(buildActiveRevisionStyleCss([]), '');
  assert.equal(buildActiveRevisionStyleCss([-1, Number.NaN, 1.5]), '');

  const css = buildActiveRevisionStyleCss([10, 11, 10]);
  assert.match(css, /\.lexdocx-folio \.layout-page \.layout-page-content \.docx-insertion\[data-revision-id="10"\]/);
  assert.match(css, /\.lexdocx-folio \.layout-page \.layout-page-content \.docx-deletion\[data-revision-id="10"\]/);
  assert.match(css, /\.lexdocx-folio \.layout-page \.layout-page-content \.docx-insertion\[data-revision-id="11"\]/);
  assert.match(css, /\.lexdocx-folio \.layout-page \.layout-page-content \.docx-deletion\[data-revision-id="11"\]/);
  assert.match(css, /outline:\s*1\.5px solid var\(--s-chk\);/);
  assert.match(css, /outline-offset:\s*1px;/);
  assert.match(css, /border-radius:\s*2px;/);
  assert.ok(css.includes(FOLIO_NON_BODY_SELECTOR), 'CSS must explicitly reset NON_BODY containers');
  assert.match(css, /outline:\s*none;/);
});

test('Stage 3 #4: ExportClientModal collapses comment threads by default, auto-expands when included/selected, and keeps blockers & overwrite outside <details>', () => {
  const comments = [
    makeComment('c_1', 'Asystent', 'Komentarz wewnętrzny 1.'),
    makeComment('c_2', 'Asystent', 'Komentarz wewnętrzny 2.'),
  ];
  const baseProps = {
    fileName: 'Umowa.docx',
    defaultAuthor: lawyer,
    openVerificationFlags: 0,
    trackedChanges: [] as TrackedChangeSummary[],
    comments,
    assistantCommentCount: 2,
    initialMode: 'redline' as const,
    onClose: noop,
    onExport: () => Promise.reject(new Error('no')),
    onAcceptChange: noopAsync,
    onRejectChange: noopAsync,
    onAcceptAllByAuthor: noopAsync,
    onRejectAllByAuthor: noopAsync,
  };

  // 1. Default (0 selected): <details> is collapsed and summary says 0 z 2 — pozostają wewnętrzne
  const collapsedHtml = renderToStaticMarkup(createElement(ExportClientModal, baseProps));
  assert.match(collapsedHtml, /<details data-testid="export-comment-threads-details"(?![^>]*\sopen)/);
  assert.ok(collapsedHtml.includes('Wybierz konkretne wątki (0 z 2 — pozostają wewnętrzne)'));

  // 2. Include all Assistant comments checked: <details> is auto-expanded and says Wysyłasz 2 z 2 komentarzy
  const allIncludedHtml = renderToStaticMarkup(
    createElement(ExportClientModal, { ...baseProps, initialIncludeAssistantComments: true }),
  );
  assert.match(allIncludedHtml, /<details data-testid="export-comment-threads-details"[^>]*\sopen/);
  assert.ok(allIncludedHtml.includes('Wybierz konkretne wątki (Wysyłasz 2 z 2 komentarzy)'));

  // 3. Individual thread picked: <details> is auto-expanded and says Wysyłasz 1 z 2 komentarzy
  const onePickedHtml = renderToStaticMarkup(
    createElement(ExportClientModal, { ...baseProps, initialSelection: { c_1: 'fp_c_1' } }),
  );
  assert.match(onePickedHtml, /<details data-testid="export-comment-threads-details"[^>]*\sopen/);
  assert.ok(onePickedHtml.includes('Wybierz konkretne wątki (Wysyłasz 1 z 2 komentarzy)'));

  // 4. Legal safety: foreign blockers & overwrite checkbox MUST appear outside <details>
  const blockerHtml = renderToStaticMarkup(
    createElement(ExportClientModal, {
      ...baseProps,
      clientExportBlockers: ['Blokada testowa klienta.'],
      initialDocxExists: { mode: 'redline', reason: 'Plik istnieje.', outputFileName: 'Umowa.klient.docx' },
    }),
  );
  const detailsEndIdx = blockerHtml.indexOf('</details>');
  const blockerIdx = blockerHtml.indexOf('Blokada testowa klienta.');
  const overwriteIdx = blockerHtml.indexOf('Nadpisz istniejący plik Umowa.klient.docx');
  assert.ok(detailsEndIdx > 0 && blockerIdx > detailsEndIdx, 'export blockers must stay outside <details>');
  assert.ok(overwriteIdx > detailsEndIdx, 'overwrite confirmation checkbox must stay outside <details>');
});

test('Stage 3 #3 & #1b: InspectorPanel renders calm review-handoff-card only for assistant scope with real audit/export info, and shows editor-focus-hint when ProseMirror has focus', () => {
  const baseInspectorProps = {
    comments: [] as CommentThread[],
    activeTab: 'changes' as const,
    activeChangeId: null as string | null,
    isAuditing: false,
    lawyerAuthor: lawyer,
    onChangeTab: noop,
    onJumpToAnchor: noop,
    onAcceptChange: noop,
    onRejectChange: noop,
    onAcceptAllAi: noop,
    onRunAudit: noop,
    onResolveComment: noop,
    onOpenExportModal: noop,
  };

  // 1. Clean completion (0 tracked changes): hand-off card with exact audit count + Export button
  const doneHtml = renderToStaticMarkup(
    createElement(InspectorPanel, {
      ...baseInspectorProps,
      trackedChanges: [],
      audit: makeAudit(4, 2, 0),
      exportInfo: { ready: true, openVerificationFlags: 0 } as ReviewHandoffExportInfo,
    }),
  );
  assert.ok(doneHtml.includes('data-testid="review-handoff-card"'));
  assert.ok(doneHtml.includes('Brak otwartych propozycji zmian'));
  assert.ok(doneHtml.includes('Wszystkie zmiany zostały rozstrzygnięte.'));
  assert.ok(doneHtml.includes('Uwagi audytu: 4 (przed wysłaniem: 2)'));
  assert.ok(doneHtml.includes('Otwórz audyt'));
  assert.ok(doneHtml.includes('Eksportuj dla klienta'));
  assert.ok(doneHtml.includes('Gotowe do wygenerowania pliku .klient.docx lub .final.docx.'));

  // 2. Foreign changes remaining + export blockers/warnings
  const foreignHtml = renderToStaticMarkup(
    createElement(InspectorPanel, {
      ...baseInspectorProps,
      trackedChanges: [makeChange('f1', { author: 'Kontrahent' }), makeChange('f2', { author: 'Kontrahent' })],
      audit: makeAudit(3, 0, 1),
      exportInfo: {
        ready: true,
        openVerificationFlags: 1,
        cleanExportBlockers: ['Zmiana innego autora.'],
        hiddenText: { places: 2, locations: ['treść główna: 2'], message: 'Ukryty tekst.', fingerprint: 'fp', previews: [] },
        missingFonts: [{ requested: 'Calibri', substitutedWith: 'Carlito' }],
      },
    }),
  );
  assert.ok(foreignHtml.includes('data-testid="review-handoff-card"'));
  assert.ok(foreignHtml.includes('Brak otwartych zmian Asystenta'));
  assert.ok(foreignHtml.includes('Wybierz „Wszystkie”, aby zobaczyć zmiany pozostałych autorów.'));
  assert.ok(foreignHtml.includes('Pokaż Wszystkie (2)'));
  assert.ok(foreignHtml.includes('Eksport czysty zablokowany (zmiany innych autorów)'));
  assert.ok(foreignHtml.includes('Wymaga potwierdzenia: do sprawdzenia (1)'));
  assert.ok(foreignHtml.includes('Ukryty tekst w dokumencie (2)'));
  assert.ok(foreignHtml.includes('Czcionki spoza zestawu PDF (1)'));

  // 3. NOT shown when text filter is active or scope !== 'assistant'
  const filteredHtml = renderToStaticMarkup(
    createElement(InspectorPanel, {
      ...baseInspectorProps,
      trackedChanges: [makeChange('a1')],
      audit: null,
      reviewSearch: 'nieistniejąca-fraza',
    }),
  );
  assert.equal(filteredHtml.includes('data-testid="review-handoff-card"'), false);
  assert.ok(filteredHtml.includes('Brak zmian pasujących do filtrów'));

  const allScopeHtml = renderToStaticMarkup(
    createElement(InspectorPanel, {
      ...baseInspectorProps,
      trackedChanges: [],
      audit: null,
      reviewScope: 'all',
    }),
  );
  assert.equal(allScopeHtml.includes('data-testid="review-handoff-card"'), false);

  // 4. Stage 3 #1b: editor-focus-hint appears on active card ONLY when editorHasFocus is true
  const focusedHtml = renderToStaticMarkup(
    createElement(InspectorPanel, {
      ...baseInspectorProps,
      trackedChanges: [makeChange('a1')],
      audit: null,
      activeChangeId: 'a1',
      editorHasFocus: true,
    }),
  );
  assert.ok(focusedHtml.includes('data-testid="editor-focus-hint"'));
  assert.ok(focusedHtml.includes('Kursor w dokumencie — kliknij panel lub naciśnij Esc, aby używać skrótów A / R'));

  const blurredHtml = renderToStaticMarkup(
    createElement(InspectorPanel, {
      ...baseInspectorProps,
      trackedChanges: [makeChange('a1')],
      audit: null,
      activeChangeId: 'a1',
      editorHasFocus: false,
    }),
  );
  assert.equal(blurredHtml.includes('data-testid="editor-focus-hint"'), false);
});

test('Hill-climb regression: collapseCompanionParagraphMarks hides redundant empty paragraph-mark card when sibling insert_paragraph exists, while keeping standalone marks', () => {
  const insertedPara: TrackedChangeSummary = makeChange('chg_15', {
    author: 'Asystent',
    anchorId: 'p_013',
    kind: 'insert_paragraph',
    oldText: '',
    newText: '3. Łączna odpowiedzialność…',
    needsVerification: true,
  });
  const companionMark: TrackedChangeSummary = makeChange('part:word/document.xml:w:ins:14', {
    author: 'Asystent',
    anchorId: 'p_013',
    kind: 'edit',
    oldText: '',
    newText: '',
    needsVerification: false,
  });
  const standaloneMark: TrackedChangeSummary = makeChange('part:word/document.xml:w:ins:99', {
    author: 'mec. Anna Nowak',
    anchorId: 'p_007',
    kind: 'edit',
    oldText: '',
    newText: '',
  });

  const collapsed = collapseCompanionParagraphMarks([insertedPara, companionMark, standaloneMark]);
  assert.deepEqual(
    collapsed.map((c) => c.changeId),
    ['chg_15', 'part:word/document.xml:w:ins:99'],
  );
});

test('Hill-climb P0 regression: demo .docx uses standard OOXML /word/people.xml ContentType and passes Porównaj wersje', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-p0-compare-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));

  const hub = new LexDocxHubService(dir, lawyer, 'folio');
  t.after(() => hub.close());
  await hub.ensureSampleContracts();

  const demoBytes = fs.readFileSync(path.join(dir, 'Umowa_wspolpracy_IT_2026.docx'));
  const zip = await JSZip.loadAsync(demoBytes);
  const contentTypes = await zip.file('[Content_Types].xml')!.async('string');
  assert.ok(
    contentTypes.includes('PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"'),
    'expected standard OpenXML ContentType for /word/people.xml',
  );
  assert.equal(
    contentTypes.includes('vnd.ms-word.people+xml'),
    false,
    'must not emit invalid vnd.ms-word.people+xml ContentType',
  );

  const cmp = await hub.compareWorkspaceDocuments({
    left: 'Umowa_wspolpracy_IT_2026.docx',
    right: 'Umowa_NDA_Kancelaria.docx',
    openChanges: { left: 'accept', right: 'accept' },
  });
  assert.equal(cmp.ok, true, cmp.ok ? '' : `compareWorkspaceDocuments failed: ${cmp.code}: ${cmp.reason}`);
  assert.ok(fs.existsSync(cmp.outputPath), 'expected generated redline .docx on disk');
});

test('Hill-climb P1 regression: hubClient.editorSave maps HTTP 400 deterministic refusals to rejected (no retry throw)', async (t) => {
  const { hubClient } = await import('../api/hub-client');
  const originalFetch = globalThis.fetch;
  t.after(() => {
    globalThis.fetch = originalFetch;
  });

  globalThis.fetch = (async () =>
    new Response(JSON.stringify({ error: 'Edycja w obrębie cudzej zmiany jest zabroniona.', docRevision: 7 }), {
      status: 400,
      headers: { 'Content-Type': 'application/json' },
    })) as typeof fetch;

  const outcome = await hubClient.editorSave('doc_1', 6, new ArrayBuffer(8));
  assert.equal(outcome.status, 'rejected');
  if (outcome.status === 'rejected') {
    assert.equal(outcome.docRevision, 7);
    assert.match(outcome.reason, /cudzej zmiany/i);
  }
});

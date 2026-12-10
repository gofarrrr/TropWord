import test from 'node:test';
import assert from 'node:assert/strict';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import JSZip from 'jszip';
import { ExportClientModal } from './ExportClientModal';
import { McpConnectModal } from './McpConnectModal';
import { RedlinePreviewPanel, redlineChangePlaceholder } from './RedlinePreviewPanel';
import { formatCompareEngineError } from '../core/compare-versions';
import { generateSampleDocxBytes } from '../core/sample-contracts';
import type { ExportPdfResult, TrackedChangeSummary } from '../core/types';

const noop = () => undefined;

test('QA-1 ExportClientModal pins single „Zapisz mimo to” button in footer when PDF warning requires confirmation', () => {
  const warningResult: ExportPdfResult = {
    ok: false,
    code: 'font_warnings',
    reason: 'Ostrzeżenie: dokument używa czcionki spoza zestawu PDF: „Georgia” → Tinos.',
    warnings: ['Ostrzeżenie: dokument używa czcionki spoza zestawu PDF: „Georgia” → Tinos.'],
    warningConfirmation: {
      fingerprint: 'a'.repeat(64),
      docRevision: 1,
      docId: 'doc_1',
      cleanContentSha256: 'b'.repeat(64),
    },
  };
  const html = renderToStaticMarkup(
    createElement(ExportClientModal, {
      fileName: 'Umowa.docx',
      defaultAuthor: 'r.pr. Jan Kowalski',
      openVerificationFlags: 0,
      trackedChanges: [],
      docRevision: 1,
      initialMode: 'clean',
      initialPdfResult: warningResult,
      initialPdfResultRevision: 1,
      onClose: noop,
      onExport: async () => { throw new Error('unused'); },
      onExportPdf: async () => warningResult,
      onAcceptChange: async () => undefined,
      onRejectChange: async () => undefined,
      onAcceptAllByAuthor: async () => undefined,
      onRejectAllByAuthor: async () => undefined,
    }),
  );

  // Exactly one „Zapisz mimo to” button, located inside the pinned footer (after Zamknij / Generuj .final.docx)
  const matches = html.match(/Zapisz mimo to/g) ?? [];
  assert.equal(matches.length, 1, 'Expected exactly one „Zapisz mimo to” button');
  assert.ok(html.indexOf('Generuj .final.docx') < html.indexOf('Zapisz mimo to'), '„Zapisz mimo to” must sit in the pinned footer');
  assert.doesNotMatch(html, />Zapisz PDF</, 'Idle „Zapisz PDF” button is replaced by „Zapisz mimo to” while warning is active');
});

test('QA-3 formatCompareEngineError translates raw DocxDiff empty-result error to actionable Polish', () => {
  const msg = formatCompareEngineError(new Error('DocxDiff comparison failed - empty result'));
  assert.doesNotMatch(msg, /DocxDiff/i);
  assert.doesNotMatch(msg, /empty result/i);
  assert.match(msg, /przyjmij je/);
  assert.match(msg, /odrzuć je/);

  const generic = formatCompareEngineError(new Error('DocxDiff comparison failed: unexpected token'));
  assert.doesNotMatch(generic, /DocxDiff/i);
  assert.match(generic, /przyjmij je/);
});

test('QA-4 RedlinePreviewPanel renders Polish placeholders instead of blank cards for empty-text revisions', () => {
  const emptyInsert: TrackedChangeSummary = {
    changeId: 'chg_empty_1',
    anchorId: 'p_011',
    locationLabel: 'p_011',
    author: 'r.pr. Jan Kowalski',
    date: '2026-12-09T12:00:00Z',
    kind: 'edit',
    oldText: '',
    newText: '',
    reason: '',
    legalBasis: [],
    needsVerification: false,
    detectedCitations: [],
    verifications: [],
  };
  const emptyParagraph: TrackedChangeSummary = {
    ...emptyInsert,
    changeId: 'chg_empty_2',
    kind: 'insert_paragraph',
  };

  assert.equal(redlineChangePlaceholder(emptyInsert), 'Zmiana znacznika akapitu lub formatowania');
  assert.equal(redlineChangePlaceholder(emptyParagraph), 'Wstawienie nowego akapitu');

  const html = renderToStaticMarkup(
    createElement(RedlinePreviewPanel, {
      fileName: 'umowa.redline.docx',
      trackedChanges: [emptyInsert, emptyParagraph],
      comments: [],
      activeChangeId: null,
      onJumpToAnchor: noop,
    }),
  );
  assert.match(html, /Zmiana znacznika akapitu lub formatowania/);
  assert.match(html, /Wstawienie nowego akapitu/);
});

test('QA-6 Demo IT contract stores threaded reply via commentsExtended.xml with zero [reply:] text markers', async () => {
  const samples = await generateSampleDocxBytes();
  const itSample = samples.find((s) => s.fileName === 'Umowa_wspolpracy_IT_2026.docx');
  assert.ok(itSample, 'Umowa_wspolpracy_IT_2026.docx must be generated');

  const zip = await JSZip.loadAsync(itSample.bytes);
  const commentsXml = await zip.file('word/comments.xml')?.async('string');
  const extendedXml = await zip.file('word/commentsExtended.xml')?.async('string');
  const relsXml = await zip.file('word/_rels/document.xml.rels')?.async('string');
  const ctXml = await zip.file('[Content_Types].xml')?.async('string');

  assert.ok(commentsXml, 'word/comments.xml must exist');
  assert.ok(extendedXml, 'word/commentsExtended.xml must exist');
  assert.equal(commentsXml.includes('[reply:'), false, 'No literal [reply:] prefix in word/comments.xml');
  assert.match(commentsXml, /w14:paraId="10000001"/);
  assert.match(commentsXml, /w14:paraId="10000002"/);
  assert.match(extendedXml, /w15:paraId="10000002"\s+w15:paraIdParent="10000001"/);
  assert.ok(relsXml?.includes('commentsExtended.xml'), 'document.xml.rels must link commentsExtended.xml');
  assert.ok(ctXml?.includes('/word/commentsExtended.xml'), '[Content_Types].xml must declare commentsExtended.xml');
});

test('QA-7 McpConnectModal uses plain Polish headings without FIFO or EADDRINUSE jargon', () => {
  for (const initialTab of ['runner', 'config'] as const) {
    const html = renderToStaticMarkup(
      createElement(McpConnectModal, {
        docId: 'doc_1',
        workspaceDir: '/sprawy/2026',
        defaultAuthor: 'r.pr. Jan Kowalski',
        logs: [],
        initialTab,
        onClose: noop,
        onExecuteTool: async () => ({}),
      }),
    );
    assert.match(html, /Połączenie z asystentem AI \(MCP\)/);
    assert.doesNotMatch(html, /FIFO/);
    assert.doesNotMatch(html, /EADDRINUSE/);
  }
});

import assert from 'node:assert/strict';
import test from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type { ExportPdfResult, TrackedChangeSummary } from '../core/types';
import { ExportClientModal } from './ExportClientModal';

const noop = () => undefined;
const noopAsync = async () => undefined;

function renderCleanModal(overrides: Record<string, unknown> = {}): string {
  return renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor: 'r.pr. Jan Kowalski',
    openVerificationFlags: 0,
    trackedChanges: [] as TrackedChangeSummary[],
    initialMode: 'clean',
    docRevision: 2,
    onClose: noop,
    onExport: () => Promise.reject(new Error('unused')),
    onExportPdf: () => Promise.reject(new Error('unused')),
    onAcceptChange: noopAsync,
    onRejectChange: noopAsync,
    onAcceptAllByAuthor: noopAsync,
    onRejectAllByAuthor: noopAsync,
    ...overrides,
  } as Parameters<typeof ExportClientModal>[0]));
}

test('R6c-UI1 ExportClientModal shows „Zapisz PDF” next to clean export and disables it when clean export is blocked', () => {
  const cleanHtml = renderCleanModal();
  assert.match(cleanHtml, /Generuj \.final\.docx/);
  assert.match(cleanHtml, /Zapisz PDF/);
  const pdfBtn = cleanHtml.match(/<button[^>]*>[^<]*(?:<[^>]+>[^<]*)*Zapisz PDF[\s\S]*?<\/button>/)?.[0] ?? '';
  assert.ok(pdfBtn.length > 0, 'Zapisz PDF button must be rendered in clean mode');
  assert.doesNotMatch(pdfBtn.replace(/"[^"]*"|'[^']*'/g, ''), /\sdisabled(?=[=\s>])/);

  // Redline mode does not show Zapisz PDF
  const redlineHtml = renderCleanModal({ initialMode: 'redline' });
  assert.doesNotMatch(redlineHtml, /Zapisz PDF/);

  // Blocked clean export disables Zapisz PDF as well
  const blockedHtml = renderCleanModal({
    cleanExportBlockers: ['Eksport czysty (.final.docx) jest zablokowany.'],
  });
  const blockedBtn = blockedHtml.match(/<button[^>]*>[^<]*(?:<[^>]+>[^<]*)*Zapisz PDF[\s\S]*?<\/button>/)?.[0] ?? '';
  assert.ok(blockedBtn.length > 0);
  assert.match(blockedBtn.replace(/"[^"]*"|'[^']*'/g, ''), /\sdisabled(?=[=\s>])/);
});

test('R6c-UI2 PDF warnings show exact warning sentences and „Zapisz mimo to” confirmation button', () => {
  const glyphMsg =
    'Ostrzeżenie: czcionki PDF nie obsługują znaku „∑” (U+2211) (w PDF zostanie zastąpiony symbolem zastępczym). Potwierdź zapis mimo to, aby utworzyć plik PDF.';
  const layoutMsg =
    'Ostrzeżenie: stopka nachodzi na treść dokumentu na stronach: 1, 3, 4, 5, 6. Potwierdź zapis mimo to, aby utworzyć plik PDF.';
  const warningResult: ExportPdfResult = {
    ok: false,
    code: 'export_warnings',
    reason: `${glyphMsg} ${layoutMsg}`,
    glyphWarning: glyphMsg,
    layoutWarning: layoutMsg,
    warnings: [glyphMsg, layoutMsg],
    warningConfirmation: { fingerprint: 'a'.repeat(64), docRevision: 2, docId: 'doc1', cleanContentSha256: 'b'.repeat(64) },
    requiresGlyphConfirmation: true,
    requiresLayoutConfirmation: true,
    overlapPages: [1, 3, 4, 5, 6],
  };

  const html = renderCleanModal({ initialPdfResult: warningResult, initialPdfResultRevision: 2 });
  assert.ok(html.includes(glyphMsg));
  assert.ok(html.includes(layoutMsg));
  const confirmBtn = html.match(/<button[^>]*>[^<]*(?:<[^>]+>[^<]*)*Zapisz mimo to[\s\S]*?<\/button>/)?.[0] ?? '';
  assert.ok(confirmBtn.length > 0);
  assert.doesNotMatch(confirmBtn.replace(/"[^"]*"|'[^']*'/g, ''), /\sdisabled(?=[=\s>])/);

  // Without a bound warningConfirmation token, „Zapisz mimo to” stays disabled
  const unboundHtml = renderCleanModal({
    initialPdfResult: { ...warningResult, warningConfirmation: undefined },
    initialPdfResultRevision: 2,
  });
  const disabledConfirmBtn = unboundHtml.match(/<button[^>]*>[^<]*(?:<[^>]+>[^<]*)*Zapisz mimo to[\s\S]*?<\/button>/)?.[0] ?? '';
  assert.ok(disabledConfirmBtn.length > 0);
  assert.match(disabledConfirmBtn.replace(/"[^"]*"|'[^']*'/g, ''), /\sdisabled(?=[=\s>])/);
});

test('R6c-UI3 Hard PDF refusals show exact sentence verbatim and do NOT show „Zapisz mimo to”', () => {
  const refusalSentence =
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („UMOWA O ŚWIADCZENIE USŁUG”). Plik PDF nie został zapisany.';
  const refusalResult: ExportPdfResult = {
    ok: false,
    code: 'incomplete_text',
    reason: refusalSentence,
    missingParagraphCount: 1,
    missingParagraphQuotes: ['UMOWA O ŚWIADCZENIE USŁUG'],
  };

  const html = renderCleanModal({ initialPdfResult: refusalResult, initialPdfResultRevision: 2 });
  assert.ok(html.includes(refusalSentence));
  assert.doesNotMatch(html, /Zapisz mimo to/);
});

test('R6c-UI4 output_exists shows refusal sentence and overwrite checkbox; success shows download link and page count', () => {
  const existsSentence =
    'Plik „Umowa.final.pdf” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowy plik PDF.';
  const existsHtml = renderCleanModal({
    initialPdfResult: {
      ok: false,
      code: 'output_exists',
      outputFileName: 'Umowa.final.pdf',
      reason: existsSentence,
    } satisfies ExportPdfResult,
    initialPdfResultRevision: 2,
  });
  assert.ok(existsHtml.includes(existsSentence));
  assert.match(existsHtml, /Nadpisz istniejący plik Umowa\.final\.pdf/);

  const successHtml = renderCleanModal({
    initialPdfResult: {
      ok: true,
      outputFileName: 'Umowa.final.pdf',
      outputPath: '/tmp/Umowa.final.pdf',
      sizeBytes: 20480,
      pageCount: 7,
      downloadUrl: '/api/documents/doc1/export/pdf/download?export=abc-1',
      exportId: 'abc-1',
      originalSha256: 'a'.repeat(64),
      originalIntact: true,
      warnings: [],
      unencodable: [],
      unsupported: [],
      overlapPages: [],
    } satisfies ExportPdfResult,
    initialPdfResultRevision: 2,
  });
  assert.match(successHtml, /Zapisano: Umowa\.final\.pdf/);
  assert.ok(
    successHtml.includes('Liczba stron: 7. Plik powstał z czystej wersji dokumentu, bez śledzonych zmian i komentarzy.'),
  );
  assert.match(successHtml, /href="\/api\/documents\/doc1\/export\/pdf\/download\?export=abc-1"/);
  assert.match(successHtml, /download="Umowa\.final\.pdf"/);
  assert.match(successHtml, /Pobierz Umowa\.final\.pdf/);

  // Stale PDF result (generated for revision 1, document is now at revision 2) shows exact stale sentence and hides download link
  const staleHtml = renderCleanModal({
    docRevision: 2,
    initialPdfResult: {
      ok: true,
      outputFileName: 'Umowa.final.pdf',
      outputPath: '/tmp/Umowa.final.pdf',
      sizeBytes: 20480,
      pageCount: 7,
      downloadUrl: '/api/documents/doc1/export/pdf/download?export=abc-1',
      exportId: 'abc-1',
      originalSha256: 'a'.repeat(64),
      originalIntact: true,
      warnings: [],
      unencodable: [],
      unsupported: [],
      overlapPages: [],
    } satisfies ExportPdfResult,
    initialPdfResultRevision: 1,
  });
  assert.ok(staleHtml.includes('Dokument zmienił się po wygenerowaniu tego pliku. Wygeneruj go ponownie.'));
  assert.doesNotMatch(staleHtml, /Pobierz Umowa\.final\.pdf/);
});

test('R-PDF-F-UI1 ExportClientModal shows proactive PDF font notice in clean mode and confirms font_warnings with „Zapisz mimo to”', () => {
  const missingFonts = [
    {
      requested: 'KancelariaCustomSans',
      altName: 'Calibri',
      substitutedWith: 'Carlito',
      sources: ['document', 'footer'],
    },
  ];

  // 1. Proactive notice in clean mode before clicking „Zapisz PDF”
  const cleanHtml = renderCleanModal({ missingFonts });
  assert.match(cleanHtml, /Uwaga dla eksportu PDF/);
  assert.ok(cleanHtml.includes('„KancelariaCustomSans” → zastąpiona przez Carlito (wg altName: Calibri)'));
  assert.match(cleanHtml, /podział stron i układ podpisów/);
  const pdfBtn = cleanHtml.match(/<button[^>]*>[^<]*(?:<[^>]+>[^<]*)*Zapisz PDF[\s\S]*?<\/button>/)?.[0] ?? '';
  assert.ok(pdfBtn.length > 0);
  assert.doesNotMatch(pdfBtn.replace(/"[^"]*"|'[^']*'/g, ''), /\sdisabled(?=[=\s>])/);

  // Not shown in redline mode
  const redlineHtml = renderCleanModal({ initialMode: 'redline', missingFonts });
  assert.doesNotMatch(redlineHtml, /Uwaga dla eksportu PDF/);

  // 2. Confirmable font_warnings response renders warning + enabled „Zapisz mimo to” button
  const fontMsg =
    'Ostrzeżenie: dokument używa czcionki spoza zestawu PDF: „KancelariaCustomSans” → Carlito (wg altName: Calibri) — inne szerokości znaków mogą zmienić podział stron i układ podpisów. Potwierdź zapis mimo to, aby utworzyć plik PDF.';
  const warningHtml = renderCleanModal({
    missingFonts,
    initialPdfResult: {
      ok: false,
      code: 'font_warnings',
      reason: fontMsg,
      fontWarning: fontMsg,
      warnings: [fontMsg],
      missingFonts,
      requiresFontConfirmation: true,
      warningConfirmation: {
        fingerprint: 'c'.repeat(64),
        docRevision: 2,
        docId: 'doc1',
        cleanContentSha256: 'd'.repeat(64),
      },
    } satisfies ExportPdfResult,
    initialPdfResultRevision: 2,
  });
  assert.ok(warningHtml.includes(fontMsg));
  const confirmBtn = warningHtml.match(/<button[^>]*>[^<]*(?:<[^>]+>[^<]*)*Zapisz mimo to[\s\S]*?<\/button>/)?.[0] ?? '';
  assert.ok(confirmBtn.length > 0);
  assert.doesNotMatch(confirmBtn.replace(/"[^"]*"|'[^']*'/g, ''), /\sdisabled(?=[=\s>])/);
});

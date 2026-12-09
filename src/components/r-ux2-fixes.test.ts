/**
 * R-UX2 unit tests covering:
 * - #2 ExportClientModal overwrite checkbox flow for .klient.docx and .final.docx
 * - #6 McpConnectModal command templates (node <ścieżka-do-TropWord>/bin/lex-docx-mcp.mjs)
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from './ExportClientModal';
import { McpConnectModal } from './McpConnectModal';
import type { TrackedChangeSummary } from '../core/types';

const noop = () => undefined;
const noopAsync = async () => undefined;

test('R-UX2 #2: ExportClientModal shows overwrite checkbox and disables submit for existing .klient.docx and .final.docx', () => {
  for (const [mode, suffix, btnLabel] of [
    ['redline', '.klient.docx', 'Generuj .klient.docx'],
    ['clean', '.final.docx', 'Generuj .final.docx'],
  ] as const) {
    const outputFileName = `Umowa${suffix}`;
    const reason = `Plik „${outputFileName}” już istnieje w katalogu roboczym; nie nadpisano go.`;
    const html = renderToStaticMarkup(createElement(ExportClientModal, {
      fileName: 'Umowa.docx',
      defaultAuthor: 'r.pr. Jan Kowalski',
      openVerificationFlags: 0,
      trackedChanges: [] as TrackedChangeSummary[],
      initialMode: mode,
      docRevision: 3,
      initialDocxExists: { mode, reason, outputFileName },
      initialDocxExistsRevision: 3,
      onClose: noop,
      onExport: () => Promise.reject(new Error('unused')),
      onAcceptChange: noopAsync,
      onRejectChange: noopAsync,
      onAcceptAllByAuthor: noopAsync,
      onRejectAllByAuthor: noopAsync,
    }));
    assert.ok(html.includes(reason), `${mode} refusal reason must be rendered`);
    assert.ok(html.includes(`Nadpisz istniejący plik ${outputFileName}`), `${mode} overwrite checkbox label must be rendered`);
    const submitBtn = html.match(new RegExp(`<button[^>]*>[\\s\\S]*?${btnLabel.replace(/\./g, '\\.')}[\\s\\S]*?<\\/button>`))?.[0] ?? '';
    assert.ok(submitBtn.length > 0, `${mode} submit button must be rendered`);
    assert.match(submitBtn.replace(/"[^"]*"|'[^']*'/g, ''), /\sdisabled(?=[=\s>])/, `${mode} submit button must be disabled until overwrite checkbox is checked`);
  }
});

test('R-UX2 #6: McpConnectModal uses node <ścieżka-do-TropWord>/bin/lex-docx-mcp.mjs instead of npx lex-docx-mcp', () => {
  const source = fs.readFileSync(new URL('./McpConnectModal.tsx', import.meta.url), 'utf8');
  assert.doesNotMatch(source, /\bnpx\b/, 'McpConnectModal must not suggest npx for this private package');
  assert.match(source, /bin\/lex-docx-mcp\.mjs/, 'McpConnectModal must point to bin/lex-docx-mcp.mjs');

  const html = renderToStaticMarkup(createElement(McpConnectModal, {
    docId: 'doc_1',
    workspaceDir: '/sprawy/2026',
    defaultAuthor: 'r.pr. Jan Kowalski',
    logs: [],
    initialTab: 'config',
    onClose: noop,
    onExecuteTool: async () => ({}),
  }));
  assert.doesNotMatch(html, /\bnpx\b/);
  assert.match(html, /&lt;ścieżka-do-TropWord&gt;\/bin\/lex-docx-mcp\.mjs/);
  assert.match(html, /node/);
});

/**
 * R-UX2 unit tests for discrepancy 5:
 * Footnote, header and footer tracked-change cards in folio mode vs legacy ooxml mode.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { LexDocxHubService } from './hub-service';
import { InspectorPanel } from '../components/InspectorPanel';
import { isChangeActionAvailable } from '../core/types';

const noop = () => undefined;

async function writeStoryChangesFixture(dir: string, options: { includeForeignHeader?: boolean } = {}): Promise<string> {
  const fixturePath = path.resolve(import.meta.dirname, '../../tests/fixtures/edytor/umowa-lo.docx');
  const zip = await JSZip.loadAsync(fs.readFileSync(fixturePath));

  const bodyXml = await zip.file('word/document.xml')!.async('string');
  const bodyIns = '<w:ins w:id="901" w:author="Asystent" w:date="2026-12-08T10:00:00Z"><w:r><w:t> (propozycja w treści)</w:t></w:r></w:ins>';
  assert.ok(bodyXml.includes('</w:p>'));
  zip.file('word/document.xml', bodyXml.replace('</w:p>', `${bodyIns}</w:p>`));

  const fnXml = await zip.file('word/footnotes.xml')!.async('string');
  const fnIns = '<w:ins w:id="902" w:author="Asystent" w:date="2026-12-08T10:00:00Z"><w:r><w:t>Przypis roboczy Asystenta</w:t></w:r></w:ins>';
  const nextFn = fnXml.includes('</w:p>') ? fnXml.replace('</w:p>', `${fnIns}</w:p>`) : fnXml.replace(/<w:p\b([^>]*)\/>/, `<w:p$1>${fnIns}</w:p>`);
  assert.notEqual(nextFn, fnXml);
  zip.file('word/footnotes.xml', nextFn);

  if (options.includeForeignHeader) {
    for (const [partName, id, label] of [
      ['word/header1.xml', 903, 'Obca zmiana w nagłówku'],
      ['word/footer1.xml', 904, 'Obca zmiana w stopce'],
    ] as const) {
      const xml = await zip.file(partName)!.async('string');
      const ins = `<w:ins w:id="${id}" w:author="Anna Kowalska" w:date="2026-12-08T10:00:00Z"><w:r><w:t>${label}</w:t></w:r></w:ins>`;
      const next = xml.includes('</w:p>') ? xml.replace('</w:p>', `${ins}</w:p>`) : xml.replace(/<w:p\b([^>]*)\/>/, `<w:p$1>${ins}</w:p>`);
      assert.notEqual(next, xml);
      zip.file(partName, next);
    }
  }

  const outPath = path.join(dir, 'story-changes.docx');
  fs.writeFileSync(outPath, await zip.generateAsync({ type: 'nodebuffer' }));
  return 'story-changes.docx';
}

test('R-UX2 #5 [folio]: footnote, header and footer change cards explain Word-only resolution, have no active Przyjmij/Odrzuć buttons, and are excluded from bulk Assistant count', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-rux2-folio-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const fileName = await writeStoryChangesFixture(dir, { includeForeignHeader: true });
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', 'folio');
  t.after(() => hub.close());

  const opened = await hub.openDocument(fileName, 'review');
  const changes = opened.snapshot.trackedChanges;

  const bodyChange = changes.find((c) => c.author === 'Asystent' && (!c.partName || c.partName === 'word/document.xml'));
  const footnoteChange = changes.find((c) => c.partName === 'word/footnotes.xml');
  const headerChange = changes.find((c) => c.partName === 'word/header1.xml');
  const footerChange = changes.find((c) => c.partName === 'word/footer1.xml');

  assert.ok(bodyChange, 'body Assistant change must be listed');
  assert.ok(footnoteChange, 'footnote Assistant change must be listed');
  assert.ok(headerChange, 'header foreign change must be listed');
  assert.ok(footerChange, 'footer foreign change must be listed');

  // Body change stays actionable
  assert.equal(isChangeActionAvailable(bodyChange, 'accept'), true);
  assert.equal(isChangeActionAvailable(bodyChange, 'reject'), true);

  // Story-part changes (footnote, header, footer) must NOT be actionable in folio mode and must explain Word-only resolution
  for (const storyChange of [footnoteChange, headerChange, footerChange]) {
    assert.equal(isChangeActionAvailable(storyChange, 'accept'), false, `${storyChange.locationLabel} accept must be unavailable in folio`);
    assert.equal(isChangeActionAvailable(storyChange, 'reject'), false, `${storyChange.locationLabel} reject must be unavailable in folio`);
    assert.match(storyChange.resolutionMessage ?? '', /Word/i, `${storyChange.locationLabel} must mention Word in resolutionMessage`);
  }

  // InspectorPanel must exclude the footnote change from the bulk Assistant button count (1 instead of 2)
  const html = renderToStaticMarkup(createElement(InspectorPanel, {
    trackedChanges: changes,
    comments: [],
    audit: null,
    activeTab: 'changes',
    activeChangeId: null,
    isAuditing: false,
    onChangeTab: noop,
    onJumpToAnchor: noop,
    onAcceptChange: noop,
    onRejectChange: noop,
    onAcceptAllAi: noop,
    onRunAudit: noop,
    onResolveComment: noop,
  }));
  assert.match(html, /Przyjmij zmiany Asystenta \(1\)/);
  assert.match(html, /Word/i);
});

test('R-UX2 #5 [folio]: clean export (.final.docx) is NOT blocked by Assistant own footnote change', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-rux2-clean-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const fileName = await writeStoryChangesFixture(dir, { includeForeignHeader: false });
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', 'folio');
  t.after(() => hub.close());

  const opened = await hub.openDocument(fileName, 'review');
  const footnoteChange = opened.snapshot.trackedChanges.find((c) => c.partName === 'word/footnotes.xml');
  assert.ok(footnoteChange);
  assert.equal(isChangeActionAvailable(footnoteChange, 'accept'), false);

  const exported = await hub.exportForClient(opened.docId, 'clean', 'r.pr. Jan Kowalski');
  assert.equal(exported.mode, 'clean');
  assert.equal(exported.leakAudit.passed, true);
});

test('R-UX2 #5 [ooxml]: legacy ooxml engine keeps footnote/header/footer changes actionable and resolvable', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-rux2-ooxml-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const fileName = await writeStoryChangesFixture(dir, { includeForeignHeader: true });
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', 'ooxml');
  t.after(() => hub.close());

  const opened = await hub.openDocument(fileName, 'review');
  const footnoteChange = opened.snapshot.trackedChanges.find((c) => c.partName === 'word/footnotes.xml');
  assert.ok(footnoteChange);
  assert.equal(isChangeActionAvailable(footnoteChange, 'accept'), true);
  assert.equal(isChangeActionAvailable(footnoteChange, 'reject'), true);

  const accepted = await hub.resolveChange(opened.docId, footnoteChange.changeId, 'accept');
  assert.equal(accepted.result.status, 'applied');
});

import assert from 'node:assert/strict';
import test from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type { TrackedChangeSummary } from '../core/types';
import { CommandPaletteModal, filterCommandPaletteItems, type CommandPaletteItem } from './CommandPaletteModal';
import { InspectorPanel } from './InspectorPanel';
import { ShortcutsHelpModal } from './ShortcutsHelpModal';
import { TopBar } from './TopBar';

const noop = () => undefined;

function makeChange(id: string, overrides: Partial<TrackedChangeSummary> = {}): TrackedChangeSummary {
  return {
    changeId: id,
    anchorId: `p_${id}`,
    locationLabel: `p_${id}`,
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

test('R-UX3 TopBar renders slim 48px chrome, unified folio-save-status slot, mode pill, and ghost toggles', () => {
  const html = renderToStaticMarkup(createElement(TopBar, {
    fileName: 'Umowa_IT_2026.docx',
    mode: 'review',
    wsConnected: true,
    folioSync: { status: 'saved', holding: false, installing: false, switching: false },
    isSaving: false,
    outlineOpen: false,
    formattingOpen: false,
    sidebarOpen: true,
    onOpenDocPicker: noop,
    onChangeMode: noop,
    onToggleOutline: noop,
    onToggleFormatting: noop,
    onOpenMcpModal: noop,
    onOpenCompareModal: noop,
    onSaveWorkingCopy: noop,
    onOpenExportModal: noop,
    onOpenCommandPalette: noop,
    onOpenShortcutsHelp: noop,
    onToggleSidebar: noop,
  }));

  assert.match(html, /class="relative h-12 .*z-40"/);
  assert.ok(html.includes('data-testid="folio-save-status"'));
  assert.ok(html.includes('Poprawki zapisane w Hubie'));
  assert.ok(html.includes('data-testid="work-mode-pill"'));
  assert.ok(html.includes('data-testid="toggle-outline-btn"'));
  assert.ok(html.includes('data-testid="toggle-formatting-btn"'));
  assert.ok(html.includes('data-testid="topbar-more-btn"'));
  assert.ok(html.includes('data-testid="theme-toggle-btn"'));
  assert.ok(html.includes('tropword-logo-day'));
  assert.ok(html.includes('tropword-logo-night'));
  assert.match(html, /aria-label="Eksportuj dla klienta"/);

  // Draft mode applies Trop P3 ink blue highlight on the work mode pill (never amber)
  const draftHtml = renderToStaticMarkup(createElement(TopBar, {
    fileName: 'Umowa_IT_2026.docx',
    mode: 'draft',
    wsConnected: true,
    folioSync: { status: 'dirty', holding: false, installing: false, switching: false },
    isSaving: false,
    outlineOpen: true,
    formattingOpen: true,
    sidebarOpen: true,
    onOpenDocPicker: noop,
    onChangeMode: noop,
    onToggleOutline: noop,
    onToggleFormatting: noop,
    onOpenMcpModal: noop,
    onSaveWorkingCopy: noop,
    onOpenExportModal: noop,
    onToggleSidebar: noop,
  }));
  assert.ok(draftHtml.includes('Własny projekt'));
  assert.ok(draftHtml.includes('bg-check-soft'));
  assert.ok(draftHtml.includes('Niezapisane poprawki'));
});

test('R-UX3 InspectorPanel pins lostInternalMarks at top, places bulk accept in sticky bottom footer, and contrasts active vs inactive cards', () => {
  const c1 = makeChange('1');
  const c2 = makeChange('2', { needsVerification: true });
  const html = renderToStaticMarkup(createElement(InspectorPanel, {
    trackedChanges: [c1, c2],
    comments: [],
    audit: null,
    activeTab: 'changes',
    activeChangeId: '1',
    isAuditing: false,
    lostInternalMarks: [{ stableId: 'st_1', preview: 'Notatka wewnętrzna' }],
    onSetCommentInternal: noop,
    onChangeTab: noop,
    onJumpToAnchor: noop,
    onAcceptChange: noop,
    onRejectChange: noop,
    onAcceptAllAi: noop,
    onRunAudit: noop,
    onResolveComment: noop,
    onOpenShortcutsHelp: noop,
  }));

  // lostInternalMarks alert must appear BEFORE the first change card
  const lostIdx = html.indexOf('id="lost-internal-marks"');
  const cardIdx = html.indexOf('data-change-id="1"');
  assert.ok(lostIdx > 0 && cardIdx > lostIdx, 'lostInternalMarks must be pinned above change cards');

  // Sticky bottom bulk accept footer appears AFTER change cards and counts only non-flagged eligible Assistant changes
  const footerIdx = html.indexOf('data-testid="bulk-accept-footer"');
  assert.ok(footerIdx > cardIdx, 'bulk-accept-footer must sit at the bottom of the panel');
  assert.ok(html.includes('Przyjmij zmiany Asystenta (1)'));
  assert.ok(html.includes('data-testid="bulk-accept-caption"'));
  assert.ok(html.includes('1 z 2 gotowych'));

  // Active card shows keyboard hints A / R; inactive card keeps Przyjmij / Odrzuć visible without hover-only hiding
  assert.match(html, />A<\/kbd>/);
  assert.match(html, />R<\/kbd>/);
  const acceptButtons = html.match(/>Przyjmij</g) ?? [];
  assert.equal(acceptButtons.length, 2, 'Both active and inactive cards must keep Przyjmij visible');
});

test('R-UX3 CommandPaletteModal filters Polish commands case-insensitively and ShortcutsHelpModal lists new shortcuts', () => {
  const items: CommandPaletteItem[] = [
    { id: 'format', label: 'Pokaż pasek formatowania', shortcut: '⌘⌥R', keywords: 'formatuj styl', onSelect: noop },
    { id: 'outline', label: 'Pokaż konspekt dokumentu', shortcut: '⌘\\', keywords: 'spis nagłówki', onSelect: noop },
    { id: 'save', label: 'Zapisz kopię roboczą', shortcut: '⌘S', keywords: 'save kopia', onSelect: noop },
  ];

  assert.equal(filterCommandPaletteItems(items, '').length, 3);
  assert.deepEqual(filterCommandPaletteItems(items, 'konspekt').map((i) => i.id), ['outline']);
  assert.deepEqual(filterCommandPaletteItems(items, 'FORMATUJ').map((i) => i.id), ['format']);
  assert.deepEqual(filterCommandPaletteItems(items, 'kopię roboczą').map((i) => i.id), ['save']);

  const paletteHtml = renderToStaticMarkup(createElement(CommandPaletteModal, { items, onClose: noop }));
  assert.ok(paletteHtml.includes('data-testid="command-palette-modal"'));
  assert.ok(paletteHtml.includes('data-testid="command-palette-input"'));

  const shortcutsHtml = renderToStaticMarkup(createElement(ShortcutsHelpModal, { onClose: noop }));
  assert.ok(shortcutsHtml.includes('⌘K / Ctrl+K'));
  assert.ok(shortcutsHtml.includes('⌘⌥R / Ctrl+Alt+R'));
  assert.ok(shortcutsHtml.includes('⌘\\ / Ctrl+\\'));
  assert.ok(shortcutsHtml.includes('⌘S / Ctrl+S'));
  assert.ok(shortcutsHtml.includes('Otwórz wyszukiwanie i filtry'));
});

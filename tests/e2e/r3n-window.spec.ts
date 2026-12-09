/**
 * R3n (owner decision D3) in the browser, synthetic fixture only:
 * - D3a + B1: the lawyer types while the assistant's propose_edit is loaded into the window (the load's fetch is held);
 *   every typed character ends up in the hub as the lawyer's tracked insertion; no conflict, nothing reported as lost;
 * - D3c: a conflict (the window's save held until the hub applied the assistant's edit) shows the lawyer's unsaved edit
 *   next to the hub's version of that paragraph, and one click moves it over onto the new version.
 */
import { test, expect, type Page, type Route } from '@playwright/test';
import { api, mcp, startHub, type RunningHub } from './hub';

const LAWYER = 'r.pr. Jan Kowalski';

async function openWindow(page: Page, hub: RunningHub) {
  await page.goto(hub.launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
}

async function caretAtEnd(page: Page, text: string): Promise<void> {
  const ok = await page.evaluate((needle) => {
    const p = [...document.querySelectorAll('.ProseMirror p[data-para-id]')].find((el) => (el.textContent ?? '').includes(needle));
    if (!p) return false;
    (p.closest('.ProseMirror') as HTMLElement).focus();
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;
    while (walker.nextNode()) last = walker.currentNode as Text;
    if (!last) return false;
    const range = document.createRange();
    range.setStart(last, last.length);
    range.collapse(true);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    return true;
  }, text);
  expect(ok).toBe(true);
}

interface Inspected {
  anchors: Array<{ anchorId: string; visibleText: string }>;
  trackedChanges: Array<{ author: string; kind: string; newText: string }>;
}
const inspect = (hub: RunningHub, docId: string) => mcp<Inspected>(hub, 'inspect_document', { docId });
const hubText = async (hub: RunningHub, docId: string) => (await inspect(hub, docId)).anchors.map((a) => a.visibleText).join('\n');

/** Holds the next request matching `pattern` until `release()`. */
async function holdNext(page: Page, pattern: string) {
  let release!: () => void;
  const released = new Promise<void>((resolve) => { release = resolve; });
  let seen!: () => void;
  const held = new Promise<void>((resolve) => { seen = resolve; });
  let once = false;
  await page.route(pattern, async (route: Route) => {
    if (once) return route.continue();
    once = true;
    seen();
    await released;
    await route.continue();
  });
  return { held, release };
}

test('R3n D3a+B1: typing during the load of propose_edit is typed after it, saved as the lawyer\'s insertion', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    await openWindow(page, hub);
    const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' })).docId;
    const other = (await inspect(hub, docId)).anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    await caretAtEnd(page, 'Umowę sporządzono');
    const hold = await holdNext(page, '**/working-copy');
    const agent = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: other.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'D3a' });
    expect(agent.status, agent.reason).toBe('applied');
    await hold.held;
    const typed = ' wpisane 12 znakow';
    await page.keyboard.type(typed, { delay: 10 });
    await page.keyboard.press('Backspace'); // "znako": a held Backspace is typed too
    hold.release();
    await expect(page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie')).toBeVisible({ timeout: 15_000 });
    await page.waitForTimeout(1500);
    await expect(page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie')).toBeVisible({ timeout: 15_000 });
    await expect(page.getByTestId('folio-conflict')).toHaveCount(0);
    await expect(page.getByTestId('folio-dropped-input')).toHaveCount(0);
    const result = await inspect(hub, docId);
    const text = result.anchors.map((a) => a.visibleText).join('\n');
    expect(text).toContain('21 dni');
    expect(text).toContain('egzemplarzach. wpisane 12 znako');
    expect(text).not.toContain('znakow');
    const own = result.trackedChanges.filter((change) => change.author === LAWYER && change.newText.includes('wpisane 12 znako'));
    expect(own.length, JSON.stringify(result.trackedChanges)).toBeGreaterThan(0);
  } finally {
    await hub.stop();
  }
});

test('R3n D3b: the assistant is refused in the paragraph with the lawyer\'s caret, not elsewhere', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    await openWindow(page, hub);
    const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' })).docId;
    const list = (await inspect(hub, docId)).anchors;
    const caret = list.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    const other = list.find((a) => a.visibleText.includes('Termin płatności'))!;
    await caretAtEnd(page, 'Umowę sporządzono');
    await page.keyboard.type(' d3b', { delay: 10 });
    await expect(page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie')).toBeVisible({ timeout: 15_000 });
    const refused = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: caret.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'D3b' });
    expect(refused.status).toBe('rejected');
    expect(refused.reason).toMatch(/kursor/);
    const applied = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: other.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'D3b' });
    expect(applied.status, applied.reason).toBe('applied');
  } finally {
    await hub.stop();
  }
});

test('R3n D3c: a conflict shows the lawyer\'s edit next to the hub version and moves it over with one click', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    await openWindow(page, hub);
    const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' })).docId;
    const other = (await inspect(hub, docId)).anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    // A conflict, set up deterministically: the window's save is held, the hub's flush gate times out and applies the
    // assistant's edit first; the released save is on the old revision and gets 409.
    const heldSave = await holdNext(page, '**/editor-save');
    await caretAtEnd(page, 'Umowę sporządzono');
    await page.keyboard.type(' przeniesione', { delay: 15 });
    await heldSave.held;
    const agent = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: other.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'D3c' });
    expect(agent.status, agent.reason).toBe('applied');
    heldSave.release();
    const conflict = page.getByTestId('folio-conflict');
    await expect(conflict).toBeVisible({ timeout: 15_000 });
    const edits = page.getByTestId('folio-conflict-edits');
    await expect(edits).toBeVisible({ timeout: 10_000 });
    await expect(edits).toContainText('przeniesione');
    await expect(edits).toContainText('Umowę sporządzono');
    await edits.getByRole('button', { name: /Przenieś moje poprawki/ }).click();
    await expect(conflict).toHaveCount(0, { timeout: 15_000 });
    await expect(page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie')).toBeVisible({ timeout: 15_000 });
    await page.waitForTimeout(1500);
    const text = await hubText(hub, docId);
    expect(text).toContain('21 dni');
    expect(text).toContain('egzemplarzach. przeniesione');
  } finally {
    await hub.stop();
  }
});

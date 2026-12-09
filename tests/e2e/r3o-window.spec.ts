/**
 * R3o (Sol's review of folio-r3n @761e76f) in the browser, synthetic fixture only:
 * - B2: held input is typed where it was typed (paragraph, offset, selection), not where the caret is when the hold
 *   ends; when that place is gone (the assistant changed the paragraph) the text is shown to the lawyer, never typed
 *   elsewhere and never lost silently;
 * - S2: a navigation key among held input is not dropped silently (reported);
 * - B4: "move my edits" never drops text typed after the comparison appeared.
 */
import { test, expect, type Page, type Route } from '@playwright/test';
import { api, mcp, startHub, type RunningHub } from './hub';

const LAWYER = 'r.pr. Jan Kowalski';

async function openWindow(page: Page, hub: RunningHub) {
  await page.goto(hub.launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
}

/** Puts the DOM selection in the paragraph containing `text`: at its end, or over `word` when given. */
async function select(page: Page, text: string, word?: string): Promise<void> {
  const ok = await page.evaluate(([needle, w]) => {
    const p = [...document.querySelectorAll('.ProseMirror p[data-para-id]')].find((el) => (el.textContent ?? '').includes(needle));
    if (!p) return false;
    (p.closest('.ProseMirror') as HTMLElement).focus();
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    const range = document.createRange();
    let last: Text | null = null;
    while (walker.nextNode()) {
      last = walker.currentNode as Text;
      const at = w ? last.data.indexOf(w) : -1;
      if (w && at !== -1) {
        range.setStart(last, at);
        range.setEnd(last, at + w.length);
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
        return true;
      }
    }
    if (w || !last) return false;
    range.setStart(last, last.length);
    range.collapse(true);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    return true;
  }, [text, word ?? ''] as const);
  expect(ok).toBe(true);
  await page.waitForTimeout(50); // ProseMirror reads the DOM selection on selectionchange
}

interface Inspected {
  anchors: Array<{ anchorId: string; visibleText: string }>;
  trackedChanges: Array<{ author: string; kind: string; oldText: string; newText: string }>;
}
const inspect = (hub: RunningHub, docId: string) => mcp<Inspected>(hub, 'inspect_document', { docId });
const anchorText = async (hub: RunningHub, docId: string, needle: string) =>
  (await inspect(hub, docId)).anchors.find((a) => a.visibleText.includes(needle))?.visibleText ?? '';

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

const saved = (page: Page) => page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie');

async function opened(page: Page, hub: RunningHub) {
  await openWindow(page, hub);
  return (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' })).docId;
}

/** The assistant edits "Termin płatności" and the window's load of it is held until `release()`. */
async function heldAssistantLoad(page: Page, hub: RunningHub, docId: string) {
  const other = (await inspect(hub, docId)).anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
  const hold = await holdNext(page, '**/working-copy');
  const agent = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: other.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'R3o' });
  expect(agent.status, agent.reason).toBe('applied');
  await hold.held;
  return hold;
}

test('R3o B2: held text is typed in the paragraph where it was typed, a held selection is replaced', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const docId = await opened(page, hub);
    await select(page, 'Umowę sporządzono');
    const hold = await heldAssistantLoad(page, hub, docId);
    await page.keyboard.type(' 30', { delay: 10 }); // in A
    await select(page, 'Kara umowna', 'umowna'); // a selection in B
    await page.keyboard.type('xb', { delay: 10 }); // replaces "umowna"
    hold.release();
    await expect(saved(page)).toBeVisible({ timeout: 15_000 });
    await page.waitForTimeout(1500);
    await expect(saved(page)).toBeVisible({ timeout: 15_000 });
    expect(await anchorText(hub, docId, 'Umowę sporządzono')).toContain('egzemplarzach. 30');
    expect(await anchorText(hub, docId, 'Umowę sporządzono')).not.toContain('xb');
    const changes = (await inspect(hub, docId)).trackedChanges.filter((change) => change.author === LAWYER);
    expect(changes.some((change) => change.newText.includes('xb')), JSON.stringify(changes)).toBe(true);
    expect(changes.some((change) => change.oldText.includes('umowna')), JSON.stringify(changes)).toBe(true);
    await expect(page.getByTestId('folio-conflict')).toHaveCount(0);
  } finally {
    await hub.stop();
  }
});

test('R3o B2: held text whose paragraph the assistant changed is shown to the lawyer, not typed elsewhere', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const docId = await opened(page, hub);
    const a = (await inspect(hub, docId)).anchors.find((x) => x.visibleText.includes('Umowę sporządzono'))!;
    await select(page, 'Umowę sporządzono');
    const hold = await heldAssistantLoad(page, hub, docId);
    await page.keyboard.type(' 30q', { delay: 10 }); // held, meant for the end of A
    await select(page, 'Kara umowna'); // the caret leaves A
    // The assistant now changes A (the window cannot answer the flush while its load is held: the hub goes on).
    const changeA = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: a.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'R3o' });
    expect(changeA.status, changeA.reason).toBe('applied');
    hold.release();
    const unplaced = page.getByTestId('folio-unplaced-input');
    await expect(unplaced).toBeVisible({ timeout: 15_000 });
    await expect(unplaced).toContainText('30q');
    await page.waitForTimeout(1500);
    const all = (await inspect(hub, docId)).anchors.map((x) => x.visibleText).join('\n');
    expect(all, 'typed nowhere else').not.toContain('30q');
  } finally {
    await hub.stop();
  }
});

test('R3o S2: a navigation key among held input is reported, not dropped silently', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const docId = await opened(page, hub);
    await select(page, 'Umowę sporządzono');
    const hold = await heldAssistantLoad(page, hub, docId);
    await page.keyboard.type(' a', { delay: 10 });
    await page.keyboard.press('ArrowLeft');
    await page.keyboard.type('b', { delay: 10 });
    hold.release();
    await expect(page.getByTestId('folio-dropped-input')).toBeVisible({ timeout: 15_000 });
    await expect(saved(page)).toBeVisible({ timeout: 15_000 });
  } finally {
    await hub.stop();
  }
});

test('R3o B4: words typed after the comparison appeared are not lost by "move my edits"', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const docId = await opened(page, hub);
    const other = (await inspect(hub, docId)).anchors.find((x) => x.visibleText.includes('Termin płatności'))!;
    const heldSave = await holdNext(page, '**/editor-save');
    await select(page, 'Umowę sporządzono');
    await page.keyboard.type(' przeniesione', { delay: 15 });
    await heldSave.held;
    const agent = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: other.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'R3o' });
    expect(agent.status, agent.reason).toBe('applied');
    heldSave.release();
    const edits = page.getByTestId('folio-conflict-edits');
    await expect(edits).toBeVisible({ timeout: 15_000 });
    await select(page, 'Umowę sporządzono');
    await page.keyboard.type(' po dostawie', { delay: 15 });
    await edits.getByRole('button', { name: /Przenieś moje poprawki/ }).click();
    // Either the click moved the current content, or it refused and refreshed the comparison: then click again.
    await page.waitForTimeout(1000);
    if (await page.getByTestId('folio-conflict').count()) {
      await expect(edits).toContainText('po dostawie', { timeout: 10_000 });
      await edits.getByRole('button', { name: /Przenieś moje poprawki/ }).click();
    }
    await expect(page.getByTestId('folio-conflict')).toHaveCount(0, { timeout: 15_000 });
    await expect(saved(page)).toBeVisible({ timeout: 15_000 });
    await page.waitForTimeout(1500);
    const text = await anchorText(hub, docId, 'Umowę sporządzono');
    expect(text).toContain('przeniesione po dostawie');
    expect(await anchorText(hub, docId, 'Termin płatności')).toContain('21 dni');
  } finally {
    await hub.stop();
  }
});

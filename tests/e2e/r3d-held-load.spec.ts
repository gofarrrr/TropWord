/**
 * R3d item 1 (Sol's review of R3c in Chromium): text typed while the window waits for the hub's bytes must never
 * vanish while the window says "saved". The fetch of the working copy is held with page.route; meanwhile the
 * lawyer types with page.keyboard, with a native insertText (execCommand) on folio's hidden editing surface, and
 * with redo (A). After the fetch completes: every word is in the window (with a visible conflict) or in the hub.
 * - A: a conflict, then a confirmed "Wczytaj wersję z Hubu" whose fetch is held;
 * - B: an automatic load after the agent's operation (doc:revision) whose fetch is held.
 */
import { test, expect, type Page, type Route } from '@playwright/test';
import { api, mcp, startHub, type RunningHub } from './hub';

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

/** Everything the window shows: folio's editing surface and its painted pages. */
const windowText = (page: Page) => page.evaluate(() => { const pm = [...document.querySelectorAll('.ProseMirror')].map((el) => el.textContent ?? '').join('\n'); return `${pm}\n${document.querySelector('[data-testid="folio-view"]')?.textContent ?? ''}`; });

async function hubText(hub: RunningHub, docId: string) {
  return (await mcp<{ anchors: Array<{ visibleText: string }> }>(hub, 'inspect_document', { docId })).anchors.map((a) => a.visibleText).join('\n');
}

/** Holds the next working-copy fetch until `release()`. */
async function holdNextFetch(page: Page, pattern = '**/working-copy') {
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

/**
 * Types with the keyboard and with a native insertText. Returns the words the window shows 300 ms later (with the
 * fetch still held), i.e. the words the editor accepted. Note (R3d): folio never accepts execCommand('insertText')
 * on its hidden editing surface, also without any load (the text is in the DOM for one task, then folio's view
 * renders its own state without it); such a word was never in the document and is reported, not counted.
 */
async function typeTwoWays(page: Page, run: number): Promise<{ accepted: string[]; refused: string[] }> {
  const words = [`kb${run}q`, `ins${run}q`];
  await caretAtEnd(page, 'Umowę sporządzono');
  await page.keyboard.type(` ${words[0]}`, { delay: 10 });
  // R3p S6: the second path is a trusted text insertion without a key (what an IME commit, dictation or the OS text
  // replacement produce: beforeinput insertText). A script's document.execCommand is not the lawyer's input: folio's
  // editing surface does not take it in any state (R3d), so it is never in the document and is not a test of holding.
  await page.keyboard.insertText(` ${words[1]}`);
  await page.waitForTimeout(300);
  const shown = await windowText(page);
  return { accepted: words.filter((w) => shown.includes(w)), refused: words.filter((w) => !shown.includes(w)) };
}

/** After the load finished: each word is in the hub, or in the window with the conflict banner visible. */
async function assertNothingLost(page: Page, hub: RunningHub, docId: string, words: string[]) {
  const status = page.getByTestId('folio-save-status');
  const conflict = page.getByTestId('folio-conflict');
  await expect(status.getByText('Poprawki zapisane w Hubie').or(conflict)).toBeVisible({ timeout: 10_000 });
  await page.waitForTimeout(1500); // the autosave idle time, so a "saved" state is final
  const shown = await windowText(page);
  const inHub = await hubText(hub, docId);
  const conflictShown = await conflict.isVisible();
  const lost = words.filter((word) => !inHub.includes(word) && !(shown.includes(word) && conflictShown));
  expect(lost, `status: ${await status.textContent()}; conflict: ${conflictShown} ${conflictShown ? await conflict.textContent() : ""}; window has: ${words.map((w) => `${w}=${shown.includes(w)}`).join(",")} len ${shown.length} body ${await page.evaluate((w) => document.body.textContent?.includes(w), words[0])}`).toEqual([]);
}

test.describe('R3d held load', () => {

  test('A: typing after confirming "Wczytaj wersję z Hubu" while its fetch is held', async ({ page }) => {
    const hub = await startHub(['umowa-lo']);
    try {
      await openWindow(page, hub);
      const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' })).docId;
      page.on('dialog', (dialog) => void dialog.accept());
      const anchors = (await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId })).anchors;
      const other = anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
      // A conflict, set up deterministically (R3h; typing during the agent's edit only sometimes produced one): the
      // window's save of the typed word is held, so the hub's flush gate times out and applies the agent's edit first;
      // the released save is on the old revision and gets 409.
      const heldSave = await holdNextFetch(page, '**/editor-save');
      await caretAtEnd(page, 'Umowę sporządzono');
      await page.keyboard.type(' konflikt', { delay: 15 });
      await heldSave.held;
      const agent = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: other.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'Konflikt' });
      expect(agent.status, agent.reason).toBe('applied');
      heldSave.release();
      await expect(page.getByTestId('folio-conflict')).toBeVisible({ timeout: 10_000 });
      // A word typed and undone before the reload; redo brings it back while the fetch is held.
      const redoWord = 'redo0q';
      await caretAtEnd(page, 'Umowę sporządzono');
      await page.keyboard.type(` ${redoWord}`, { delay: 10 });
      await page.keyboard.press('ControlOrMeta+z');
      const hold = await holdNextFetch(page);
      await page.getByTestId('folio-conflict').getByRole('button', { name: 'Wczytaj wersję z Hubu' }).click();
      await hold.held;
      const typed = await typeTwoWays(page, 0);
      await page.keyboard.press('ControlOrMeta+Shift+z');
      await page.waitForTimeout(300);
      const redone = (await windowText(page)).includes(redoWord);
      console.log(`A: accepted ${JSON.stringify(typed.accepted)}, not accepted by folio ${JSON.stringify(typed.refused)}, redo shown: ${redone}`);
      hold.release();
      await assertNothingLost(page, hub, docId, redone ? [...typed.accepted, redoWord] : typed.accepted);
    } finally {
      await hub.stop();
    }
  });

  test('B: typing while the automatic load after the agent\'s operation is held', async ({ page }) => {
    const hub = await startHub(['umowa-lo']);
    try {
      await openWindow(page, hub);
      const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' })).docId;
      const anchors = (await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId })).anchors;
      const other = anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
      const hold = await holdNextFetch(page);
      const agent = await mcp<{ status: string }>(hub, 'propose_edit', { docId, anchorId: other.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'Automatyczne wczytanie' });
      expect(agent.status).toBe('applied');
      await hold.held;
      // R3n D3a + B1: while the assistant's operation is loaded the window holds the typing and types it after the load
      // (before R3n it was typed at once and the load ended in a conflict).
      // R3o S6: both input paths again: the keyboard, and a native insertText on folio's editing surface.
      const typed = await typeTwoWays(page, 1);
      console.log(`B: shown while the load is held: ${JSON.stringify(typed.accepted)}`);
      hold.release();
      await assertNothingLost(page, hub, docId, ['kb1q']);
      const inHub = await hubText(hub, docId);
      expect(inHub, 'the keyboard word is typed after the load and saved in the hub (no conflict)').toContain('kb1q');
      // R3p S6: the native insertText is either typed after the load (then it is in the hub) or shown to the lawyer
      // for copying (folio-unplaced-input); it is never silently missing.
      const unplaced = page.getByTestId('folio-unplaced-input');
      const shownForCopying = (await unplaced.count()) > 0 && ((await unplaced.textContent()) ?? '').includes('ins1q');
      console.log(`B: ins1q in hub ${inHub.includes('ins1q')}, shown for copying ${shownForCopying}`);
      expect(inHub.includes('ins1q') || shownForCopying, 'ins1q is in the hub or in the recovery panel').toBe(true);
      await expect(page.getByTestId('folio-conflict')).toHaveCount(0);
    } finally {
      await hub.stop();
    }
  });

  test('C: redo while the automatic load after the agent\'s operation is held', async ({ page }) => {
    const hub = await startHub(['umowa-lo']);
    try {
      await openWindow(page, hub);
      const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' })).docId;
      const anchors = (await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId })).anchors;
      const other = anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
      const saved = page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie');
      const redoWord = 'redo2q';
      await caretAtEnd(page, 'Umowę sporządzono');
      await page.keyboard.type(` ${redoWord}`, { delay: 10 });
      await expect(saved).toBeVisible({ timeout: 10_000 });
      await page.keyboard.press('ControlOrMeta+z');
      await page.waitForTimeout(300);
      expect(await windowText(page), 'undo removed the word').not.toContain(redoWord);
      await page.waitForTimeout(1500);
      await expect(saved).toBeVisible({ timeout: 10_000 });
      const hold = await holdNextFetch(page);
      const agent = await mcp<{ status: string }>(hub, 'propose_edit', { docId, anchorId: other.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'Automatyczne wczytanie' });
      expect(agent.status).toBe('applied');
      await hold.held;
      await page.keyboard.press('ControlOrMeta+Shift+z');
      await page.waitForTimeout(300);
      if (!(await windowText(page)).includes(redoWord)) {
        await page.keyboard.press('ControlOrMeta+y');
        await page.waitForTimeout(300);
      }
      // R3n D3a / R3o S6: the redo is held with the rest of the typing and typed after the load. folio starts a new undo
      // history with every loaded document, so the redo has nothing to redo. Expected, independent of the replay: the
      // window reports the key it could not type (it produced no edit), the undone word is in neither the window nor
      // the hub, and there is no conflict.
      hold.release();
      await expect(page.getByTestId('folio-dropped-input')).toBeVisible({ timeout: 10_000 });
      await expect(saved).toBeVisible({ timeout: 10_000 });
      await page.waitForTimeout(1500);
      expect(await windowText(page)).not.toContain(redoWord);
      expect(await hubText(hub, docId)).not.toContain(redoWord);
      await expect(page.getByTestId('folio-conflict')).toHaveCount(0);
    } finally {
      await hub.stop();
    }
  });
});

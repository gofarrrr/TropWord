/**
 * R3e (Sol's review of R3d in Chromium), synthetic fixtures only:
 * 1. the first body edit: type a word in the title, wait for "Poprawki zapisane w Hubie", the agent edits the
 *    payment paragraph; the word must be in the hub's copy (the "saved" status was true) and stay in the window;
 * 2. header/footer: double-click the header, type, Escape, with the incoming fetch held; never "saved" while the word
 *    is shown but absent from the saved package;
 * 3. keystrokes while hub bytes are installed: every typed character is in the window, or the window says visibly
 *    that characters were not accepted. (With 4x CPU throttling this run did not drop characters on be56895; the
 *    test stays as a guard.)
 */
import { test, expect, type Page, type Route } from '@playwright/test';
import JSZip from 'jszip';
import { TOKEN, api, mcp, startHub, type RunningHub } from './hub';

/** Reproduce commit: these fail before the fix (expected failure); the fix removes this. */
const REPRO_FAILS = false;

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

const windowText = (page: Page) => page.evaluate(() => `${[...document.querySelectorAll('.ProseMirror')].map((el) => el.textContent ?? '').join('\n')}\n${document.querySelector('[data-testid="folio-view"]')?.textContent ?? ''}`);

/** The text of every XML part of the hub's working copy (body, headers, footers, notes). */
async function savedPackageText(hub: RunningHub, docId: string): Promise<string> {
  const response = await fetch(`${hub.origin}/api/documents/${docId}/working-copy`, { headers: { 'X-LexDocx-Token': TOKEN } });
  expect(response.status).toBe(200);
  const zip = await JSZip.loadAsync(await response.arrayBuffer());
  const parts = Object.keys(zip.files).filter((name) => name.startsWith('word/') && name.endsWith('.xml'));
  const texts = await Promise.all(parts.map(async (name) => (await zip.file(name)!.async('string')).replace(/<[^>]+>/g, '')));
  return texts.join('\n');
}

async function docIdOf(hub: RunningHub) {
  return (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' })).docId;
}

async function agentEditsPayment(hub: RunningHub, docId: string) {
  const anchors = (await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId })).anchors;
  const payment = anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
  const result = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: payment.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'R3e' });
  expect(result.status, result.reason).toBe('applied');
}

async function holdNextFetch(page: Page) {
  let release!: () => void;
  const released = new Promise<void>((resolve) => { release = resolve; });
  let seen!: () => void;
  const held = new Promise<void>((resolve) => { seen = resolve; });
  let once = false;
  await page.route('**/working-copy', async (route: Route) => {
    if (once) return route.continue();
    once = true;
    seen();
    await released;
    await route.continue();
  });
  return { held, release };
}

const savedStatus = (page: Page) => page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie');

test.describe('R3e', () => {
  test('1: the first body edit is really saved before "saved" shows, and survives the agent edit', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: the first autosave sends nothing and the word vanishes');
    const hub = await startHub(['umowa-lo']);
    try {
      await openWindow(page, hub);
      const docId = await docIdOf(hub);
      const word = 'pierwszeq';
      await caretAtEnd(page, 'UMOWA O ŚWIADCZENIE');
      await page.keyboard.type(` ${word}`, { delay: 15 });
      await expect(savedStatus(page)).toBeVisible({ timeout: 10_000 });
      await page.waitForTimeout(1500);
      await expect(savedStatus(page)).toBeVisible();
      expect(await savedPackageText(hub, docId), '"saved" means the hub has the word').toContain(word);
      await agentEditsPayment(hub, docId);
      await expect(page.getByText('21 dni').locator('visible=true').first()).toBeVisible({ timeout: 10_000 });
      expect(await windowText(page)).toContain(word);
      expect(await savedPackageText(hub, docId)).toContain(word);
    } finally {
      await hub.stop();
    }
  });

  test('2: a header edit is never reported as saved while it is not in the saved package', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: the header word is "saved" but not in the package');
    const hub = await startHub(['umowa-lo']);
    try {
      await openWindow(page, hub);
      const docId = await docIdOf(hub);
      const word = 'naglowekq';
      const hold = await holdNextFetch(page);
      await agentEditsPayment(hub, docId);
      await hold.held;
      const header = page.locator('.layout-run-text', { hasText: 'Strona' }).first();
      await header.scrollIntoViewIfNeeded();
      const box = (await header.boundingBox())!;
      await page.mouse.dblclick(box.x + box.width / 2, box.y + box.height / 2);
      await page.waitForTimeout(300);
      await page.keyboard.type(` ${word}`, { delay: 15 });
      await page.keyboard.press('Escape');
      hold.release();
      await page.waitForTimeout(2500);
      const shown = (await windowText(page)).includes(word);
      const saved = await savedStatus(page).isVisible();
      const conflict = await page.getByTestId('folio-conflict').isVisible();
      const inPackage = (await savedPackageText(hub, docId)).includes(word);
      const where = await page.evaluate((w) => [...document.querySelectorAll(".ProseMirror")].filter((el) => (el.textContent ?? "").includes(w)).map((el) => (el.textContent ?? "").slice(0, 30)), word);
      console.log(`R3e header: shown ${shown}, saved status ${saved}, conflict ${conflict}, in package ${inPackage}; editing surfaces holding it: ${JSON.stringify(where)}`);
      expect(where.every((text) => !text.includes('Strona')), 'the header is read-only: the word never lands in it').toBe(true);
      expect(shown && saved && !conflict && !inPackage, 'a shown header word is never "saved" without being in the package').toBe(false);
    } finally {
      await hub.stop();
    }
  });

  test('3: characters typed while hub bytes are installed are in the window, or the window says they were not accepted', async ({ page }) => {
    const hub = await startHub(['umowa-lo']);
    try {
      await openWindow(page, hub);
      const docId = await docIdOf(hub);
      const word = 'zzboundaryq';
      const client = await page.context().newCDPSession(page);
      await client.send('Emulation.setCPUThrottlingRate', { rate: 4 });
      const hold = await holdNextFetch(page);
      await agentEditsPayment(hub, docId);
      await hold.held;
      await caretAtEnd(page, 'Umowę sporządzono');
      hold.release();
      // Type exactly while the window installs the bytes (the cover is shown), as in Sol's run.
      const installing = await page.getByTestId('folio-installing').waitFor({ state: 'attached', timeout: 5_000 }).then(() => true, () => false);
      await page.keyboard.type(word, { delay: 5 });
      await client.send('Emulation.setCPUThrottlingRate', { rate: 1 });
      await expect(savedStatus(page).or(page.getByTestId('folio-conflict'))).toBeVisible({ timeout: 15_000 });
      await page.waitForTimeout(1500);
      const shown = await windowText(page);
      const told = await page.getByTestId('folio-dropped-input').isVisible().catch(() => false);
      console.log(`R3e install: typed during install ${installing}, whole word shown ${shown.includes(word)}, dropped-input message ${told}`);
      expect(shown.includes(word) || told, 'every character is in the window, or a visible message says some were not accepted').toBe(true);
    } finally {
      await hub.stop();
    }
  });
});

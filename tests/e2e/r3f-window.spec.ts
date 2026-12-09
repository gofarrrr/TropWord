/**
 * R3f (Sol's review of R3e in Chromium), synthetic fixtures only:
 * 1. a footnote edit (double-click the footnote, type) is never "saved" while it is not in the saved package;
 * 2. switching documents in the picker right after typing keeps the word: it is in the hub's copy when the lawyer
 *    comes back (or the window stays on the document and says why);
 * 3. input during the initial working-copy fetch and a native text commit (insertText, as an IME commit) during an
 *    assistant update are in the window or reported with a count;
 * 4. double-clicking the empty header slot of a1-lo.docx and then editing the body adds no header/footer part;
 * 5. after an assistant reload the next typed word lands where the caret was, or a visible notice says it moved.
 * Reproduced on 2bcd48a: 1, 2, 3a, 5. Not reproduced by these steps (guard tests): 3b (the inserted text was in the
 * window) and 4 (double-clicks at the top and bottom of the first page added no part).
 */
import { test, expect, type Page, type Route } from '@playwright/test';
import JSZip from 'jszip';
import { TOKEN, api, mcp, startHub, type RunningHub } from './hub';

/** Reproduce commit: these fail before the fix (expected failure); the fix sets this to false. */
const REPRO_FAILS = false;

async function openWindow(page: Page, hub: RunningHub, text = 'Umowę sporządzono') {
  await page.goto(hub.launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await expect(page.getByText(text).first()).toBeVisible({ timeout: 30_000 });
}

/** Puts the DOM selection at the end of the body paragraph holding `needle` (folio edits in an off-screen view). */
async function caretAtEnd(page: Page, needle: string): Promise<void> {
  const ok = await page.evaluate((text) => {
    const p = [...document.querySelectorAll('.ProseMirror p[data-para-id]')].find((el) => (el.textContent ?? '').includes(text));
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
  }, needle);
  expect(ok).toBe(true);
}

const windowText = (page: Page) => page.evaluate(() => `${[...document.querySelectorAll('.ProseMirror')].map((el) => el.textContent ?? '').join('\n')}\n${document.querySelector('[data-testid="folio-view"]')?.textContent ?? ''}`);

async function packageParts(hub: RunningHub, docId: string): Promise<Record<string, string>> {
  const response = await fetch(`${hub.origin}/api/documents/${docId}/working-copy`, { headers: { 'X-LexDocx-Token': TOKEN } });
  expect(response.status).toBe(200);
  const zip = await JSZip.loadAsync(await response.arrayBuffer());
  const out: Record<string, string> = {};
  for (const name of Object.keys(zip.files)) if (!zip.files[name].dir) out[name] = (await zip.file(name)!.async('string')).replace(/<[^>]+>/g, '');
  return out;
}

const packageText = async (hub: RunningHub, docId: string) => Object.values(await packageParts(hub, docId)).join('\n');

async function docIdOf(hub: RunningHub, file = 'umowa-lo.docx') {
  return (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: file })).docId;
}

async function agentEditsPayment(hub: RunningHub, docId: string) {
  const anchors = (await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId })).anchors;
  const payment = anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
  const result = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: payment.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'R3f' });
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

async function pick(page: Page, fileName: string) {
  await page.getByTitle('Zmień lub wgraj plik .docx').click();
  await page.getByRole('button', { name: new RegExp(fileName.replace('.', '\\.')) }).click();
}

test.describe('R3f', () => {
  test('1: a footnote edit is never "saved" while it is not in the saved package', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: the footnote word is "saved" but word/footnotes.xml never gets it');
    const hub = await startHub(['umowa-lo']);
    try {
      await openWindow(page, hub);
      const docId = await docIdOf(hub);
      const word = 'przypisq';
      const note = page.locator('[data-note-kind="footnote"]').first();
      await note.scrollIntoViewIfNeeded();
      const box = (await note.boundingBox())!;
      await page.mouse.dblclick(box.x + box.width / 2, box.y + box.height / 2);
      await page.waitForTimeout(300);
      await page.keyboard.type(` ${word}`, { delay: 15 });
      await page.waitForTimeout(3000);
      const shown = (await windowText(page)).includes(word);
      const saved = await savedStatus(page).isVisible();
      const parts = await packageParts(hub, docId);
      const inPackage = Object.values(parts).some((text) => text.includes(word));
      const inFootnotes = (parts['word/footnotes.xml'] ?? '').includes(word);
      console.log(`R3f footnote: shown ${shown}, saved ${saved}, in package ${inPackage}, in footnotes.xml ${inFootnotes}`);
      expect(inFootnotes, 'footnotes are read-only: the word never lands in them').toBe(false);
      expect(shown && saved && !inPackage, 'a shown word is never "saved" without being in the package').toBe(false);
    } finally {
      await hub.stop();
    }
  });

  test('2: switching documents right after typing keeps the word (in the hub when the lawyer comes back)', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: the picker switch discards the unsaved word');
    const hub = await startHub(['umowa-lo', 'a1-lo']);
    try {
      const docId = await docIdOf(hub); // the hub's active document (the workspace lists a1-lo first)
      await openWindow(page, hub);
      const word = 'przelaczq';
      await caretAtEnd(page, 'UMOWA O ŚWIADCZENIE');
      await page.keyboard.type(` ${word}`, { delay: 10 });
      await pick(page, 'a1-lo.docx');
      await page.waitForTimeout(1500);
      const stayed = await page.getByText('Umowę sporządzono').first().isVisible();
      if (!stayed) {
        await pick(page, 'umowa-lo.docx');
        await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
      }
      const shown = (await windowText(page)).includes(word);
      const inHub = (await packageText(hub, docId)).includes(word);
      console.log(`R3f switch: stayed on the document ${stayed}, word shown ${shown}, in hub ${inHub}`);
      expect(inHub || (stayed && shown), 'the word is in the hub, or the window stayed with the word shown').toBe(true);
    } finally {
      await hub.stop();
    }
  });

  test('3a: keys typed during the initial working-copy fetch are reported with a count', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: keys during the initial fetch are dropped silently');
    const hub = await startHub(['umowa-lo']);
    try {
      const hold = await holdNextFetch(page);
      await page.goto(hub.launchUrl);
      await hold.held;
      await page.waitForTimeout(300);
      await page.keyboard.type('wczesneq', { delay: 10 });
      hold.release();
      await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
      await page.waitForTimeout(500);
      const shown = (await windowText(page)).includes('wczesneq');
      const banner = page.getByTestId('folio-dropped-input');
      const told = (await banner.isVisible()) ? await banner.textContent() : null;
      console.log(`R3f initial fetch: shown ${shown}, message ${JSON.stringify(told)}`);
      expect(shown || /: 8\)/.test(told ?? ''), 'the keys are in the window, or the message gives the count (8)').toBe(true);
    } finally {
      await hub.stop();
    }
  });

  test('3b: a native text commit (insertText, as an IME commit) during an assistant update is shown or reported', async ({ page }) => {
    const hub = await startHub(['umowa-lo']);
    try {
      await openWindow(page, hub);
      const docId = await docIdOf(hub);
      const client = await page.context().newCDPSession(page);
      await client.send('Emulation.setCPUThrottlingRate', { rate: 4 });
      const hold = await holdNextFetch(page);
      await agentEditsPayment(hub, docId);
      await hold.held;
      await caretAtEnd(page, 'Umowę sporządzono');
      hold.release();
      const installing = await page.getByTestId('folio-installing').waitFor({ state: 'attached', timeout: 5_000 }).then(() => true, () => false);
      await page.keyboard.insertText('imeslowoq');
      await client.send('Emulation.setCPUThrottlingRate', { rate: 1 });
      await expect(savedStatus(page).or(page.getByTestId('folio-conflict'))).toBeVisible({ timeout: 15_000 });
      await page.waitForTimeout(1000);
      const shown = (await windowText(page)).includes('imeslowoq');
      const told = await page.getByTestId('folio-dropped-input').isVisible();
      console.log(`R3f insertText: during install ${installing}, shown ${shown}, message ${told}`);
      expect(shown || told).toBe(true);
    } finally {
      await hub.stop();
    }
  });

  test('4: double-clicking the empty header slot and then editing the body adds no header or footer part', async ({ page }) => {
    const hub = await startHub(['a1-lo']);
    try {
      await page.goto(hub.launchUrl);
      await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
      await page.waitForTimeout(2000);
      const docId = await docIdOf(hub, 'a1-lo.docx');
      const before = Object.keys(await packageParts(hub, docId)).filter((name) => /header|footer/.test(name));
      const pageBox = (await page.locator('.layout-page').first().boundingBox())!;
      await page.mouse.dblclick(pageBox.x + pageBox.width / 2, pageBox.y + 30);
      await page.waitForTimeout(400);
      await page.keyboard.press('Escape');
      await page.mouse.dblclick(pageBox.x + pageBox.width / 2, pageBox.y + pageBox.height - 30);
      await page.waitForTimeout(400);
      await page.keyboard.press('Escape');
      const body = await page.evaluate(() => {
        const bodyRoot = [...document.querySelectorAll('.ProseMirror')].sort((x, y) => y.querySelectorAll('p').length - x.querySelectorAll('p').length)[0];
        return ([...bodyRoot.querySelectorAll('p[data-para-id]')].find((el) => (el.textContent ?? '').trim().length > 5)?.textContent ?? '').slice(0, 20);
      });
      await caretAtEnd(page, body);
      await page.keyboard.type(' trescq', { delay: 10 });
      await expect(savedStatus(page).or(page.getByTestId('folio-conflict'))).toBeVisible({ timeout: 15_000 });
      await page.waitForTimeout(2500);
      const parts = await packageParts(hub, docId);
      const after = Object.keys(parts).filter((name) => /header|footer/.test(name));
      console.log(`R3f empty slot: header/footer parts before ${JSON.stringify(before)}, after ${JSON.stringify(after)}; body word in package ${Object.values(parts).some((t) => t.includes('trescq'))}`);
      expect(after).toEqual(before);
    } finally {
      await hub.stop();
    }
  });

  test('5: after an assistant reload the next word lands where the caret was, or a notice says the caret moved', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: the caret silently moves to the start of the document');
    const hub = await startHub(['umowa-lo']);
    try {
      await openWindow(page, hub);
      const docId = await docIdOf(hub);
      await caretAtEnd(page, 'Umowę sporządzono');
      await page.keyboard.type(' a', { delay: 10 });
      await expect(savedStatus(page)).toBeVisible({ timeout: 10_000 });
      await page.waitForTimeout(1200);
      await agentEditsPayment(hub, docId);
      await expect(page.getByText('21 dni').locator('visible=true').first()).toBeVisible({ timeout: 10_000 });
      await page.waitForTimeout(500);
      await page.keyboard.type(' kursorq', { delay: 10 });
      await expect(savedStatus(page)).toBeVisible({ timeout: 10_000 });
      const where = await page.evaluate(() => [...document.querySelectorAll('.ProseMirror p[data-para-id]')].find((el) => (el.textContent ?? '').includes('kursorq'))?.textContent ?? '');
      const notice = await page.getByTestId('folio-caret-moved').isVisible();
      console.log(`R3f caret: paragraph holding the word ${JSON.stringify(where.slice(0, 60))}…, notice ${notice}`);
      expect(where.includes('Umowę sporządzono') && where.trimEnd().endsWith('a kursorq') || notice).toBe(true);
    } finally {
      await hub.stop();
    }
  });
});

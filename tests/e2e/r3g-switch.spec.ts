/**
 * R3g (Sol's review of R3f), synthetic fixtures only. A document switch is committed when the lawyer picks a file;
 * from then on (flush the old document → open the new one → install it) nothing typed may vanish silently:
 * 1. pick another document while its open request is delayed, press Escape (the picker closes), type in the old
 *    document: the typed word is in the hub's copy of the old document, or a visible message says how many inputs
 *    were not accepted;
 * 2. a late answer of an abandoned open never replaces the document the lawyer works in.
 */
import { test, expect, type Page, type Route } from '@playwright/test';
import JSZip from 'jszip';
import { TOKEN, api, startHub, type RunningHub } from './hub';

/** Reproduce commit: these fail before the fix (expected failure); the fix sets this to false. */
const REPRO_FAILS = false;

async function docIdOf(hub: RunningHub, file = 'umowa-lo.docx') {
  return (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: file })).docId;
}

async function openUmowa(page: Page, hub: RunningHub) {
  const docId = await docIdOf(hub); // the hub's active document (the workspace lists a1-lo first)
  await page.goto(hub.launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
  return docId;
}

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

async function packageText(hub: RunningHub, docId: string): Promise<string> {
  const response = await fetch(`${hub.origin}/api/documents/${docId}/working-copy`, { headers: { 'X-LexDocx-Token': TOKEN } });
  expect(response.status).toBe(200);
  const zip = await JSZip.loadAsync(await response.arrayBuffer());
  const parts = Object.keys(zip.files).filter((name) => name.startsWith('word/') && name.endsWith('.xml'));
  return (await Promise.all(parts.map(async (name) => (await zip.file(name)!.async('string')).replace(/<[^>]+>/g, '')))).join('\n');
}

/** Holds the browser's next open request (POST /api/documents/open) until released. */
async function holdNextOpen(page: Page) {
  let release!: () => void;
  const released = new Promise<void>((resolve) => { release = resolve; });
  let seen!: () => void;
  const held = new Promise<void>((resolve) => { seen = resolve; });
  let once = false;
  await page.route('**/api/documents/open', async (route: Route) => {
    if (once) return route.continue();
    once = true;
    seen();
    await released;
    await route.continue();
  });
  return { held, release };
}

async function pick(page: Page, fileName: string) {
  await page.getByTitle('Zmień lub wgraj plik .docx').click();
  await page.getByRole('dialog').getByRole('button', { name: new RegExp(fileName.replace('.', '\\.')) }).click();
}

test.describe('R3g', () => {
  test('1: typing during a slow switch (picker dismissed with Escape) is saved or reported, never lost silently', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: the old document accepts typing again and vanishes with it');
    const hub = await startHub(['umowa-lo', 'a1-lo']);
    try {
      const docId = await openUmowa(page, hub);
      const hold = await holdNextOpen(page);
      await pick(page, 'a1-lo.docx');
      await hold.held;
      await page.keyboard.press('Escape');
      await page.waitForTimeout(300);
      await caretAtEnd(page, 'UMOWA O ŚWIADCZENIE').catch(() => undefined);
      const word = 'wolnyq';
      await page.keyboard.type(` ${word}`, { delay: 10 });
      hold.release();
      await page.waitForTimeout(3000);
      const inHub = (await packageText(hub, docId)).includes(word);
      const told = page.getByTestId('switch-dropped-input').or(page.getByTestId('folio-dropped-input'));
      const message = (await told.first().isVisible()) ? await told.first().textContent() : null;
      console.log(`R3g slow switch: word in the old document's hub copy ${inHub}, message ${JSON.stringify(message)}`);
      expect(inHub || /: [1-9]\d*\)/.test(message ?? ''), 'the word is in the hub, or a visible message gives the count').toBe(true);
    } finally {
      await hub.stop();
    }
  });

  test('2: a late answer of an abandoned open never replaces the document the lawyer works in', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: the late answer replaces the window');
    const hub = await startHub(['umowa-lo', 'a1-lo']);
    try {
      const docId = await openUmowa(page, hub);
      const hold = await holdNextOpen(page);
      await pick(page, 'a1-lo.docx');
      await hold.held;
      await page.keyboard.press('Escape');
      await pick(page, 'umowa-lo.docx'); // the lawyer changes their mind: this open is answered at once
      await page.waitForTimeout(1500);
      hold.release(); // the abandoned open of a1-lo answers late
      await page.waitForTimeout(3000);
      const shownDoc = await page.getByTestId('folio-view').getAttribute('data-doc-id');
      console.log(`R3g late answer: window shows ${shownDoc === docId ? 'umowa-lo (the chosen document)' : `another document (${shownDoc})`}`);
      expect(shownDoc).toBe(docId);
    } finally {
      await hub.stop();
    }
  });
});

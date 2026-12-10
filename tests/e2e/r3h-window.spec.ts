/**
 * R3h (Sol's review of R3f/R3g), synthetic fixtures only:
 * 1. formatting the owner needs (bold, numbered list, bullet list, Heading 1/2, undo) reaches the hub on all six
 *    fixtures; a refused save never keeps later valid edits from saving;
 * 2. "Zapisz kopię" right after typing writes a copy that holds the word (or refuses with a message);
 * 4. after an abandoned switch (B delayed, Escape, A chosen, B answers late) a reload shows A, the window's document;
 * 5. typing on the initial "Łączenie" screen is reported.
 */
import fs from 'node:fs';
import path from 'node:path';
import { test, expect, type Page, type Route } from '@playwright/test';
import JSZip from 'jszip';
import { TOKEN, api, startHub, type RunningHub } from './hub';

/** Reproduce commit: these fail before the fix (expected failure); the fix sets this to false. */
const REPRO_FAILS = false;

const FIXTURES = ['umowa-lo', 'a1-lo', 'recenzja-lo', 'fx5-lo', 'genb-gen', 'p3000-lo'];

async function packageText(hub: RunningHub, docId: string): Promise<string> {
  const response = await fetch(`${hub.origin}/api/documents/${docId}/working-copy`, { headers: { 'X-LexDocx-Token': TOKEN } });
  expect(response.status).toBe(200);
  const zip = await JSZip.loadAsync(await response.arrayBuffer());
  return (await zip.file('word/document.xml')!.async('string')).replace(/<[^>]+>/g, '');
}

async function docIdOf(hub: RunningHub, file: string) {
  return (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: file })).docId;
}

/** Caret at the end of the longest paragraph of the body editing surface; returns a piece of its text. */
async function caretInBody(page: Page): Promise<string> {
  const text = await page.evaluate(() => {
    const body = [...document.querySelectorAll('.ProseMirror')].sort((x, y) => y.querySelectorAll('p').length - x.querySelectorAll('p').length)[0];
    // A paragraph without tracked changes or comments (the hub refuses edits that touch another author's markup).
    const p = [...body.querySelectorAll('p[data-para-id]')].filter((el) => (el.textContent ?? '').trim().length > 10 && !/insert|delet|tracked|change|comment/i.test(el.outerHTML))
      .sort((x, y) => (y.textContent ?? '').length - (x.textContent ?? '').length)[0];
    if (!p) return null;
    (body as HTMLElement).focus();
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;
    while (walker.nextNode()) last = walker.currentNode as Text;
    const range = document.createRange();
    range.setStart(last!, last!.length);
    range.collapse(true);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    return (p.textContent ?? '').slice(0, 20);
  });
  expect(text).not.toBeNull();
  return text!;
}

const savedStatus = (page: Page) => page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie');

/** Waits for "saved" (never a refusal/conflict) after the autosave idle time; the word must be in the hub. */
async function expectSaved(page: Page, hub: RunningHub, docId: string, word: string, step: string) {
  await page.waitForTimeout(1200);
  await expect(savedStatus(page).or(page.getByTestId('folio-conflict')), step).toBeVisible({ timeout: 60_000 }); // p3000-lo saves slowly
  const conflict = page.getByTestId('folio-conflict');
  const refused = (await conflict.isVisible()) ? await conflict.textContent() : null;
  expect(refused, `${step}: no refusal`).toBeNull();
  expect((await packageText(hub, docId)).includes(word), `${step}: "${word}" is in the hub`).toBe(true);
}

/** The paragraph styles folio's style list offers for the document. */
async function styleNames(page: Page): Promise<string[]> {
  await page.locator('[data-testid="folio-view"] button[role="combobox"]').first().click();
  await page.getByRole('option').first().waitFor({ timeout: 5_000 });
  const options = (await page.getByRole('option').allTextContents()).map((text) => text.trim());
  await page.keyboard.press('Escape');
  return options;
}

/** Applies a paragraph style from folio's style list. */
async function styleTo(page: Page, name: string) {
  await page.locator('[data-testid="folio-view"] button[role="combobox"]').first().click();
  await page.getByRole('option', { name, exact: true }).first().click();
}

test.describe('R3h', () => {
  for (const fixture of FIXTURES) {
    test(`1: bold, numbered list, bullet list, Heading 1/2 and undo reach the hub (${fixture})`, async ({ page }) => {
      test.setTimeout(600_000); // p3000-lo (3000 paragraphs): each save takes several seconds; the run took 3.1 and >4 min
      test.fail(REPRO_FAILS, 'reproduce commit: the numbered list changes word/numbering.xml and the guard blocks every later save');
      const hub = await startHub([fixture]);
      try {
        const docId = await docIdOf(hub, `${fixture}.docx`);
        await page.goto(hub.launchUrl);
        await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
        await page.waitForTimeout(1500);
        await page.getByTestId('toggle-formatting-btn').click();
        // The synthetic fixtures define "Heading" (not "Heading 1/2"); genb-gen defines no heading style at all.
        const styles = await styleNames(page);
        const h1 = ['Nagłówek 1', 'Heading 1', 'Heading'].find((name) => styles.includes(name)) ?? null;
        const h2 = ['Nagłówek 2', 'Heading 2', 'Body Text'].find((name) => styles.includes(name) && name !== h1) ?? null;
        await caretInBody(page);
        const view = page.getByTestId('folio-view');
        await page.keyboard.type(' boldq', { delay: 10 });
        await page.keyboard.press('Shift+Home');
        await view.getByRole('button', { name: 'Pogrubienie' }).click();
        await page.keyboard.press('End');
        await expectSaved(page, hub, docId, 'boldq', 'bold');
        await page.keyboard.press('Enter');
        await page.keyboard.type('numerq', { delay: 10 });
        await view.getByRole('button', { name: 'Lista numerowana' }).click();
        await expectSaved(page, hub, docId, 'numerq', 'numbered list');
        // R3i: the bullet list button is hidden (folio saves it without bullets, see r3i-window.spec.ts).
        const bullet = view.getByRole('button', { name: 'Lista punktowana' });
        if (await bullet.isVisible()) {
          await page.keyboard.press('Enter');
          await page.keyboard.type('punktq', { delay: 10 });
          await bullet.click();
          await expectSaved(page, hub, docId, 'punktq', 'bullet list');
        }
        if (h1) {
          await page.keyboard.press('Enter');
          await page.keyboard.type('naglowekjedenq', { delay: 10 });
          await styleTo(page, h1);
          await expectSaved(page, hub, docId, 'naglowekjedenq', 'Heading 1');
        }
        if (h2) {
          await page.keyboard.press('Enter');
          await page.keyboard.type('naglowekdwaq', { delay: 10 });
          await styleTo(page, h2);
          await expectSaved(page, hub, docId, 'naglowekdwaq', 'Heading 2');
        }
        await view.getByRole('button', { name: 'Cofnij' }).click();
        await page.keyboard.type(' pocofnieciuq', { delay: 10 });
        await expectSaved(page, hub, docId, 'pocofnieciuq', 'undo, then typing');
        console.log(`R3h formatting ${fixture}: all steps saved (styles offered ${JSON.stringify(styles)}; heading style applied: ${h1}, second style applied: ${h2})`);
      } finally {
        await hub.stop();
      }
    });
  }

  test('2: "Zapisz kopię" right after typing writes a copy with the word, or refuses with a message', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: the success notice shows while the copy lacks the word');
    const hub = await startHub(['umowa-lo']);
    try {
      await docIdOf(hub, 'umowa-lo.docx');
      await page.goto(hub.launchUrl);
      await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
      const before = new Set(fs.readdirSync(hub.workspace));
      await caretInBody(page);
      await page.keyboard.type(' kopiaq', { delay: 5 });
      await page.getByTestId('topbar-more-btn').click();
      await page.getByTestId('menu-save-working-copy').click();
      const ok = page.getByText(/Zapisano kopię roboczą/);
      const refused = page.getByText(/Nie zapisano kopii/);
      await expect(ok.or(refused).first()).toBeVisible({ timeout: 20_000 });
      if (await ok.first().isVisible()) {
        const added = fs.readdirSync(hub.workspace).filter((name) => !before.has(name) && name.endsWith('.docx'));
        const texts = await Promise.all(added.map(async (name) => {
          const zip = await JSZip.loadAsync(fs.readFileSync(path.join(hub.workspace, name)));
          return (await zip.file('word/document.xml')!.async('string')).replace(/<[^>]+>/g, '');
        }));
        console.log(`R3h save copy: success notice; new files ${JSON.stringify(added)}; word in copy ${texts.some((t) => t.includes('kopiaq'))}`);
        expect(texts.some((t) => t.includes('kopiaq')), 'a confirmed copy holds the word').toBe(true);
      } else {
        console.log('R3h save copy: refused with a message');
      }
    } finally {
      await hub.stop();
    }
  });

  test('4: after an abandoned switch a reload shows the document the window installed', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: the late open of B makes the reload open B');
    const hub = await startHub(['umowa-lo', 'a1-lo']);
    try {
      await docIdOf(hub, 'umowa-lo.docx');
      await page.goto(hub.launchUrl);
      await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
      let release!: () => void;
      const released = new Promise<void>((resolve) => { release = resolve; });
      let once = false;
      let answered!: () => void;
      const lateAnswered = new Promise<void>((resolve) => { answered = resolve; });
      await page.route('**/api/documents/open', async (route: Route) => {
        if (once) return route.continue();
        once = true;
        await released;
        await route.continue();
        answered();
      });
      await page.getByTitle('Zmień lub wgraj plik .docx').click();
      await page.getByRole('dialog').getByRole('button', { name: /a1-lo\.docx/ }).click();
      await page.keyboard.press('Escape');
      await page.getByTitle('Zmień lub wgraj plik .docx').click();
      await page.getByRole('dialog').getByRole('button', { name: /umowa-lo\.docx/ }).click();
      await page.waitForTimeout(1500);
      release();
      await lateAnswered;
      await page.waitForTimeout(1000);
      await expect(page.getByText('Umowę sporządzono').first()).toBeVisible();
      await page.reload();
      await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
      await page.waitForTimeout(1500);
      const umowa = await page.getByText('Umowę sporządzono').first().isVisible();
      console.log(`R3h reload after an abandoned switch: shows umowa-lo ${umowa}`);
      expect(umowa).toBe(true);
    } finally {
      await hub.stop();
    }
  });

  test('5: typing on the initial "Łączenie" screen is reported', async ({ page }) => {
    test.fail(REPRO_FAILS, 'reproduce commit: keys on the connecting screen are dropped silently');
    const hub = await startHub(['umowa-lo']);
    try {
      let release!: () => void;
      const released = new Promise<void>((resolve) => { release = resolve; });
      let seen!: () => void;
      const held = new Promise<void>((resolve) => { seen = resolve; });
      await page.route('**/api/documents/active', async (route: Route) => {
        seen();
        await released;
        await route.continue();
      });
      await page.goto(hub.launchUrl);
      await held;
      await expect(page.getByText(/Łączenie z lokalnym Hubem/)).toBeVisible();
      await page.keyboard.type('laczenieq', { delay: 10 });
      // Programmatic edits are not the lawyer's input: never counted.
      await page.evaluate(() => document.execCommand('insertText', false, 'programq'));
      release();
      await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
      const banner = page.getByTestId('connecting-dropped-input');
      const message = (await banner.isVisible()) ? await banner.textContent() : null;
      console.log(`R3h connecting screen: message ${JSON.stringify(message)}`);
      expect(message ?? '').toMatch(/: 9\)/);
    } finally {
      await hub.stop();
    }
  });
});

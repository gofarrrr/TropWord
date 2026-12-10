/**
 * R3k (owner decisions D1-D3, bugs B1-B2), synthetic fixtures only.
 * B2: Enter in the middle of a paragraph (split), Backspace at a paragraph start (join), and undo/redo of both are
 * saved on all 6 fixtures; the hub then holds what the window shows (paragraph count and tracked paragraph marks).
 */
import { test, expect, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { TOKEN, api, startHub, type RunningHub } from './hub';

/** B2 was not reproduced on 5ccc514 (all steps saved on all 6 fixtures), so this stays a guard test. */
const B2_REPRO_FAILS = false;

const FIXTURES = ['umowa-lo', 'a1-lo', 'recenzja-lo', 'fx5-lo', 'genb-gen', 'p3000-lo'];

async function bodyXml(hub: RunningHub, docId: string): Promise<string> {
  const response = await fetch(`${hub.origin}/api/documents/${docId}/working-copy`, { headers: { 'X-LexDocx-Token': TOKEN } });
  expect(response.status).toBe(200);
  return (await JSZip.loadAsync(await response.arrayBuffer())).file('word/document.xml')!.async('string');
}

async function openFixture(page: Page, hub: RunningHub, fixture: string) {
  const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: `${fixture}.docx` })).docId;
  await page.goto(hub.launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await page.waitForTimeout(1500);
  return docId;
}

/**
 * Two neighbouring body paragraphs without tracked changes or comments (each over 10 characters); puts the caret
 * in the middle of the first ('middle', before a word) or at the start of the second ('start').
 */
async function caret(page: Page, where: 'middle' | 'start'): Promise<void> {
  const ok = await page.evaluate((mode) => {
    const body = [...document.querySelectorAll('.ProseMirror')].sort((x, y) => y.querySelectorAll('p').length - x.querySelectorAll('p').length)[0];
    const clean = (el: Element | null) => !!el && el.matches('p[data-para-id]') && (el.textContent ?? '').trim().length > 10
      && !/insert|delet|tracked|change|comment/i.test(el.outerHTML);
    const plain = (el: Element | null) => clean(el) && !el!.hasAttribute('data-list-marker');
    const paragraphs = [...body.querySelectorAll('p[data-para-id]')];
    // Prefer two paragraphs outside a list (a1-lo has only list items: there Backspace first removes the number).
    // Neighbours in the same container (not two table cells: Backspace at a cell start joins nothing).
    const next = (el: Element) => (el.nextElementSibling === paragraphs[paragraphs.indexOf(el) + 1] ? el.nextElementSibling : null);
    const pair = paragraphs.find((el) => plain(el) && plain(next(el)) && (el.textContent ?? '').includes(' '))
      ?? paragraphs.find((el) => clean(el) && clean(next(el)) && (el.textContent ?? '').includes(' '));
    if (!pair) return false;
    const target = mode === 'middle' ? pair : paragraphs[paragraphs.indexOf(pair) + 1];
    (body as HTMLElement).focus();
    const walker = document.createTreeWalker(target, NodeFilter.SHOW_TEXT);
    const texts: Text[] = [];
    while (walker.nextNode()) texts.push(walker.currentNode as Text);
    const range = document.createRange();
    if (mode === 'start') {
      range.setStart(texts[0], 0);
    } else {
      const text = texts.find((t) => t.data.trim().length > 6 && t.data.indexOf(' ', 2) > 0) ?? texts[0];
      range.setStart(text, text.data.indexOf(' ', Math.floor(text.data.length / 2)) + 1 || Math.floor(text.data.length / 2));
    }
    range.collapse(true);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    return true;
  }, where);
  expect(ok, 'two neighbouring clean paragraphs').toBe(true);
}

const savedStatus = (page: Page) => page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie');

async function expectSavedClean(page: Page, step: string) {
  await page.waitForTimeout(1200);
  await expect(savedStatus(page).or(page.getByTestId('folio-conflict')), step).toBeVisible({ timeout: 120_000 });
  const conflict = page.getByTestId('folio-conflict');
  expect((await conflict.isVisible()) ? await conflict.textContent() : null, `${step}: no refusal or conflict`).toBeNull();
}

const paragraphs = (xml: string) => (xml.match(/<w:p[\s>]/g) ?? []).length;
/** Paragraph marks with a tracked deletion (a tracked join). */
const deletedMarks = (xml: string) => (xml.match(/<w:pPr>(?:(?!<\/w:pPr>)[\s\S])*<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<w:del\b/g) ?? []).length;

test.describe('R3k late save', () => {
  test('a save answered after the window\'s 15 s limit lands in the hub; a numbered list applied meanwhile is saved on top, without a conflict (umowa-lo)', async ({ page }) => {
    test.setTimeout(180_000);
    const hub = await startHub(['umowa-lo']);
    try {
      const docId = await openFixture(page, hub, 'umowa-lo');
      await caret(page, 'middle');
      let firstLanded!: () => void;
      const landed = new Promise<void>((resolve) => { firstLanded = resolve; });
      let seen!: () => void;
      const held = new Promise<void>((resolve) => { seen = resolve; });
      let count = 0;
      await page.route('**/editor-save', async (route) => {
        count += 1;
        if (count === 1) {
          seen();
          await new Promise((resolve) => setTimeout(resolve, 16_000)); // past the window's 15 s limit
          const response = await route.fetch(); // it reaches the hub and is applied
          firstLanded();
          await route.fulfill({ response });
          return;
        }
        await landed; // the retry reaches the hub after the late save
        await route.continue();
      });
      await page.keyboard.type('spoznionyq', { delay: 10 });
      await held;
      await page.getByTestId('toggle-formatting-btn').click();
      await page.getByTestId('folio-view').getByRole('button', { name: 'Lista numerowana' }).click();
      await page.waitForTimeout(20_000);
      await expectSavedClean(page, 'late save, then the numbered list');
      const xml = await bodyXml(hub, docId);
      const at = xml.indexOf('spoznionyq');
      const paragraph = xml.slice(xml.lastIndexOf('<w:p ', at), at);
      console.log(`R3k late save: requests ${count}, word in hub ${at > 0}, numbering in hub ${/<w:numPr>/.test(paragraph)}`);
      expect(at).toBeGreaterThan(0);
      expect(paragraph).toMatch(/<w:numPr>/);
    } finally {
      await hub.stop();
    }
  });
});

test.describe('R3k B2', () => {
  for (const fixture of FIXTURES) {
    test(`B2: split and join, undo and redo of both, are saved (${fixture})`, async ({ page }) => {
      test.setTimeout(900_000);
      test.fail(B2_REPRO_FAILS, 'reproduce commit: undo of a join is refused');
      const hub = await startHub([fixture]);
      try {
        const docId = await openFixture(page, hub, fixture);
        await page.getByTestId('toggle-formatting-btn').click();
        const view = page.getByTestId('folio-view');
        const undo = () => view.getByRole('button', { name: 'Cofnij' }).click();
        const redo = () => view.getByRole('button', { name: 'Wykonaj ponownie' }).click();
        const start = await bodyXml(hub, docId);
        const count0 = paragraphs(start);
        const marks0 = deletedMarks(start);
        // Split.
        await caret(page, 'middle');
        await page.keyboard.press('Enter');
        await expectSavedClean(page, 'split');
        expect(paragraphs(await bodyXml(hub, docId)), 'split: one more paragraph').toBe(count0 + 1);
        await undo();
        await expectSavedClean(page, 'undo of the split');
        expect(paragraphs(await bodyXml(hub, docId)), 'undo of the split: as before').toBe(count0);
        await redo();
        await expectSavedClean(page, 'redo of the split');
        expect(paragraphs(await bodyXml(hub, docId)), 'redo of the split').toBe(count0 + 1);
        await undo();
        await expectSavedClean(page, 'undo of the split again');
        // Join: Backspace at the start of the second paragraph (in a list item the first removes the number, the second the indent).
        await caret(page, 'start');
        const where = () => page.evaluate(() => {
          const sel = window.getSelection()!;
          const p = (sel.anchorNode instanceof Element ? sel.anchorNode : sel.anchorNode?.parentElement)?.closest('p');
          return `${sel.anchorOffset} in "${(sel.anchorNode?.textContent ?? '').slice(0, 20)}" para "${(p?.textContent ?? '').slice(0, 40)}" prev "${(p?.previousElementSibling?.textContent ?? '').slice(-30)}"`;
        });
        console.log(`R3k B2 ${fixture} caret before join: ${await where()}`);
        let presses = 0;
        let joined = '';
        do {
          await page.keyboard.press('Backspace');
          presses += 1;
          console.log(`R3k B2 ${fixture} after Backspace ${presses}: ${await where()}`);
          await expectSavedClean(page, `join, Backspace ${presses}`);
          joined = await bodyXml(hub, docId);
        } while (deletedMarks(joined) === marks0 && presses < 3);
        if (deletedMarks(joined) !== marks0 + 1) {
          const before = new Set(start.split('</w:p>'));
          console.log(`R3k B2 ${fixture} join changed: ${joined.split('</w:p>').filter((p) => !before.has(p)).join('\n---\n').slice(0, 1500)}`);
        }
        expect(deletedMarks(joined), 'join: a tracked deleted paragraph mark').toBe(marks0 + 1);
        await undo();
        await expectSavedClean(page, 'undo of the join');
        expect(deletedMarks(await bodyXml(hub, docId)), 'undo of the join: the paragraph mark is back').toBe(marks0);
        await redo();
        await expectSavedClean(page, 'redo of the join');
        expect(deletedMarks(await bodyXml(hub, docId)), 'redo of the join').toBe(marks0 + 1);
        console.log(`R3k B2 ${fixture}: split, join and their undo/redo saved (paragraphs ${count0}, deleted marks ${marks0})`);
      } finally {
        await hub.stop();
      }
    });
  }
});

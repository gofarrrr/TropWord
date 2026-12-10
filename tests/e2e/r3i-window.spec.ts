/**
 * R3i (Sol's review of R3h), synthetic fixtures only:
 * 1. undo and redo of the lawyer's own deletion, insertion and formatting are saved (the hub never answers 422 for
 *    the lawyer's own tracked changes);
 * 2. a bullet list the window shows is what gets saved (the level's w:numFmt is "bullet"), or the window offers no
 *    bullet list;
 * 3. bold applied while a save is in flight reaches the hub (deterministic: the save response is held).
 * Reproduced on f80c608: 1 (umowa-lo, a1-lo, recenzja-lo) and 2 (all three: numId 2, w:numFmt="none"). 3 passed on
 * f80c608 (bold was saved), so it stays a guard test.
 */
import { test, expect, type Page, type Route } from '@playwright/test';
import JSZip from 'jszip';
import { TOKEN, api, startHub, type RunningHub } from './hub';

/** Reproduce commit: these fail before the fix (expected failure); the fix sets this to false. */
const REPRO_FAILS = false;
/** R3j reproduce commit: the dash workaround does not save the typed text exactly (expected failure until the fix). */
const R3J_REPRO_FAILS = false;

async function documentXml(hub: RunningHub, docId: string): Promise<JSZip> {
  const response = await fetch(`${hub.origin}/api/documents/${docId}/working-copy`, { headers: { 'X-LexDocx-Token': TOKEN } });
  expect(response.status).toBe(200);
  return JSZip.loadAsync(await response.arrayBuffer());
}

const bodyXml = async (hub: RunningHub, docId: string) => (await documentXml(hub, docId)).file('word/document.xml')!.async('string');

async function openFixture(page: Page, hub: RunningHub, fixture: string) {
  const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: `${fixture}.docx` })).docId;
  await page.goto(hub.launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await page.waitForTimeout(1500);
  return docId;
}

/**
 * A body paragraph without tracked changes or comments; selects `which` ('end': caret at its end; 'lastWord': its
 * last word of at least 5 letters). Returns the selected word ('' for 'end').
 */
async function select(page: Page, which: 'end' | 'lastWord' | { word: string }): Promise<string> {
  const word = await page.evaluate((mode) => {
    const body = [...document.querySelectorAll('.ProseMirror')].sort((x, y) => y.querySelectorAll('p').length - x.querySelectorAll('p').length)[0];
    const paragraphs = [...body.querySelectorAll('p[data-para-id]')];
    const clean = paragraphs.filter((el) => (el.textContent ?? '').trim().length > 10 && !/insert|delet|tracked|change|comment/i.test(el.outerHTML));
    const target = typeof mode === 'object'
      ? paragraphs.find((el) => (el.textContent ?? '').includes(mode.word))
      : clean.sort((x, y) => (y.textContent ?? '').length - (x.textContent ?? '').length)[0];
    if (!target) return null;
    (body as HTMLElement).focus();
    const texts: Text[] = [];
    const walker = document.createTreeWalker(target, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) texts.push(walker.currentNode as Text);
    const range = document.createRange();
    let chosen = '';
    if (mode === 'end') {
      const last = texts[texts.length - 1];
      range.setStart(last, last.length);
      range.collapse(true);
    } else {
      const wanted = typeof mode === 'object' ? mode.word : null;
      for (let i = texts.length - 1; i >= 0 && !chosen; i--) {
        const text = texts[i].data;
        const matches = [...text.matchAll(/[\p{L}]{5,}/gu)];
        const match = wanted ? matches.find((m) => m[0] === wanted) : matches[matches.length - 1];
        if (!match) continue;
        range.setStart(texts[i], match.index!);
        range.setEnd(texts[i], match.index! + match[0].length);
        chosen = match[0];
      }
    }
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    return chosen;
  }, which);
  expect(word).not.toBeNull();
  return word!;
}

const savedStatus = (page: Page) => page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie');

async function expectSavedClean(page: Page, step: string) {
  await page.waitForTimeout(1200);
  await expect(savedStatus(page).or(page.getByTestId('folio-conflict')), step).toBeVisible({ timeout: 60_000 });
  const conflict = page.getByTestId('folio-conflict');
  expect((await conflict.isVisible()) ? await conflict.textContent() : null, `${step}: no refusal or conflict`).toBeNull();
}

/** The word is inside a tracked deletion in the saved body. */
const deletedIn = (xml: string, word: string) => new RegExp(`<w:del\\b[^>]*>(?:(?!</w:del>)[\\s\\S])*${word}`).test(xml);
/** The word is in a run with bold in the saved body. */
const boldIn = (xml: string, word: string) => new RegExp(`<w:r\\b[^>]*>(?:(?!</w:r>)[\\s\\S])*<w:b(?:\\s[^>]*)?/>(?:(?!</w:r>)[\\s\\S])*${word}`).test(xml);

test.describe('R3i', () => {
  for (const fixture of ['umowa-lo', 'a1-lo', 'recenzja-lo']) {
    test(`1: undo/redo of own deletion, insertion and bold are saved (${fixture})`, async ({ page }) => {
      test.setTimeout(400_000);
      test.fail(REPRO_FAILS, 'reproduce commit: undo of a saved own deletion is refused (422)');
      const hub = await startHub([fixture]);
      try {
        const docId = await openFixture(page, hub, fixture);
        await page.getByTestId('toggle-formatting-btn').click();
        const view = page.getByTestId('folio-view');
        const undo = () => view.getByRole('button', { name: 'Cofnij' }).click();
        const redo = () => view.getByRole('button', { name: 'Wykonaj ponownie' }).click();
        // Deletion of original text.
        const word = await select(page, 'lastWord');
        await page.keyboard.press('Delete');
        await expectSavedClean(page, 'deletion');
        expect(deletedIn(await bodyXml(hub, docId), word), 'the deletion is saved').toBe(true);
        await undo();
        await expectSavedClean(page, 'undo of the deletion');
        expect(deletedIn(await bodyXml(hub, docId), word), 'undo removed the deletion in the hub').toBe(false);
        await redo();
        await expectSavedClean(page, 'redo of the deletion');
        expect(deletedIn(await bodyXml(hub, docId), word), 'redo saved the deletion again').toBe(true);
        // Insertion.
        await select(page, 'end');
        await page.keyboard.type(' wstawkaq', { delay: 10 });
        await expectSavedClean(page, 'insertion');
        await undo();
        await expectSavedClean(page, 'undo of the insertion');
        expect((await bodyXml(hub, docId)).includes('wstawkaq'), 'undo removed the insertion in the hub').toBe(false);
        await redo();
        await expectSavedClean(page, 'redo of the insertion');
        expect((await bodyXml(hub, docId)).includes('wstawkaq'), 'redo saved the insertion again').toBe(true);
        // Bold on the inserted word.
        await select(page, { word: 'wstawkaq' });
        await view.getByRole('button', { name: 'Pogrubienie' }).click();
        await expectSavedClean(page, 'bold');
        expect(boldIn(await bodyXml(hub, docId), 'wstawkaq'), 'bold is saved').toBe(true);
        await undo();
        await expectSavedClean(page, 'undo of bold');
        expect(boldIn(await bodyXml(hub, docId), 'wstawkaq'), 'undo removed bold in the hub').toBe(false);
        await redo();
        await expectSavedClean(page, 'redo of bold');
        expect(boldIn(await bodyXml(hub, docId), 'wstawkaq'), 'redo saved bold again').toBe(true);
        console.log(`R3i undo/redo ${fixture}: deletion of "${word}", insertion and bold saved after each undo and redo`);
      } finally {
        await hub.stop();
      }
    });
  }

  for (const fixture of ['umowa-lo', 'a1-lo', 'recenzja-lo']) {
    test(`2: a bullet list is saved as a bullet list, or the window offers none (${fixture})`, async ({ page }) => {
      test.fail(REPRO_FAILS, 'reproduce commit: the saved level has w:numFmt="none"');
      const hub = await startHub([fixture]);
      try {
        const docId = await openFixture(page, hub, fixture);
        await page.getByTestId('toggle-formatting-btn').click();
        const button = page.getByTestId('folio-view').getByRole('button', { name: 'Lista punktowana' });
        if (!(await button.isVisible())) {
          await expect(page.getByTestId('folio-bullet-hint')).toBeVisible();
          console.log(`R3i bullet ${fixture}: the window offers no bullet list (hint shown)`);
          return;
        }
        await select(page, 'end');
        await page.keyboard.press('Enter');
        await page.keyboard.type('punktq', { delay: 10 });
        await button.click();
        await expectSavedClean(page, 'bullet list');
        const zip = await documentXml(hub, docId);
        const xml = await zip.file('word/document.xml')!.async('string');
        const at = xml.indexOf('punktq');
        const para = xml.slice(xml.lastIndexOf('<w:p ', at), at);
        const numId = /<w:numId w:val="(\d+)"/.exec(para)?.[1];
        const ilvl = /<w:ilvl w:val="(\d+)"/.exec(para)?.[1] ?? '0';
        const numbering = (await zip.file('word/numbering.xml')?.async('string')) ?? '';
        const abs = new RegExp(`<w:num w:numId="${numId}"[^>]*>\\s*<w:abstractNumId w:val="(\\d+)"`).exec(numbering)?.[1];
        const absXml = new RegExp(`<w:abstractNum [^>]*w:abstractNumId="${abs}"[\\s\\S]*?</w:abstractNum>`).exec(numbering)?.[0] ?? '';
        const format = new RegExp(`<w:lvl w:ilvl="${ilvl}"[\\s\\S]*?<w:numFmt w:val="([^"]+)"`).exec(absXml)?.[1];
        console.log(`R3i bullet ${fixture}: numId ${numId}, level ${ilvl}, numFmt ${format}`);
        expect(format).toBe('bullet');
      } finally {
        await hub.stop();
      }
    });
  }

  for (const fixture of ['umowa-lo', 'a1-lo', 'recenzja-lo']) {
    test(`2b: typing "- " at the start of a paragraph never saves a list without bullets (${fixture})`, async ({ page }) => {
      test.fail(R3J_REPRO_FAILS, 'R3j reproduce commit: the space after "-" is not saved as typed');
      const hub = await startHub([fixture]);
      try {
        const docId = await openFixture(page, hub, fixture);
        await select(page, 'end');
        await page.keyboard.press('Enter');
        await page.keyboard.type('- myslnikq', { delay: 20 });
        await expectSavedClean(page, 'dash autoformat');
        const zip = await documentXml(hub, docId);
        const xml = await zip.file('word/document.xml')!.async('string');
        const at = xml.indexOf('myslnikq');
        expect(at, 'the typed word is saved').toBeGreaterThan(0);
        const para = xml.slice(xml.lastIndexOf('<w:p ', at), at);
        const numId = /<w:numPr>[\s\S]*?<w:numId w:val="(\d+)"/.exec(para.replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/g, ''))?.[1];
        let format: string | undefined;
        if (numId && numId !== '0') {
          const ilvl = /<w:ilvl w:val="(\d+)"/.exec(para)?.[1] ?? '0';
          const numbering = (await zip.file('word/numbering.xml')?.async('string')) ?? '';
          const abs = new RegExp(`<w:num w:numId="${numId}"[^>]*>\\s*<w:abstractNumId w:val="(\\d+)"`).exec(numbering)?.[1];
          const absXml = new RegExp(`<w:abstractNum [^>]*w:abstractNumId="${abs}"[\\s\\S]*?</w:abstractNum>`).exec(numbering)?.[0] ?? '';
          format = new RegExp(`<w:lvl w:ilvl="${ilvl}"[\\s\\S]*?<w:numFmt w:val="([^"]+)"`).exec(absXml)?.[1];
        }
        console.log(`R3i dash autoformat ${fixture}: numId ${numId ?? 'none'}, numFmt ${format ?? '-'}`);
        // a1-lo: Enter after a numbered paragraph continues its numbered list (decimal), which is what the window shows.
        expect(format, 'no list level without bullets').not.toBe('none');
        // R3j: what the lawyer typed is what is saved: "-", an ordinary space, the word (deleted text left out).
        const paragraphXml = xml.slice(xml.lastIndexOf('<w:p ', at), xml.indexOf('</w:p>', at));
        const savedText = [...paragraphXml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');
        console.log(`R3j dash text ${fixture}: ${JSON.stringify(savedText)}`);
        expect(savedText.endsWith('- myslnikq'), 'the saved paragraph text is exactly what was typed').toBe(true);
      } finally {
        await hub.stop();
      }
    });
  }

  test('3b: a numbered list applied while a save is in flight reaches the hub (p3000-lo)', async ({ page }) => {
    test.setTimeout(400_000);
    const hub = await startHub(['p3000-lo']);
    try {
      const docId = await openFixture(page, hub, 'p3000-lo');
      await page.getByTestId('toggle-formatting-btn').click();
      await select(page, 'end');
      let release!: () => void;
      const released = new Promise<void>((resolve) => { release = resolve; });
      let seen!: () => void;
      const held = new Promise<void>((resolve) => { seen = resolve; });
      let once = false;
      await page.route('**/editor-save', async (route: Route) => {
        if (once) return route.continue();
        once = true;
        seen();
        await released;
        await route.continue();
      });
      await page.keyboard.press('Enter');
      await page.keyboard.type('listaq', { delay: 10 });
      await held; // the save of the typed paragraph is in flight
      await page.getByTestId('folio-view').getByRole('button', { name: 'Lista numerowana' }).click();
      release();
      await expectSavedClean(page, 'numbered list during a save in flight');
      await page.waitForTimeout(1500);
      await expectSavedClean(page, 'numbered list during a save in flight (settled)');
      const xml = await bodyXml(hub, docId);
      const at = xml.indexOf('listaq');
      const para = xml.slice(xml.lastIndexOf('<w:p ', at), at);
      console.log(`R3i list during save: word in hub ${at > 0}, numbering in hub ${/<w:numPr>/.test(para)}`);
      expect(at).toBeGreaterThan(0);
      expect(para).toMatch(/<w:numPr>/);
    } finally {
      await hub.stop();
    }
  });

  test('3: bold applied while a save is in flight reaches the hub (p3000-lo)', async ({ page }) => {
    test.setTimeout(400_000);
    const hub = await startHub(['p3000-lo']);
    try {
      const docId = await openFixture(page, hub, 'p3000-lo');
      await page.getByTestId('toggle-formatting-btn').click();
      await select(page, 'end');
      let release!: () => void;
      const released = new Promise<void>((resolve) => { release = resolve; });
      let seen!: () => void;
      const held = new Promise<void>((resolve) => { seen = resolve; });
      let once = false;
      await page.route('**/editor-save', async (route: Route) => {
        if (once) return route.continue();
        once = true;
        seen();
        await released;
        await route.continue();
      });
      await page.keyboard.type(' tlustyq', { delay: 10 });
      await held; // the save of the typed word is in flight
      await select(page, { word: 'tlustyq' });
      await page.getByTestId('folio-view').getByRole('button', { name: 'Pogrubienie' }).click();
      release();
      await expectSavedClean(page, 'bold during a save in flight');
      await page.waitForTimeout(1500);
      await expectSavedClean(page, 'bold during a save in flight (settled)');
      const xml = await bodyXml(hub, docId);
      console.log(`R3i bold during save: word in hub ${xml.includes('tlustyq')}, bold in hub ${boldIn(xml, 'tlustyq')}`);
      expect(boldIn(xml, 'tlustyq')).toBe(true);
    } finally {
      await hub.stop();
    }
  });
});

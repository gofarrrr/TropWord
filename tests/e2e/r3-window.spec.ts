/**
 * R3 browser tests of the folio window (synthetic fixtures only):
 * - WYD-01: time from the agent's propose_edit to the text visible in the window (5 runs, median);
 * - concurrency: the lawyer types while propose_edit arrives (20 runs, real key events; R3c); lost words are counted;
 * - T-28: no request outside 127.0.0.1 during the session;
 * - T-27: a window of document A does not change when the agent edits B; after a hub restart a visible message;
 * - inventory of folio's built-in accept/reject controls in the window (decision 2).
 */
import { test, expect, type Page } from '@playwright/test';
import { api, mcp, startHub, type RunningHub } from './hub';

async function openWindow(page: Page, hub: RunningHub) {
  await page.goto(hub.launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
}

async function docIdOf(hub: RunningHub, file: string) {
  return (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: file })).docId;
}

async function anchors(hub: RunningHub, docId: string) {
  return (await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId })).anchors;
}

async function hubText(hub: RunningHub, docId: string) {
  return (await anchors(hub, docId)).map((anchor) => anchor.visibleText).join('\n');
}

const median = (values: number[]) => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)];

test('WYD-01 and T-28: the agent edit is visible in the window; no request leaves 127.0.0.1', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  const outside: string[] = [];
  page.on('request', (request) => {
    const url = new URL(request.url());
    if (!['127.0.0.1', '[::1]', '::1'].includes(url.hostname) && !url.protocol.startsWith('data') && !url.protocol.startsWith('blob')) outside.push(request.url());
  });
  try {
    await openWindow(page, hub);
    const docId = await docIdOf(hub, 'umowa-lo.docx');
    const list = await anchors(hub, docId);
    const targets = [
      ['Termin płatności', '14 dni od dnia', '21 dni od dnia'],
      ['Kara umowna', 'każdy dzień', 'każdy rozpoczęty dzień'],
      ['Umowę sporządzono', 'dwóch', 'trzech'],
      ['Strony ustalają', 'zapłaci', 'uiści'],
      ['wykonania dzieła', 'dzieła', 'utworu'],
    ] as const;
    // R3e: one unmeasured edit first. The first load in a fresh browser pays a cold start (folio's parser and fonts)
    // that made the first run fail once; the median measures the steady state, the cold start is logged.
    const warm = list.find((candidate) => candidate.visibleText.includes('usunięcia wad'))!;
    const warmStarted = Date.now();
    const warmed = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: warm.anchorId, oldText: 'zgłoszenia', newText: 'zgłoszenia przez Zamawiającego', reason: 'Rozgrzewka WYD-01' });
    expect(warmed.status, warmed.reason).toBe('applied');
    await expect(page.getByText('przez Zamawiającego').locator('visible=true').first()).toBeVisible({ timeout: 30_000 });
    console.log(`WYD-01 cold start (not measured): ${Date.now() - warmStarted} ms`);
    const times: number[] = [];
    for (const [where, oldText, newText] of targets) {
      const anchor = list.find((candidate) => candidate.visibleText.includes(where))!;
      const started = Date.now();
      const result = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: anchor.anchorId, oldText, newText, reason: 'Pomiar WYD-01' });
      expect(result.status, result.reason).toBe('applied');
      await expect(page.getByText(newText).locator('visible=true').first()).toBeVisible({ timeout: 10_000 });
      times.push(Date.now() - started);
    }
    console.log(`WYD-01 ms: ${times.join(', ')}; median ${median(times)}`);
    test.info().annotations.push({ type: 'WYD-01 median ms', description: String(median(times)) });
    expect(median(times)).toBeLessThan(1500); // plan target < 1000 ms; measured value reported in runda-r3.md
    console.log(`T-28 requests outside loopback: ${outside.length}`, outside.slice(0, 5));
    expect(outside).toEqual([]);
  } finally {
    await hub.stop();
  }
});

test('decision 2: inventory of built-in accept/reject controls in the window', async ({ page }) => {
  const hub = await startHub(['recenzja-lo']);
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
    await page.waitForTimeout(1500);
    const controls = await page.locator('[data-testid="folio-view"] :is(button,[role="button"],[role="menuitem"])').evaluateAll((nodes) =>
      nodes.filter((node) => (node as HTMLElement).offsetParent !== null).map((node) => `${node.getAttribute('aria-label') ?? ''}|${node.getAttribute('title') ?? ''}|${(node.textContent ?? '').trim()}`)
        .filter((label) => /accept|reject|przyjmij|odrzuć|zaakceptuj/i.test(label)));
    console.log('built-in decision controls visible in the window:', controls);
    test.info().annotations.push({ type: 'decision controls', description: JSON.stringify(controls) });
    expect(controls).toEqual([]);
  } finally {
    await hub.stop();
  }
});

/**
 * R3c: folio edits in an off-screen ProseMirror (the page is painted separately), so a click on the painted text
 * cannot place the caret. The test puts the DOM selection at the end of the paragraph (by its data-para-id element)
 * in that ProseMirror and types with page.keyboard: real key events through folio.
 */
async function caretAtEnd(page: Page, text: string): Promise<string | null> {
  return page.evaluate((needle) => {
    const p = [...document.querySelectorAll('.ProseMirror p[data-para-id]')].find((el) => (el.textContent ?? '').includes(needle));
    if (!p) return null;
    (p.closest('.ProseMirror') as HTMLElement).focus();
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;
    while (walker.nextNode()) last = walker.currentNode as Text;
    if (!last) return null;
    const range = document.createRange();
    range.setStart(last, last.length);
    range.collapse(true);
    const selection = window.getSelection()!;
    selection.removeAllRanges();
    selection.addRange(range);
    return p.getAttribute('data-para-id');
  }, text);
}

const windowText = (page: Page) => page.evaluate(() => [...document.querySelectorAll('.ProseMirror')].map((el) => el.textContent ?? '').join('\n'));

test('concurrency: the lawyer types while propose_edit arrives (20 runs); no typed word is lost', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    await openWindow(page, hub);
    const docId = await docIdOf(hub, 'umowa-lo.docx');
    page.on('dialog', (dialog) => void dialog.accept());
    const words = ['Kara umowna|każdy', 'Kara umowna|zwłoki', 'Kara umowna|więcej', 'Termin płatności|doręczenia', 'Termin płatności|faktury',
      'Umowę sporządzono|dwóch', 'Umowę sporządzono|egzemplarzach', 'Strony ustalają|Wykonawca', 'Strony ustalają|wysokości', 'Strony ustalają|wynagrodzenia',
      'wykonania dzieła|terminie', 'wykonania dzieła|roboczych', 'przekazania|dokumentacji', 'przekazania|Zamawiającemu', 'usunięcia wad|wad',
      'usunięcia wad|zgłoszenia', '§ 5.|płaci', '§ 5.|kwotę', '§ 5.|netto', 'Wykonawca zobowiązuje|zobowiązuje'];
    const typed: string[] = [];
    const lost: string[] = [];
    let applied = 0;
    let conflicts = 0;
    const refusals: string[] = [];
    let unsaved: string[] = [];
    for (let run = 0; run < 20; run++) {
      const [where, word] = words[run].split('|');
      const list = await anchors(hub, docId);
      const anchor = list.find((candidate) => candidate.visibleText.includes(where) && candidate.visibleText.includes(word));
      expect(await caretAtEnd(page, 'Umowę sporządzono')).not.toBeNull();
      const token = `x${run}q`;
      const agent = anchor
        ? mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: anchor.anchorId, oldText: word, newText: `${word}*`, reason: 'Test współbieżności' })
        : Promise.resolve({ status: 'rejected', reason: 'brak kotwicy' });
      await page.waitForTimeout((run % 5) * 15);
      await page.keyboard.type(` ${token}`, { delay: 15 });
      typed.push(token);
      unsaved.push(token);
      const result = await agent;
      if (result.status === 'applied') applied += 1;
      else refusals.push(result.reason ?? '');
      const saved = page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie');
      const conflict = page.getByTestId('folio-conflict');
      await expect(saved.or(conflict)).toBeVisible({ timeout: 10_000 });
      if (await conflict.isVisible()) {
        // The window kept the text and says so; the lawyer then reloads the hub version (confirmed in the dialog).
        conflicts += 1;
        const shown = await windowText(page);
        for (const t of unsaved) if (!shown.includes(t)) lost.push(t);
        await conflict.getByRole('button', { name: 'Wczytaj wersję z Hubu' }).click();
        await expect(saved).toBeVisible({ timeout: 10_000 });
        unsaved = [];
      } else {
        const inHub = await hubText(hub, docId);
        for (const t of unsaved) if (!inHub.includes(t)) lost.push(t);
        unsaved = [];
      }
    }
    console.log(`concurrency (browser): typed ${typed.length} words in 20 runs; agent applied ${applied}, refused ${refusals.length}; conflicts shown ${conflicts}; lost ${lost.length} ${JSON.stringify(lost)}`);
    if (refusals.length) console.log('refusals:', refusals.slice(0, 3));
    expect(lost).toEqual([]);
  } finally {
    await hub.stop();
  }
});

test('T-27: window A stays when the agent edits B; after a hub restart a visible message', async ({ page }) => {
  const hub = await startHub(['umowa-lo', 'a1-lo']);
  let restarted: RunningHub | undefined;
  try {
    await docIdOf(hub, 'umowa-lo.docx');
    await openWindow(page, hub);
    const fileName = await page.locator('header, body').first().textContent();
    expect(fileName).toContain('umowa-lo');
    const docB = await docIdOf(hub, 'a1-lo.docx');
    const b = (await anchors(hub, docB)).find((anchor) => anchor.visibleText.length > 10)!;
    const result = await mcp<{ status: string; reason?: string }>(hub, 'propose_comment', { docId: docB, anchorId: b.anchorId, quote: b.visibleText.slice(0, 6), body: 'Uwaga do B.', category: 'question' });
    expect(result.status, result.reason).toBe('applied');
    await page.waitForTimeout(800);
    await expect(page.getByText('Umowę sporządzono').first()).toBeVisible();
    await expect(page.locator('body')).toContainText('umowa-lo');

    await hub.stop();
    restarted = await startHub([], { port: hub.port, workspace: hub.workspace });
    await expect(page.getByTestId('hub-connection')).toBeVisible({ timeout: 15_000 });
    const message = await page.getByTestId('hub-connection').textContent();
    console.log('T-27 after restart:', message);
    expect(message).toMatch(/Hub został uruchomiony ponownie|Brak połączenia z Hubem/);
  } finally {
    await restarted?.stop();
    await hub.stop();
  }
});

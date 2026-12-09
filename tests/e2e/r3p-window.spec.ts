/**
 * R3p B1 (Sol's re-check of R3o) in the browser, synthetic fixtures only:
 * - closing or reloading the tab while typed text is held (not in the editor, not in the hub) asks first, and the held
 *   text is shown again after the reload (kept per document for the tab);
 * - held text shown for copying survives a document switch: it is shown again when the lawyer comes back.
 */
import { test, expect, type Page, type Route } from '@playwright/test';
import { api, mcp, startHub, type RunningHub } from './hub';

async function select(page: Page, text: string): Promise<void> {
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
  await page.waitForTimeout(50);
}

const inspect = (hub: RunningHub, docId: string) => mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId });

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
    await route.continue().catch(() => undefined);
  });
  return { held, release };
}

async function openUmowa(page: Page, hub: RunningHub): Promise<string> {
  await page.goto(hub.launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' })).docId;
  const shown = page.getByText('Umowę sporządzono').first();
  await shown.waitFor({ timeout: 5_000 }).catch(() => undefined);
  if (!(await shown.isVisible())) await pick(page, 'umowa-lo.docx'); // the window shows the workspace's first file
  await expect(shown).toBeVisible({ timeout: 30_000 });
  return docId;
}

/** The assistant edits "Termin płatności" and the window's load of it is held until `release()`. */
async function heldAssistantLoad(page: Page, hub: RunningHub, docId: string) {
  const other = (await inspect(hub, docId)).anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
  const hold = await holdNext(page, '**/working-copy');
  const agent = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: other.anchorId, oldText: '14 dni', newText: '21 dni', reason: 'R3p' });
  expect(agent.status, agent.reason).toBe('applied');
  await hold.held;
  return hold;
}

async function pick(page: Page, fileName: string) {
  await page.getByTitle('Zmień lub wgraj plik .docx').click();
  await page.getByRole('button', { name: new RegExp(fileName.replace('.', '\\.')) }).click();
}

test('R3p B1: reloading the tab with held text asks first, and the held text is shown again after the reload', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const docId = await openUmowa(page, hub);
    await select(page, 'Umowę sporządzono');
    const hold = await heldAssistantLoad(page, hub, docId);
    await page.keyboard.type(' trzymane9q', { delay: 10 });
    const dialogs: string[] = [];
    page.on('dialog', (dialog) => {
      dialogs.push(dialog.type());
      void dialog.accept();
    });
    await page.reload();
    hold.release();
    expect(dialogs, 'the tab asked before it was reloaded').toContain('beforeunload');
    await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
    const unplaced = page.getByTestId('folio-unplaced-input');
    await expect(unplaced).toBeVisible({ timeout: 15_000 });
    await expect(unplaced).toContainText('trzymane9q');
  } finally {
    await hub.stop();
  }
});

test('R3p B1: held text shown for copying survives a document switch and is shown when the lawyer comes back', async ({ page }) => {
  const hub = await startHub(['umowa-lo', 'a1-lo']);
  try {
    const docId = await openUmowa(page, hub);
    const a = (await inspect(hub, docId)).anchors.find((x) => x.visibleText.includes('Umowę sporządzono'))!;
    await select(page, 'Umowę sporządzono');
    const hold = await heldAssistantLoad(page, hub, docId);
    await page.keyboard.type(' 30q', { delay: 10 });
    await select(page, 'Kara umowna');
    const changeA = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: a.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'R3p' });
    expect(changeA.status, changeA.reason).toBe('applied');
    hold.release();
    const unplaced = page.getByTestId('folio-unplaced-input');
    await expect(unplaced).toContainText('30q', { timeout: 15_000 });
    await pick(page, 'a1-lo.docx');
    await expect(page.getByText('Umowę sporządzono')).toHaveCount(0, { timeout: 30_000 });
    await expect(unplaced).toHaveCount(0);
    await pick(page, 'umowa-lo.docx');
    await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
    await expect(unplaced).toContainText('30q', { timeout: 15_000 });
    // Dismissed: gone for good.
    await unplaced.getByRole('button', { name: 'Rozumiem' }).click();
    await expect(unplaced).toHaveCount(0);
  } finally {
    await hub.stop();
  }
});

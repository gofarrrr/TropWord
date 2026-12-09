/**
 * R4k (Sol, Chromium): in one export dialog the lawyer picks "Keep" for hidden text, generates the redline, then switches to
 * "Remove". The download link of the first file must go away (any change of a choice clears the result) and, once the new
 * file is generated, the first link answers 410 instead of the old bytes. After generating again the file has no hidden text.
 * Synthetic fixture only: umowa-lo with one hidden run injected into the first paragraph.
 */
import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { TOKEN, startHub, type RunningHub } from './hub';

const SECRET = 'TAJNE-R4K-UKRYTE';
const root = path.resolve(import.meta.dirname, '..', '..');

async function workspaceWithHiddenText(): Promise<string> {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-r4k-e2e-'));
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(root, 'tests', 'fixtures', 'edytor', 'umowa-lo.docx')));
  const document = await zip.file('word/document.xml')!.async('string');
  const next = document.replace('</w:p>', `<w:r><w:rPr><w:vanish/></w:rPr><w:t>${SECRET}</w:t></w:r></w:p>`);
  expect(next).not.toBe(document);
  zip.file('word/document.xml', next);
  fs.writeFileSync(path.join(workspace, 'umowa-lo.docx'), await zip.generateAsync({ type: 'nodebuffer' }));
  return workspace;
}

const containsSecret = async (bytes: Buffer | ArrayBuffer): Promise<boolean> => {
  const zip = await JSZip.loadAsync(bytes);
  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir || !/\.xml$/.test(name)) continue;
    if ((await zip.file(name)!.async('string')).includes(SECRET)) return true;
  }
  return false;
};

test('R4k Keep then Remove in one dialog: the old link disappears, answers 410 and the new file has no hidden text', async ({ page }) => {
  const workspace = await workspaceWithHiddenText();
  const hub: RunningHub = await startHub([], { workspace });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
    await page.getByRole('button', { name: /Eksportuj dla klienta/ }).click();
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();
    await dialog.getByLabel(/Imię i nazwisko prawnika/).fill('r.pr. Jan Kowalski');
    await dialog.locator('input[name="export-mode"][value="redline"]').check();
    await dialog.locator('#hidden-text-keep').check();
    await dialog.getByRole('button', { name: /Generuj \.klient\.docx/ }).click();

    const link = dialog.getByRole('link', { name: /Pobierz/ });
    await expect(link).toBeVisible({ timeout: 30_000 });
    const oldHref = (await link.getAttribute('href'))!;
    const kept = await page.request.get(hub.origin + oldHref, { headers: { 'X-LexDocx-Token': TOKEN } });
    expect(kept.status()).toBe(200);
    expect(await containsSecret(await kept.body())).toBe(true);

    await dialog.locator('#hidden-text-remove').check();
    await expect(dialog.getByRole('link', { name: /Pobierz/ })).toHaveCount(0);

    await dialog.getByRole('button', { name: /Generuj \.klient\.docx/ }).click();
    const fresh = dialog.getByRole('link', { name: /Pobierz/ });
    await expect(fresh).toBeVisible({ timeout: 30_000 });
    const newHref = (await fresh.getAttribute('href'))!;
    expect(newHref).not.toBe(oldHref);
    const removed = await page.request.get(hub.origin + newHref, { headers: { 'X-LexDocx-Token': TOKEN } });
    expect(removed.status()).toBe(200);
    expect(await containsSecret(await removed.body())).toBe(false);
    // The first link names the first export: the newer export has replaced it, so it never serves the old bytes again.
    const stale = await page.request.get(hub.origin + oldHref, { headers: { 'X-LexDocx-Token': TOKEN } });
    expect(stale.status()).toBe(410);
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});

/**
 * R6 (Chromium): Read-only `.redline.docx` preview in the LexDocx window.
 *
 * Verifies:
 * 1. Running "Porównaj wersje" produces `<right>.redline.docx` and shows "Otwórz podgląd w oknie".
 * 2. Clicking "Otwórz podgląd w oknie" opens the read-only Folio viewer (`mode="viewing"`):
 *    - top read-only banner is visible with "Wróć do dokumentu roboczego" and "Pobierz",
 *    - right panel lists the detected differences with click-to-jump and J/K navigation,
 *    - NO Accept / Reject buttons are rendered anywhere,
 *    - TopBar save/export/mode controls are disabled,
 *    - ZERO `.redline.asystent.*` files are created on disk.
 * 3. Clicking "Wróć do dokumentu roboczego" restores the editable working document.
 * 4. Reopening the same `.redline.docx` from the Document Picker ("Porównania (.redline.docx) — podgląd tylko do odczytu")
 *    opens the read-only preview cleanly again.
 */
import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { startHub, type RunningHub } from './hub';

const root = path.resolve(import.meta.dirname, '..', '..');

async function withAppendedParagraph(baseBytes: Buffer, text: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(baseBytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  const insertAt = xml.lastIndexOf('<w:sectPr');
  if (insertAt === -1) throw new Error('missing w:sectPr');
  zip.file(
    'word/document.xml',
    `${xml.slice(0, insertAt)}<w:p><w:r><w:t>${text}</w:t></w:r></w:p>${xml.slice(insertAt)}`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

test('R6 read-only .redline.docx preview works from Compare modal and Document Picker without creating working copies', async ({ page }) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-redline-preview-e2e-'));
  const v1Bytes = fs.readFileSync(path.join(root, 'tests', 'fixtures', 'edytor', 'umowa-lo.docx'));
  const v2Bytes = await withAppendedParagraph(v1Bytes, 'Klauzula dopisana w wersji B do podglądu redline.');
  fs.writeFileSync(path.join(workspace, 'umowa-v1.docx'), v1Bytes);
  fs.writeFileSync(path.join(workspace, 'umowa-v2.docx'), v2Bytes);

  const hub: RunningHub = await startHub([], { workspace });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
    await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });

    // 1. Open Compare modal and compare umowa-v1.docx -> umowa-v2.docx.
    await page.getByRole('button', { name: /Porównaj wersje/i }).click();
    await page.locator('#compare-left-select').selectOption('umowa-v1.docx');
    await page.locator('#compare-right-select').selectOption('umowa-v2.docx');
    await page.locator('form button[type="submit"]').click();

    const openPreviewBtn = page.getByTestId('open-redline-preview-btn');
    await expect(openPreviewBtn).toBeVisible({ timeout: 30_000 });

    // 2. Click "Otwórz podgląd w oknie" -> read-only banner, Folio viewing mode, differences list.
    await openPreviewBtn.click();
    await expect(page.getByTestId('redline-preview-banner')).toBeVisible({ timeout: 15_000 });
    await expect(page.getByTestId('redline-preview-banner')).toContainText('umowa-v2.redline.docx');
    await expect(page.getByTestId('redline-preview-view')).toBeVisible({ timeout: 30_000 });
    await expect(page.getByTestId('redline-preview-panel')).toBeVisible();

    const cards = page.getByTestId('redline-change-card');
    await expect(cards.first()).toBeVisible({ timeout: 15_000 });
    await expect(page.getByTestId('redline-preview-panel')).toContainText('Klauzula dopisana w wersji B');

    // Strictly read-only: no Accept / Reject buttons in the right panel; TopBar edit/save/export controls disabled.
    await expect(page.getByTestId('redline-preview-panel').getByRole('button', { name: /Przyjmij|Odrzuć/i })).toHaveCount(0);
    await expect(page.getByRole('button', { name: 'Eksportuj dla klienta' })).toBeDisabled();
    await expect(page.getByTestId('work-mode-pill')).toBeDisabled();
    await expect(page.getByTestId('toggle-formatting-btn')).toBeDisabled();
    await expect(page.getByTestId('toggle-outline-btn')).toBeDisabled();
    await page.getByTestId('topbar-more-btn').click();
    await expect(page.getByTestId('menu-save-working-copy')).toBeDisabled();
    await page.keyboard.press('Escape');

    // Click card + press J to step cleanly without error.
    await cards.first().click();
    await page.keyboard.press('j');

    // Disk invariant: zero .redline.asystent.* files created.
    const entries = fs.readdirSync(workspace);
    expect(entries.filter((name) => name.includes('.redline.asystent.'))).toEqual([]);

    // 3. Return to working document.
    await page.getByTestId('exit-redline-preview-btn').click();
    await expect(page.getByTestId('redline-preview-banner')).toHaveCount(0);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
    await expect(page.getByRole('button', { name: 'Eksportuj dla klienta' })).toBeEnabled();
    await expect(page.getByTestId('work-mode-pill')).toBeEnabled();
    await page.getByTestId('topbar-more-btn').click();
    await expect(page.getByTestId('menu-save-working-copy')).toBeEnabled();
    await page.keyboard.press('Escape');

    // 4. Open the same .redline.docx from the Document Picker read-only section.
    await page.getByRole('button', { name: /umowa-v[12]\.docx/i }).first().click();
    await expect(page.getByTestId('doc-picker-redline-section')).toBeVisible({ timeout: 10_000 });
    await page.getByTestId('doc-picker-redline-item').first().click();
    await expect(page.getByTestId('redline-preview-banner')).toBeVisible({ timeout: 15_000 });
    await expect(page.getByTestId('redline-preview-view')).toBeVisible({ timeout: 30_000 });
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});

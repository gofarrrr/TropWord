/**
 * R-WC1 (Chromium): External change to X.docx while open in the window triggers the Polish
 * external-change banner with „Przeładuj z dysku”; clicking it reloads from disk via POST /api/reload
 * without restarting the hub and renders the updated disk content in the window.
 */
import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { startHub, type RunningHub } from './hub';

const root = path.resolve(import.meta.dirname, '..', '..');

async function withAppendedParagraph(baseBytes: Buffer, paragraphText: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(baseBytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  const insertAt = xml.lastIndexOf('<w:sectPr');
  zip.file(
    'word/document.xml',
    `${xml.slice(0, insertAt)}<w:p><w:r><w:t>${paragraphText}</w:t></w:r></w:p>${xml.slice(insertAt)}`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

test('R-WC1 window shows Polish external-change banner with „Przeładuj z dysku” and reloads disk content without hub restart', async ({ page }) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-rwc1-e2e-'));
  const origBytes = fs.readFileSync(path.join(root, 'tests', 'fixtures', 'edytor', 'umowa-lo.docx'));
  const docPath = path.join(workspace, 'umowa-lo.docx');
  fs.writeFileSync(docPath, origBytes);

  const hub: RunningHub = await startHub([], { workspace });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });

    // Modify umowa-lo.docx externally on disk while the hub is running.
    const addedClause = 'Klauzula dopisana poza LexDocx w tescie E2E.';
    fs.writeFileSync(docPath, await withAppendedParagraph(origBytes, addedClause));

    // Triggering save in the window detects the external change and shows the banner.
    await page.getByTestId('topbar-more-btn').click();
    await page.getByTestId('menu-save-working-copy').click();

    const banner = page.getByTestId('external-change-banner');
    await expect(banner).toBeVisible({ timeout: 15_000 });
    await expect(banner).toContainText('umowa-lo.docx');
    await expect(banner).toContainText('sha256');

    // Click „Przeładuj z dysku” — reloads without restarting the hub.
    const reloadBtn = banner.getByRole('button', { name: 'Przeładuj z dysku' });
    await expect(reloadBtn).toBeVisible();
    await reloadBtn.click();

    await expect(banner).toBeHidden({ timeout: 15_000 });
    await expect(page.getByTestId('folio-view')).toContainText(addedClause, { timeout: 30_000 });

    // Saves work again after reload.
    await page.getByTestId('topbar-more-btn').click();
    await page.getByTestId('menu-save-working-copy').click();
    await expect(page.getByText(/Zapisano kopię roboczą: umowa-lo\.asystent\.docx/)).toBeVisible({ timeout: 15_000 });
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});

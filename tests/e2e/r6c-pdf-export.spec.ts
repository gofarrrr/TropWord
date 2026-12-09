/**
 * R6c (Chromium): Lawyer opens Export modal on a clean document, switches to clean export,
 * clicks „Zapisz PDF”, receives the download link for X.final.pdf, and downloads valid PDF bytes.
 */
import { test, expect } from '@playwright/test';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { startHub, type RunningHub } from './hub';
import { buildTc11SyntheticDocx } from '../helpers/tc11-fixture';

const root = path.resolve(import.meta.dirname, '..', '..');
const sha256 = (buf: Buffer | Uint8Array) => crypto.createHash('sha256').update(buf).digest('hex');

test('R6c PDF export window flow: open Export -> clean mode -> Zapisz PDF -> download link serves valid PDF', async ({ page }) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-r6c-e2e-'));
  const origBytes = fs.readFileSync(path.join(root, 'tests', 'fixtures', 'edytor', 'umowa-lo.docx'));
  const origHash = sha256(origBytes);
  fs.writeFileSync(path.join(workspace, 'umowa-lo.docx'), origBytes);

  const hub: RunningHub = await startHub([], { workspace });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });

    // Open Export modal
    await page.getByRole('button', { name: /Eksportuj/ }).click();
    const dialog = page.getByRole('dialog', { name: /Eksportuj dla klienta/ });
    await expect(dialog).toBeVisible();

    // Switch to clean mode
    await dialog.locator('input[name="export-mode"][value="clean"]').check();

    // Click „Zapisz PDF”
    const pdfBtn = dialog.getByRole('button', { name: /Zapisz PDF/ });
    await expect(pdfBtn).toBeEnabled({ timeout: 15_000 });
    await pdfBtn.click();

    // Expect success notice and download link
    const link = dialog.getByRole('link', { name: /Pobierz umowa-lo\.final\.pdf/ });
    await expect(link).toBeVisible({ timeout: 30_000 });
    await expect(dialog).toContainText('Zapisano: umowa-lo.final.pdf');
    await expect(dialog).toContainText('Liczba stron: 1');

    // Download via browser session cookie
    const href = (await link.getAttribute('href'))!;
    expect(href).toMatch(/^\/api\/documents\/.+\/export\/pdf\/download\?export=/);
    const dlResponse = await page.request.get(hub.origin + href);
    expect(dlResponse.status()).toBe(200);
    expect(dlResponse.headers()['content-type']).toMatch(/^application\/pdf\b/);
    const downloadedBytes = await dlResponse.body();
    expect(downloadedBytes.subarray(0, 5).toString('ascii')).toBe('%PDF-');

    // File saved next to original; original stays byte-identical
    const diskPdf = fs.readFileSync(path.join(workspace, 'umowa-lo.final.pdf'));
    expect(sha256(downloadedBytes)).toBe(sha256(diskPdf));
    expect(sha256(fs.readFileSync(path.join(workspace, 'umowa-lo.docx')))).toBe(origHash);
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});

test('R-PDF-F PDF font warning window flow: clean mode shows missing font notice -> Zapisz PDF -> Zapisz mimo to -> downloads valid PDF', async ({ page }) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-r-pdf-f-e2e-'));
  const tc11Bytes = await buildTc11SyntheticDocx({ includeNestedIfPage: true });
  const origHash = sha256(tc11Bytes);
  fs.writeFileSync(path.join(workspace, 'umowa-tc11.docx'), tc11Bytes);

  const hub: RunningHub = await startHub([], { workspace });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });

    // Open Export modal and switch to clean mode
    await page.getByRole('button', { name: /Eksportuj/ }).click();
    const dialog = page.getByRole('dialog', { name: /Eksportuj dla klienta/ });
    await expect(dialog).toBeVisible();
    await dialog.locator('input[name="export-mode"][value="clean"]').check();

    // Proactive font warning appears before clicking Zapisz PDF
    await expect(dialog).toContainText('KancelariaCustomSans', { timeout: 15_000 });
    await expect(dialog).toContainText('Carlito');
    await expect(dialog).toContainText('podział stron');

    // Click „Zapisz PDF” -> confirmable font warning with „Zapisz mimo to”
    const pdfBtn = dialog.getByRole('button', { name: /Zapisz PDF/ });
    await expect(pdfBtn).toBeEnabled({ timeout: 15_000 });
    await pdfBtn.click();

    const confirmBtn = dialog.getByRole('button', { name: /Zapisz mimo to/ });
    await expect(confirmBtn).toBeVisible({ timeout: 30_000 });
    await expect(dialog).toContainText('KancelariaCustomSans');
    expect(fs.existsSync(path.join(workspace, 'umowa-tc11.final.pdf'))).toBe(false);

    // Click „Zapisz mimo to” -> PDF saved and downloadable
    await confirmBtn.click();
    const link = dialog.getByRole('link', { name: /Pobierz umowa-tc11\.final\.pdf/ });
    await expect(link).toBeVisible({ timeout: 30_000 });
    await expect(dialog).toContainText('Liczba stron: 1');

    const href = (await link.getAttribute('href'))!;
    const dlResponse = await page.request.get(hub.origin + href);
    expect(dlResponse.status()).toBe(200);
    const downloadedBytes = await dlResponse.body();
    expect(downloadedBytes.subarray(0, 5).toString('ascii')).toBe('%PDF-');
    expect(sha256(fs.readFileSync(path.join(workspace, 'umowa-tc11.docx')))).toBe(origHash);
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});

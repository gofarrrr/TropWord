/**
 * R6b (Chromium): Lawyer opens "Porównaj wersje", picks two workspace originals with open changes by Jan Kowalski,
 * receives the exact open_changes_refused core sentence, selects "przyjmij je" for both sides, re-runs compare,
 * gets the report sentences and downloads X.redline.docx. Originals stay byte-identical and X.redline.docx never
 * appears in the document picker list.
 */
import { test, expect } from '@playwright/test';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { startHub, type RunningHub } from './hub';

const root = path.resolve(import.meta.dirname, '..', '..');
const sha256 = (buf: Buffer | Uint8Array) => crypto.createHash('sha256').update(buf).digest('hex');

async function workspaceWithTwoVersions(): Promise<{ workspace: string; v1Hash: string; v2Hash: string }> {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-r6b-e2e-'));
  const v1Bytes = fs.readFileSync(path.join(root, 'tests', 'fixtures', 'edytor', 'recenzja-lo.docx'));
  const zip = await JSZip.loadAsync(v1Bytes);
  const docXml = await zip.file('word/document.xml')!.async('string');
  const nextXml = docXml.replace('dwóch', 'trzech');
  expect(nextXml).not.toBe(docXml);
  zip.file('word/document.xml', nextXml);
  const v2Bytes = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });

  fs.writeFileSync(path.join(workspace, 'recenzja-v1.docx'), v1Bytes);
  fs.writeFileSync(path.join(workspace, 'recenzja-v2.docx'), v2Bytes);
  return { workspace, v1Hash: sha256(v1Bytes), v2Hash: sha256(v2Bytes) };
}

test('R6b compare versions window flow: pick two files -> refusal -> choose „przyjmij je” -> success -> download link works', async ({ page }) => {
  const { workspace, v1Hash, v2Hash } = await workspaceWithTwoVersions();
  const hub: RunningHub = await startHub([], { workspace });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });

    await page.getByRole('button', { name: /Porównaj wersje/ }).click();
    const dialog = page.getByRole('dialog', { name: /Porównaj wersje/ });
    await expect(dialog).toBeVisible();

    await dialog.getByLabel(/Wersja A/).selectOption('recenzja-v1.docx');
    await dialog.getByLabel(/Wersja B/).selectOption('recenzja-v2.docx');
    await dialog.getByRole('button', { name: /^Porównaj wersje$/ }).click();

    // Expect exact core open_changes_refused sentence.
    await expect(dialog.getByRole('alert')).toContainText(
      'Wersja A ma 3 otwarte zmiany (Jan Kowalski). Wersja B ma 3 otwarte zmiany (Jan Kowalski). Wybierz: przyjąć je, odrzucić je albo zachować.',
      { timeout: 15_000 },
    );

    // Choose "przyjmij je" for both sides.
    await dialog.locator('input[name="compare-policy-left"][value="accept"]').check();
    await dialog.locator('input[name="compare-policy-right"][value="accept"]').check();
    await dialog.getByRole('button', { name: /Porównaj ponownie/ }).click();

    // Expect success report sentences and download link.
    const link = dialog.getByRole('link', { name: /Pobierz recenzja-v2\.redline\.docx/ });
    await expect(link).toBeVisible({ timeout: 30_000 });
    await expect(dialog).toContainText('Wersja A: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.');
    await expect(dialog).toContainText('Wersja B: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.');
    await expect(dialog).toContainText(/Wygenerowano 2 zmiany autora:/);

    // Download via the browser's session cookie (just like clicking the link).
    const href = (await link.getAttribute('href'))!;
    expect(href).toMatch(/^\/api\/compare\/.+\/download$/);
    const dlResponse = await page.request.get(hub.origin + href);
    expect(dlResponse.status()).toBe(200);
    const downloadedBytes = await dlResponse.body();
    expect(downloadedBytes.byteLength).toBeGreaterThan(0);

    // Verify valid .docx ZIP and no "Asystent" in XML.
    const zip = await JSZip.loadAsync(downloadedBytes);
    expect(zip.file('word/document.xml')).not.toBeNull();
    for (const [name, entry] of Object.entries(zip.files)) {
      if (entry.dir || !/\.(xml|rels)$/i.test(name)) continue;
      expect(await entry.async('string')).not.toMatch(/asystent|assistant/i);
    }

    // Verify originals stayed byte-identical.
    expect(sha256(fs.readFileSync(path.join(workspace, 'recenzja-v1.docx')))).toBe(v1Hash);
    expect(sha256(fs.readFileSync(path.join(workspace, 'recenzja-v2.docx')))).toBe(v2Hash);

    // Close modal and verify recenzja-v2.redline.docx does NOT appear in the editable original files list
    // (it appears strictly in the separate read-only preview section).
    await dialog.getByRole('button', { name: 'Zamknij', exact: true }).click();
    await page.getByTitle('Zmień lub wgraj plik .docx').click();
    const picker = page.getByRole('dialog', { name: /Dokumenty w katalogu roboczym/ });
    await expect(picker).toBeVisible();
    const originalList = picker.getByTestId('doc-picker-original-list');
    await expect(originalList).toContainText('recenzja-v1.docx');
    await expect(originalList).toContainText('recenzja-v2.docx');
    await expect(originalList).not.toContainText('recenzja-v2.redline.docx');
    await expect(picker.getByTestId('doc-picker-redline-section')).toContainText('recenzja-v2.redline.docx');
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});

test('R6b-B asymmetric A/B choices (A: przyjmij je, B: odrzuć je) + closing modal while comparing announces background completion', async ({ page }) => {
  const { workspace } = await workspaceWithTwoVersions();
  const hub: RunningHub = await startHub([], { workspace });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });

    await page.getByRole('button', { name: /Porównaj wersje/ }).click();
    const dialog = page.getByRole('dialog', { name: /Porównaj wersje/ });
    await expect(dialog).toBeVisible();

    await dialog.getByLabel(/Wersja A/).selectOption('recenzja-v1.docx');
    await dialog.getByLabel(/Wersja B/).selectOption('recenzja-v2.docx');
    await dialog.getByRole('button', { name: /^Porównaj wersje$/ }).click();

    await expect(dialog.getByRole('alert')).toContainText(
      'Wersja A ma 3 otwarte zmiany (Jan Kowalski). Wersja B ma 3 otwarte zmiany (Jan Kowalski). Wybierz: przyjąć je, odrzucić je albo zachować.',
      { timeout: 15_000 },
    );

    // Pick DIFFERENT policies per side: Wersja A -> accept ("przyjmij je"), Wersja B -> reject ("odrzuć je").
    await dialog.locator('input[name="compare-policy-left"][value="accept"]').check();
    await dialog.locator('input[name="compare-policy-right"][value="reject"]').check();

    // Start compare and immediately close the modal so completion happens in the background.
    await dialog.getByRole('button', { name: /Porównaj ponownie/ }).click();
    await dialog.getByRole('button', { name: 'Zamknij', exact: true }).click();
    await expect(dialog).toHaveCount(0);

    // Background completion notice banner appears while the editor stays usable.
    await expect(page.getByRole('status')).toContainText('Porównanie zakończone: zapisano recenzja-v2.redline.docx.', {
      timeout: 30_000,
    });

    // Reopen modal and verify asymmetric report sentences and downloaded redline content.
    await page.getByRole('button', { name: /Porównaj wersje/ }).click();
    await expect(dialog).toBeVisible();
    await expect(dialog).toContainText('Wersja A: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.');
    await expect(dialog).toContainText('Wersja B: odrzucono do porównania: 3 zmiany autora: Jan Kowalski.');

    const link = dialog.getByRole('link', { name: /Pobierz recenzja-v2\.redline\.docx/ });
    await expect(link).toBeVisible();
    const href = (await link.getAttribute('href'))!;
    const dlResponse = await page.request.get(hub.origin + href);
    expect(dlResponse.status()).toBe(200);
    const zip = await JSZip.loadAsync(await dlResponse.body());
    const docXml = await zip.file('word/document.xml')!.async('string');
    // A (accepted) had "30" and "łącznie", B (rejected) had "14" -> redline deletes "30" and inserts "14".
    expect(docXml).toMatch(/<w:del\b[^>]*>[\s\S]*?<w:delText[^>]*>[^<]*30[^<]*<\/w:delText>/);
    expect(docXml).toMatch(/<w:ins\b[^>]*>[\s\S]*?<w:t[^>]*>[^<]*14[^<]*<\/w:t>/);
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});

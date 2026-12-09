/**
 * R-WC5 (Chromium): Opening a document with tracked changes and comments authored by
 * "WordCraft User" (and docProps Application=WordCraft, lastModifiedBy=WordCraft User)
 * surfaces the Polish author-alias warning in both the main window and the Export modal.
 * Before confirmation, clean export stays blocked with an alias explanation. After the
 * lawyer explicitly clicks "Traktuj „WordCraft User” jako własnego autora", clean export
 * (.final.docx) unblocks and .klient.docx rewrites "WordCraft User" to the lawyer's name
 * while scrubbing WordCraft from docProps.
 */
import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { startHub, type RunningHub } from './hub';

const root = path.resolve(import.meta.dirname, '..', '..');
const LAWYER = 'r.pr. Anna Nowak';

async function buildWordCraftDocx(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(
    fs.readFileSync(path.join(root, 'tests', 'fixtures', 'edytor', 'umowa-lo.docx')),
  );
  const docXml = await zip.file('word/document.xml')!.async('string');
  const sectIdx = docXml.lastIndexOf('<w:sectPr');
  const aliasPara =
    `<w:p>` +
    `<w:commentRangeStart w:id="50"/>` +
    `<w:r><w:t xml:space="preserve">Postanowienie dodatkowe: </w:t></w:r>` +
    `<w:ins w:id="901" w:author="WordCraft User" w:date="2026-12-08T10:15:30Z">` +
    `<w:r><w:t>termin 21 dni z WordCraft</w:t></w:r>` +
    `</w:ins>` +
    `<w:commentRangeEnd w:id="50"/>` +
    `<w:r><w:commentReference w:id="50"/></w:r>` +
    `</w:p>`;
  zip.file('word/document.xml', `${docXml.slice(0, sectIdx)}${aliasPara}${docXml.slice(sectIdx)}`);

  zip.file(
    'word/comments.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:comment w:id="50" w:author="WordCraft User" w:date="2026-12-08T10:16:00Z" w:initials="WU">` +
      `<w:p><w:r><w:t>Uwaga dopisana w WordCraft.</w:t></w:r></w:p>` +
      `</w:comment>` +
      `</w:comments>`,
  );
  zip.file(
    'word/people.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">` +
      `<w15:person w15:author="WordCraft User"><w15:presenceInfo w15:providerId="None" w15:userId="WordCraft User"/></w15:person>` +
      `</w15:people>`,
  );

  const relsXml = await zip.file('word/_rels/document.xml.rels')!.async('string');
  zip.file(
    'word/_rels/document.xml.rels',
    relsXml.replace(
      '</Relationships>',
      `<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>` +
        `<Relationship Id="rId91" Type="http://schemas.openxmlformats.org/office/2011/relationships/people" Target="people.xml"/>` +
        `</Relationships>`,
    ),
  );

  const ctXml = await zip.file('[Content_Types].xml')!.async('string');
  zip.file(
    '[Content_Types].xml',
    ctXml.replace(
      '</Types>',
      `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>` +
        `<Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/>` +
        `</Types>`,
    ),
  );

  const coreXml = await zip.file('docProps/core.xml')!.async('string');
  zip.file(
    'docProps/core.xml',
    coreXml
      .replace(/<dc:creator>[^<]*<\/dc:creator>/, `<dc:creator>WordCraft User</dc:creator>`)
      .replace(/<cp:lastModifiedBy>[^<]*<\/cp:lastModifiedBy>/, `<cp:lastModifiedBy>WordCraft User</cp:lastModifiedBy>`),
  );

  const appXml = await zip.file('docProps/app.xml')!.async('string');
  zip.file(
    'docProps/app.xml',
    appXml.replace(/<Application>[^<]*<\/Application>/, `<Application>WordCraft</Application>`),
  );

  return zip.generateAsync({ type: 'nodebuffer' });
}

test('R-WC5 window surfaces WordCraft User alias warning, unblocks clean export on explicit confirmation, and scrubs .klient.docx/.final.docx', async ({ page }) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-rwc5-e2e-'));
  fs.writeFileSync(path.join(workspace, 'Umowa.docx'), await buildWordCraftDocx());

  const hub: RunningHub = await startHub([], { workspace, author: LAWYER });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });

    // 1. Top-of-window warning banner visible at open.
    const banner = page.getByTestId('author-alias-warning');
    await expect(banner).toBeVisible({ timeout: 15_000 });
    await expect(banner).toContainText('WordCraft User');
    await expect(banner).toContainText('r.pr. Anna Nowak');

    // 2. Open Export modal: alias warning visible; clean export blocked with alias explanation.
    await page.getByRole('button', { name: 'Eksportuj dla klienta' }).click();
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();
    await expect(dialog.getByTestId('export-author-alias-warning')).toBeVisible();
    await expect(dialog.getByTestId('export-author-alias-warning')).toContainText('WordCraft User');

    await dialog.getByLabel(/Wersja czysta/).check();
    const submitBtn = dialog.locator('button[type="submit"]');
    await expect(submitBtn).toBeDisabled();
    await expect(dialog).toContainText('WordCraft User');
    await expect(dialog).toContainText(/alias/i);

    // 3. Explicitly confirm "WordCraft User" as own author inside Export modal.
    await dialog.getByTestId('export-confirm-author-alias-btn').click();
    await expect(dialog.getByTestId('export-author-alias-warning')).toBeHidden({ timeout: 10_000 });
    await expect(banner).toBeHidden();
    await expect(dialog.getByTestId('export-confirmed-author-aliases')).toContainText('WordCraft User');
    await expect(submitBtn).toBeEnabled({ timeout: 10_000 });

    // 4. Generate .final.docx -> succeeds and contains accepted text with zero WordCraft traces.
    await submitBtn.click();
    await expect(dialog.getByRole('link', { name: /Pobierz/ })).toBeVisible({ timeout: 15_000 });
    const finalZip = await JSZip.loadAsync(fs.readFileSync(path.join(workspace, 'Umowa.final.docx')));
    expect(await finalZip.file('word/document.xml')!.async('string')).toContain('termin 21 dni z WordCraft');
    expect(await finalZip.file('docProps/app.xml')!.async('string')).not.toMatch(/WordCraft/i);
    expect(await finalZip.file('docProps/core.xml')!.async('string')).not.toMatch(/WordCraft User/i);

    // 5. Switch to .klient.docx -> generate -> zero WordCraft / WordCraft User traces across package.
    await dialog.getByLabel(/Wersja ze śledzonymi zmianami/).check();
    await expect(submitBtn).toBeEnabled();
    await submitBtn.click();
    await expect(dialog.getByRole('link', { name: /Pobierz/ })).toBeVisible({ timeout: 15_000 });

    const klientZip = await JSZip.loadAsync(fs.readFileSync(path.join(workspace, 'Umowa.klient.docx')));
    for (const part of ['word/document.xml', 'word/comments.xml', 'word/people.xml', 'docProps/core.xml', 'docProps/app.xml']) {
      const xml = await klientZip.file(part)!.async('string');
      expect(xml, `${part} must not contain WordCraft User`).not.toMatch(/WordCraft User/i);
    }
    expect(await klientZip.file('docProps/app.xml')!.async('string')).not.toMatch(/WordCraft/i);
    expect(await klientZip.file('word/document.xml')!.async('string')).toContain(`w:author="${LAWYER}"`);
    expect(await klientZip.file('word/comments.xml')!.async('string')).toContain(`w:author="${LAWYER}"`);
    expect(await klientZip.file('word/people.xml')!.async('string')).toContain(`w15:author="${LAWYER}"`);
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});

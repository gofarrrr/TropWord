import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import type { ExportOptions } from '../core/types';

const EDYTOR_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const readUmowa = () => fs.readFileSync(path.join(EDYTOR_FIXTURES, 'umowa-lo.docx'));
const sha256 = (buf: Uint8Array | Buffer) => crypto.createHash('sha256').update(buf).digest('hex');

/** Builds a valid synthetic .docx by appending a new paragraph to a clean base .docx. */
async function withAppendedParagraph(baseBytes: Buffer | Uint8Array, paragraphText: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(baseBytes);
  const docPart = zip.file('word/document.xml');
  assert.ok(docPart, 'word/document.xml missing in synthetic fixture');
  const xml = await docPart.async('string');
  const escaped = paragraphText
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
  const marker = '<w:sectPr';
  const insertAt = xml.lastIndexOf(marker);
  assert.ok(insertAt !== -1, 'w:sectPr missing in synthetic fixture');
  const nextXml =
    xml.slice(0, insertAt) +
    `<w:p><w:r><w:t>${escaped}</w:t></w:r></w:p>` +
    xml.slice(insertAt);
  zip.file('word/document.xml', nextXml);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function setupWorkspace(t: TestContext, fileName = 'Umowa.docx', author = 'r.pr. Anna Nowak') {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-rwc1-hub-'));
  t.after(() => fs.rmSync(workspace, { recursive: true, force: true }));
  const baseBytes = readUmowa();
  const originalPath = path.join(workspace, fileName);
  fs.writeFileSync(originalPath, baseBytes);
  const hub = new LexDocxHubService(workspace, author);
  t.after(() => hub.close());
  return { workspace, originalPath, baseBytes, hub, author };
}

type ReloadableHub = LexDocxHubService & {
  reloadDocument?: (docId: string, options?: { confirm?: boolean }) => Promise<{
    docId: string;
    fileName: string;
    docRevision: number;
    snapshot: { anchors: Array<{ anchorId: string; visibleText: string }> };
  }>;
};

type OpenedWithExternalChange = Awaited<ReturnType<LexDocxHubService['openDocument']>> & {
  externalChange?: {
    fileName: string;
    role: 'oryginał' | 'kopia robocza';
    change: 'created' | 'removed' | 'changed';
    message: string;
  };
};

test('R-WC1-1 external change to X.docx refuses exportForClient (redline & clean), exportPdf and resetToOriginal without exporting stale memory', async (t: TestContext) => {
  const { workspace, originalPath, baseBytes, hub, author } = await setupWorkspace(t);
  const opened = await hub.openDocument('Umowa.docx', 'review');

  // External edit to X.docx (e.g. saved in another editor while open in LexDocx).
  const externalOriginalBytes = await withAppendedParagraph(baseBytes, 'Klauzula dopisana w edytorze zewnętrznym.');
  fs.writeFileSync(originalPath, externalOriginalBytes);

  // exportForClient (redline) must refuse naming Umowa.docx and what was checked, and write nothing.
  await assert.rejects(
    () => hub.exportForClient(opened.docId, 'redline', author),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.match(err.message, /Umowa\.docx/);
      assert.match(err.message, /oryginał/);
      assert.match(err.message, /sha256/i);
      return true;
    },
    'exportForClient(redline) must refuse when X.docx changed externally',
  );
  assert.equal(fs.existsSync(path.join(workspace, 'Umowa.klient.docx')), false, 'must not write stale Umowa.klient.docx');

  // exportForClient (clean) must refuse naming Umowa.docx and write nothing.
  await assert.rejects(
    () => hub.exportForClient(opened.docId, 'clean', author),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.match(err.message, /Umowa\.docx/);
      assert.match(err.message, /oryginał/);
      assert.match(err.message, /sha256/i);
      return true;
    },
    'exportForClient(clean) must refuse when X.docx changed externally',
  );
  assert.equal(fs.existsSync(path.join(workspace, 'Umowa.final.docx')), false, 'must not write stale Umowa.final.docx');

  // exportPdf must refuse naming Umowa.docx and write nothing.
  const pdf = await hub.exportPdf(opened.docId, author);
  assert.equal(pdf.ok, false, 'exportPdf must refuse when X.docx changed externally');
  if (!pdf.ok) {
    assert.equal(pdf.code, 'external_change');
    assert.match(pdf.reason, /Umowa\.docx/);
    assert.match(pdf.reason, /oryginał/);
    assert.match(pdf.reason, /sha256/i);
  }
  assert.equal(fs.existsSync(path.join(workspace, 'Umowa.final.pdf')), false, 'must not write stale Umowa.final.pdf');

  // resetToOriginal must refuse naming Umowa.docx.
  await assert.rejects(
    () => hub.resetToOriginal(opened.docId),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.match(err.message, /Umowa\.docx/);
      assert.match(err.message, /oryginał/);
      assert.match(err.message, /sha256/i);
      return true;
    },
    'resetToOriginal must refuse when X.docx changed externally',
  );
  assert.equal(sha256(fs.readFileSync(originalPath)), sha256(externalOriginalBytes));
});

test('R-WC1-2 external change to X.asystent.docx refuses exportForClient (both modes), exportPdf and resetToOriginal without unlinking X.asystent.docx', async (t: TestContext) => {
  const { workspace, hub, author } = await setupWorkspace(t);
  const opened = await hub.openDocument('Umowa.docx', 'review');
  const saved = await hub.saveWorkingCopy(opened.docId);
  const workingPath = saved.workingPath;

  // External edit to X.asystent.docx while open in LexDocx.
  const externalWorkingBytes = await withAppendedParagraph(
    fs.readFileSync(workingPath),
    'Poprawka zewnętrzna zapisana w kopii roboczej.',
  );
  fs.writeFileSync(workingPath, externalWorkingBytes);
  const externalWorkingSha = sha256(externalWorkingBytes);

  // exportForClient (redline) must refuse naming Umowa.asystent.docx.
  await assert.rejects(
    () => hub.exportForClient(opened.docId, 'redline', author),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.match(err.message, /Umowa\.asystent\.docx/);
      assert.match(err.message, /kopia robocza/);
      assert.match(err.message, /sha256/i);
      return true;
    },
    'exportForClient(redline) must refuse when X.asystent.docx changed externally',
  );
  assert.equal(fs.existsSync(path.join(workspace, 'Umowa.klient.docx')), false, 'must not write stale Umowa.klient.docx');

  // exportForClient (clean) must refuse naming Umowa.asystent.docx.
  await assert.rejects(
    () => hub.exportForClient(opened.docId, 'clean', author),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.match(err.message, /Umowa\.asystent\.docx/);
      assert.match(err.message, /kopia robocza/);
      assert.match(err.message, /sha256/i);
      return true;
    },
    'exportForClient(clean) must refuse when X.asystent.docx changed externally',
  );
  assert.equal(fs.existsSync(path.join(workspace, 'Umowa.final.docx')), false, 'must not write stale Umowa.final.docx');

  // exportPdf must refuse naming Umowa.asystent.docx.
  const pdf = await hub.exportPdf(opened.docId, author);
  assert.equal(pdf.ok, false, 'exportPdf must refuse when X.asystent.docx changed externally');
  if (!pdf.ok) {
    assert.equal(pdf.code, 'external_change');
    assert.match(pdf.reason, /Umowa\.asystent\.docx/);
    assert.match(pdf.reason, /kopia robocza/);
    assert.match(pdf.reason, /sha256/i);
  }
  assert.equal(fs.existsSync(path.join(workspace, 'Umowa.final.pdf')), false, 'must not write stale Umowa.final.pdf');

  // resetToOriginal must refuse naming Umowa.asystent.docx and MUST NOT unlink it.
  await assert.rejects(
    () => hub.resetToOriginal(opened.docId),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.match(err.message, /Umowa\.asystent\.docx/);
      assert.match(err.message, /kopia robocza/);
      assert.match(err.message, /sha256/i);
      return true;
    },
    'resetToOriginal must refuse when X.asystent.docx changed externally',
  );
  assert.equal(fs.existsSync(workingPath), true, 'resetToOriginal must not unlink changed X.asystent.docx');
  assert.equal(sha256(fs.readFileSync(workingPath)), externalWorkingSha, 'changed X.asystent.docx bytes must stay untouched');
});

test('R-WC1-3 openDocument after external change does not silently return stale cached session', async (t: TestContext) => {
  const { originalPath, baseBytes, hub } = await setupWorkspace(t);
  const opened = await hub.openDocument('Umowa.docx', 'review');

  const markerText = 'Zaktualizowana klauzula zapisana na dysku poza LexDocx.';
  fs.writeFileSync(originalPath, await withAppendedParagraph(baseBytes, markerText));

  const reopened = (await hub.openDocument('Umowa.docx', 'review')) as OpenedWithExternalChange;
  const hasNewDiskText = reopened.snapshot.anchors.some((a) => a.visibleText.includes(markerText));
  const reportedExternalChange =
    Boolean(reopened.externalChange) &&
    reopened.externalChange!.fileName === 'Umowa.docx' &&
    reopened.externalChange!.role === 'oryginał' &&
    /Umowa\.docx/.test(reopened.externalChange!.message) &&
    /sha256/i.test(reopened.externalChange!.message);

  assert.equal(
    hasNewDiskText || reportedExternalChange,
    true,
    'openDocument must either report the external change or reload the new disk content instead of silently returning stale cache',
  );

  // Also check MCP open_document reports externalChange additively (without breaking existing fields).
  const mcpOpened = (await hub.executeMcpTool('open_document', { filePath: 'Umowa.docx' })) as {
    docId: string;
    externalChange?: string;
    externalChangeFile?: string;
  };
  assert.equal(mcpOpened.docId, opened.docId);
  assert.ok(
    hasNewDiskText || (typeof mcpOpened.externalChange === 'string' && /Umowa\.docx/.test(mcpOpened.externalChange)),
    'MCP open_document must also report external change rather than silently returning stale cache',
  );
});

test('R-WC1-4 reloadDocument discards in-memory session, loads new disk content, and restores saves', async (t: TestContext) => {
  const { originalPath, baseBytes, hub } = await setupWorkspace(t);
  const reloadable = hub as ReloadableHub;
  const opened = await hub.openDocument('Umowa.docx', 'review');

  assert.equal(typeof reloadable.reloadDocument, 'function', 'LexDocxHubService.reloadDocument(docId) must exist');

  // 1. External change to X.docx -> reloadDocument -> inspect_document shows new content -> saves work again.
  const newOriginalText = 'Akapit z nowej wersji oryginału na dysku.';
  fs.writeFileSync(originalPath, await withAppendedParagraph(baseBytes, newOriginalText));

  await reloadable.reloadDocument!(opened.docId);
  const inspectedAfterOrig = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as {
    anchors: Array<{ anchorId: string; visibleText: string }>;
  };
  const addedAnchor = inspectedAfterOrig.anchors.find((a) => a.visibleText.includes(newOriginalText));
  assert.ok(addedAnchor, 'inspect_document must show the new disk content of X.docx after reloadDocument');

  // Saves must work again after reloadDocument (disk stamps refreshed).
  const savedAfterOrig = await hub.saveWorkingCopy(opened.docId);
  assert.equal(savedAfterOrig.verified, true);

  // 2. External change to X.asystent.docx -> reloadDocument -> inspect_document shows new working copy -> saves work again.
  const newWorkingText = 'Akapit z nowej wersji kopii roboczej na dysku.';
  fs.writeFileSync(savedAfterOrig.workingPath, await withAppendedParagraph(fs.readFileSync(savedAfterOrig.workingPath), newWorkingText));

  await reloadable.reloadDocument!(opened.docId);
  const inspectedAfterWork = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as {
    anchors: Array<{ anchorId: string; visibleText: string }>;
  };
  assert.ok(
    inspectedAfterWork.anchors.some((a) => a.visibleText.includes(newWorkingText)),
    'inspect_document must show the new disk content of X.asystent.docx after reloadDocument',
  );

  const editAfterReload = (await hub.executeMcpTool('propose_edit', {
    docId: opened.docId,
    anchorId: inspectedAfterWork.anchors.find((a) => a.visibleText.includes('dwóch'))!.anchorId,
    oldText: 'dwóch',
    newText: 'trzech',
    reason: 'Weryfikacja zapisu po przeładowaniu z dysku.',
  })) as { status: string; reason?: string };
  assert.equal(editAfterReload.status, 'applied', editAfterReload.reason);
});

test('R-WC1-5 reloadDocument refuses when in-memory session has unsaved/at-risk Assistant changes unless confirm: true', async (t: TestContext) => {
  const { originalPath, baseBytes, hub } = await setupWorkspace(t);
  const reloadable = hub as ReloadableHub;
  const opened = await hub.openDocument('Umowa.docx', 'review');

  assert.equal(typeof reloadable.reloadDocument, 'function', 'LexDocxHubService.reloadDocument(docId) must exist');

  // Assistant proposes an edit in the session.
  const targetAnchor = opened.snapshot.anchors.find((a) => a.visibleText.includes('dwóch'))!;
  assert.ok(targetAnchor);
  const prop = (await hub.executeMcpTool('propose_edit', {
    docId: opened.docId,
    anchorId: targetAnchor.anchorId,
    oldText: 'dwóch',
    newText: 'czterech',
    reason: 'Propozycja Asystenta w sesji.',
  })) as { status: string; reason?: string };
  assert.equal(prop.status, 'applied', prop.reason);

  // External change to X.docx while session holds Assistant's change.
  const diskText = 'Nowa treść na dysku po propozycji Asystenta.';
  fs.writeFileSync(originalPath, await withAppendedParagraph(baseBytes, diskText));

  // Without confirm: true -> must refuse and keep the in-memory Assistant change intact.
  await assert.rejects(
    () => reloadable.reloadDocument!(opened.docId),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.equal((err as { code?: string }).code, 'reload_confirmation_required');
      assert.match(err.message, /Asystent/);
      assert.match(err.message, /confirm:\s*true|Potwierdź/);
      return true;
    },
    'reloadDocument must refuse without confirm: true when Assistant changes in memory would be discarded',
  );
  const stillInMemory = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as {
    trackedChanges: Array<{ author: string; newText: string }>;
  };
  assert.ok(
    stillInMemory.trackedChanges.some((c) => c.author === 'Asystent' && c.newText.includes('czterech')),
    'refused reloadDocument must preserve in-memory Assistant changes',
  );

  // With confirm: true -> succeeds and reloads disk content.
  await reloadable.reloadDocument!(opened.docId, { confirm: true });
  const afterConfirm = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as {
    anchors: Array<{ visibleText: string }>;
    trackedChanges: Array<{ author: string }>;
  };
  assert.ok(
    afterConfirm.anchors.some((a) => a.visibleText.includes(diskText)),
    'reloadDocument with confirm: true must load new disk content',
  );
  assert.equal(afterConfirm.trackedChanges.filter((c) => c.author === 'Asystent').length, 0);
});

test('R-WC4-1 exportForClient refuses with code output_exists when target changed externally, allows overwrite: true, stays frictionless when unchanged, and refuses symlinks', async (t: TestContext) => {
  const { workspace, hub, author } = await setupWorkspace(t);
  const opened = await hub.openDocument('Umowa.docx', 'review');

  for (const [mode, outputFileName] of [
    ['redline', 'Umowa.klient.docx'],
    ['clean', 'Umowa.final.docx'],
  ] as const) {
    const outputPath = path.join(workspace, outputFileName);

    // 1. Initial export succeeds.
    const first = await hub.exportForClient(opened.docId, mode, author);
    assert.equal(first.outputFileName, outputFileName);
    assert.equal(fs.existsSync(outputPath), true);

    // 2. Re-exporting a file this hub wrote and nobody changed must stay frictionless (no overwrite flag).
    const second = await hub.exportForClient(opened.docId, mode, author);
    assert.equal(second.outputFileName, outputFileName);

    // Touching mtime without changing bytes also stays frictionless.
    const future = new Date(Date.now() + 5000);
    fs.utimesSync(outputPath, future, future);
    const third = await hub.exportForClient(opened.docId, mode, author);
    assert.equal(third.outputFileName, outputFileName);

    // 3. External change to the exported file -> must refuse with code 'output_exists' and keep bytes untouched.
    const externalOutputBytes = await withAppendedParagraph(
      fs.readFileSync(outputPath),
      `Ręczna poprawka w ${outputFileName}.`,
    );
    fs.writeFileSync(outputPath, externalOutputBytes);
    const externalSha = sha256(externalOutputBytes);

    await assert.rejects(
      () => hub.exportForClient(opened.docId, mode, author),
      (err: unknown) => {
        assert.ok(err instanceof Error);
        assert.equal((err as { code?: string }).code, 'output_exists');
        assert.match(err.message, new RegExp(outputFileName.replace(/\./g, '\\.')));
        assert.match(err.message, /sha256/i);
        return true;
      },
      `exportForClient(${mode}) must refuse with code output_exists when ${outputFileName} changed externally`,
    );
    assert.equal(sha256(fs.readFileSync(outputPath)), externalSha, `${outputFileName} bytes must remain untouched`);

    // 4. With overwrite: true -> writes new export and refreshes export stamp.
    const overwritten = await hub.exportForClient(
      opened.docId,
      mode,
      author,
      { overwrite: true } as ExportOptions,
    );
    assert.equal(overwritten.outputFileName, outputFileName);
    assert.notEqual(sha256(fs.readFileSync(outputPath)), externalSha, `${outputFileName} must be overwritten with overwrite: true`);

    // 5. After overwrite, re-exporting unchanged file is frictionless again.
    const afterOverwrite = await hub.exportForClient(opened.docId, mode, author);
    assert.equal(afterOverwrite.outputFileName, outputFileName);

    // 6. Symlink target is refused even with overwrite: true (aligned with exportPdf / compareWorkspaceDocuments).
    const decoy = path.join(workspace, `decoy-${mode}.docx`);
    fs.writeFileSync(decoy, Buffer.from('DECOY'));
    fs.unlinkSync(outputPath);
    fs.symlinkSync(decoy, outputPath);
    await assert.rejects(
      () => hub.exportForClient(opened.docId, mode, author, { overwrite: true } as ExportOptions),
      /dowiązaniem symbolicznym/,
      `exportForClient(${mode}) must refuse symlink even with overwrite: true`,
    );
    assert.equal(fs.readFileSync(decoy, 'utf8'), 'DECOY', 'symlink target must remain untouched');
    fs.unlinkSync(outputPath);
  }
});

test('R-WC4-2 pre-existing X.klient.docx / X.final.docx from outside this hub session refuses with output_exists and truthful lstat sentence', async (t: TestContext) => {
  const { workspace, baseBytes, hub, author } = await setupWorkspace(t);
  const preExisting = await withAppendedParagraph(baseBytes, 'Wcześniejszy plik wynikowy na dysku.');
  const klientPath = path.join(workspace, 'Umowa.klient.docx');
  const finalPath = path.join(workspace, 'Umowa.final.docx');
  fs.writeFileSync(klientPath, preExisting);
  fs.writeFileSync(finalPath, preExisting);
  const preSha = sha256(preExisting);

  const opened = await hub.openDocument('Umowa.docx', 'review');

  for (const [mode, fileName, filePath] of [
    ['redline', 'Umowa.klient.docx', klientPath],
    ['clean', 'Umowa.final.docx', finalPath],
  ] as const) {
    await assert.rejects(
      () => hub.exportForClient(opened.docId, mode, author),
      (err: unknown) => {
        assert.ok(err instanceof Error);
        assert.equal((err as { code?: string }).code, 'output_exists');
        assert.match(err.message, new RegExp(fileName.replace(/\./g, '\\.')));
        assert.match(err.message, /lstat/);
        return true;
      },
    );
    assert.equal(sha256(fs.readFileSync(filePath)), preSha, 'pre-existing output must remain untouched');

    const overwritten = await hub.exportForClient(opened.docId, mode, author, { overwrite: true });
    assert.equal(overwritten.outputFileName, fileName);
    assert.notEqual(sha256(fs.readFileSync(filePath)), preSha);
  }
});

test('R-WC1-6 sentence truthfulness: mtime-only touch is not an external change; created/removed working copy reports presence check; dirty memory refuses reloadDocument without confirm', async (t: TestContext) => {
  const { workspace, originalPath, baseBytes, hub, author } = await setupWorkspace(t);
  const opened = await hub.openDocument('Umowa.docx', 'review');

  // 1. Touching mtime without changing bytes (same sha256) must NOT trigger external change on open, export or reset.
  const later = new Date(Date.now() + 5000);
  fs.utimesSync(originalPath, later, later);
  const touchedOpen = await hub.openDocument('Umowa.docx', 'review');
  assert.equal(touchedOpen.externalChange, undefined, 'touch without byte change must not report externalChange');
  const touchedExport = await hub.exportForClient(opened.docId, 'redline', author);
  assert.equal(touchedExport.outputFileName, 'Umowa.klient.docx');

  // 2. Externally created X.asystent.docx reports presence check (not sha256).
  const workingPath = path.join(workspace, 'Umowa.asystent.docx');
  fs.writeFileSync(workingPath, await withAppendedParagraph(baseBytes, 'Utworzona zewnętrznie kopia robocza.'));
  await assert.rejects(
    () => hub.exportForClient(opened.docId, 'clean', author),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.match(err.message, /Umowa\.asystent\.docx/);
      assert.match(err.message, /pojawił się/);
      assert.match(err.message, /obecność pliku na dysku/);
      return true;
    },
  );

  // Reload picks up the newly created working copy, then external deletion reports 'został usunięty' + presence check.
  await hub.reloadDocument(opened.docId);
  fs.unlinkSync(workingPath);
  await assert.rejects(
    () => hub.exportForClient(opened.docId, 'clean', author),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.match(err.message, /Umowa\.asystent\.docx/);
      assert.match(err.message, /został usunięty/);
      assert.match(err.message, /obecność pliku na dysku/);
      return true;
    },
  );

  // 3. Reload after deletion succeeds (no Assistant changes in session), then an unsaved dirty anchor or Assistant comment refuses reload without confirm: true.
  await hub.reloadDocument(opened.docId);
  const model = hub.getDocument(opened.docId)!;
  model.dirtyAnchors = ['p_001'];
  await assert.rejects(
    () => hub.reloadDocument(opened.docId),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.equal((err as { code?: string }).code, 'reload_confirmation_required');
      assert.match(err.message, /niezapisane zmiany w pamięci: 1/);
      return true;
    },
  );
  await hub.reloadDocument(opened.docId, { confirm: true });

  // Assistant comment also requires confirm: true when disk diverges.
  const anchor = opened.snapshot.anchors.find((a) => a.visibleText.includes('dwóch'))!;
  const commentRes = (await hub.executeMcpTool('propose_comment', {
    docId: opened.docId,
    anchorId: anchor.anchorId,
    quote: 'dwóch',
    body: 'Uwaga Asystenta do sprawdzenia.',
    category: 'question',
  })) as { status: string; reason?: string };
  assert.equal(commentRes.status, 'applied', commentRes.reason);
  fs.writeFileSync(originalPath, await withAppendedParagraph(baseBytes, 'Inna wersja na dysku.'));
  await assert.rejects(
    () => hub.reloadDocument(opened.docId),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.equal((err as { code?: string }).code, 'reload_confirmation_required');
      assert.match(err.message, /komentarze Asystenta: 1/);
      return true;
    },
  );
  await hub.reloadDocument(opened.docId, { confirm: true });
});

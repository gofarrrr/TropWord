import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import EventEmitter from 'node:events';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import type { Worker } from 'node:worker_threads';
import JSZip from 'jszip';
import { documentSegments, viewA, viewR } from '../core/revision-views';
import * as compareRunner from './compare-runner';
import * as hubServiceMod from './hub-service';
import { LexDocxHubService } from './hub-service';

const { terminateCompareWorker } = compareRunner;
const runnerApi = compareRunner as unknown as {
  COMPARE_WORKER_ERROR_MESSAGE?: string;
  COMPARE_WORKER_TIMEOUT_MESSAGE?: string;
  hasCompareWorker?: () => boolean;
  setCompareTimeoutMsForTests?: (ms: number | null) => void;
  setCompareWorkerFactoryForTests?: (factory: (() => Worker) | null) => void;
};
const hubApi = hubServiceMod as unknown as {
  writeFileAtomicSync?: (targetPath: string, data: Uint8Array | string) => void;
};

const FIXTURES_DIR = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const readFixture = (name: string) => fs.readFile(path.join(FIXTURES_DIR, name));
const sha256 = (buf: Uint8Array | Buffer) => crypto.createHash('sha256').update(buf).digest('hex');

async function editDocumentXml(bytes: Uint8Array | Buffer, transform: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  const file = zip.file('word/document.xml');
  assert.ok(file, 'word/document.xml missing');
  const before = await file.async('string');
  const after = transform(before);
  assert.notEqual(after, before, 'transform must modify word/document.xml');
  zip.file('word/document.xml', after);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

class FakeWorker extends EventEmitter {
  terminated = false;
  constructor(private readonly onPost: (msg: unknown, self: FakeWorker) => void) {
    super();
  }
  postMessage(msg: unknown) {
    this.onPost(msg, this);
  }
  ref() {
    // no-op
  }
  unref() {
    // no-op
  }
  async terminate(): Promise<number> {
    this.terminated = true;
    return 0;
  }
}

test('R6b-B1a symlinked or non-regular .redline.docx target is refused before worker runs and even with overwrite: true', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6bb-b1a-'));
  const outside = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6bb-out-'));
  t.after(async () => {
    await terminateCompareWorker();
    await fs.rm(workspace, { recursive: true, force: true });
    await fs.rm(outside, { recursive: true, force: true });
  });

  const a = await readFixture('umowa-lo.docx');
  const b = await editDocumentXml(a, (xml) => xml.replace('dwóch', 'trzech'));
  const important = await readFixture('a1-lo.docx');
  const importantPath = path.join(workspace, 'Wazne.docx');
  const outsidePath = path.join(outside, 'Obce.docx');

  await fs.writeFile(path.join(workspace, 'A.docx'), a);
  await fs.writeFile(path.join(workspace, 'B.docx'), b);
  await fs.writeFile(importantPath, important);
  await fs.writeFile(outsidePath, important);
  const importantHashBefore = sha256(important);

  const redlinePath = path.join(workspace, 'B.redline.docx');
  await fs.symlink(importantPath, redlinePath);

  const hub = new LexDocxHubService(workspace, 'Prawnik');

  // 1. Symlink pointing to an original inside the workspace (without and with overwrite: true)
  const expectedSymlinkReason =
    'Odmowa zapisu: „B.redline.docx” jest dowiązaniem symbolicznym; nie zapisano pliku wynikowego, aby nie nadpisać innego pliku. Usuń lub zmień nazwę tego dowiązania.';

  for (const overwrite of [false, true]) {
    const res = await hub.compareWorkspaceDocuments({ left: 'A.docx', right: 'B.docx', overwrite });
    assert.equal(res.ok, false, `overwrite=${overwrite} must refuse symlinked output`);
    assert.equal(res.code, 'unsafe_output_path');
    assert.equal(res.outputFileName, 'B.redline.docx', 'must name B.redline.docx, never Wazne.docx');
    assert.equal(res.reason, expectedSymlinkReason);
    assert.equal(sha256(await fs.readFile(importantPath)), importantHashBefore, 'Wazne.docx must remain byte-identical');
    assert.equal((await fs.lstat(redlinePath)).isSymbolicLink(), true, 'symlink itself must remain untouched');
  }

  // 2. Symlink pointing outside the workspace
  await fs.unlink(redlinePath);
  await fs.symlink(outsidePath, redlinePath);
  const outRes = await hub.compareWorkspaceDocuments({ left: 'A.docx', right: 'B.docx', overwrite: true });
  assert.equal(outRes.ok, false);
  assert.equal(outRes.code, 'unsafe_output_path');
  assert.equal(outRes.reason, expectedSymlinkReason);
  assert.equal(sha256(await fs.readFile(outsidePath)), importantHashBefore);

  // 3. Dangling symlink
  await fs.unlink(redlinePath);
  await fs.symlink(path.join(workspace, 'nie-istnieje.docx'), redlinePath);
  const danglingRes = await hub.compareWorkspaceDocuments({ left: 'A.docx', right: 'B.docx', overwrite: true });
  assert.equal(danglingRes.ok, false);
  assert.equal(danglingRes.code, 'unsafe_output_path');
  assert.equal(danglingRes.reason, expectedSymlinkReason);

  // 4. Directory named B.redline.docx
  await fs.unlink(redlinePath);
  await fs.mkdir(redlinePath);
  const dirRes = await hub.compareWorkspaceDocuments({ left: 'A.docx', right: 'B.docx', overwrite: true });
  assert.equal(dirRes.ok, false);
  assert.equal(dirRes.code, 'unsafe_output_path');
  assert.equal(
    dirRes.reason,
    'Odmowa zapisu: „B.redline.docx” nie jest zwykłym plikiem (np. jest katalogiem); nie zapisano pliku wynikowego.',
  );
  // No temp files leaked in workspace
  assert.equal((await fs.readdir(workspace)).some((n) => n.includes('.tmp.')), false);
});

test('R6b-B1b exportForClient refuses symlinked or non-regular .klient.docx and .final.docx without overwriting target', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6bb-b1b-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));

  const umowa = await readFixture('umowa-lo.docx');
  const important = await readFixture('a1-lo.docx');
  const importantPath = path.join(workspace, 'Wazne.docx');
  await fs.writeFile(path.join(workspace, 'Umowa.docx'), umowa);
  await fs.writeFile(importantPath, important);
  const importantHashBefore = sha256(important);

  const hub = new LexDocxHubService(workspace, 'Prawnik');
  const opened = await hub.openDocument('Umowa.docx', 'review');

  for (const [mode, fileName] of [
    ['redline', 'Umowa.klient.docx'],
    ['clean', 'Umowa.final.docx'],
  ] as const) {
    const targetPath = path.join(workspace, fileName);
    await fs.symlink(importantPath, targetPath);

    await assert.rejects(
      hub.exportForClient(opened.docId, mode, 'Prawnik'),
      {
        message: `Odmowa zapisu: „${fileName}” jest dowiązaniem symbolicznym; nie zapisano pliku wynikowego, aby nie nadpisać innego pliku. Usuń lub zmień nazwę tego dowiązania.`,
      },
    );
    assert.equal(sha256(await fs.readFile(importantPath)), importantHashBefore, `${fileName}: Wazne.docx must stay byte-identical`);
    assert.equal((await fs.lstat(targetPath)).isSymbolicLink(), true);
    await fs.unlink(targetPath);

    await fs.mkdir(targetPath);
    await assert.rejects(
      hub.exportForClient(opened.docId, mode, 'Prawnik'),
      {
        message: `Odmowa zapisu: „${fileName}” nie jest zwykłym plikiem (np. jest katalogiem); nie zapisano pliku wynikowego.`,
      },
    );
    await fs.rmdir(targetPath);
  }
  assert.equal((await fs.readdir(workspace)).some((n) => n.includes('.tmp.')), false);
});

test('R6b-B2 same-file check catches case-insensitive alias (A.docx vs a.docx) via realpathSync.native', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6bb-case-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));

  const umowa = await readFixture('umowa-lo.docx');
  await fs.writeFile(path.join(workspace, 'A.docx'), umowa);

  // Detect whether this filesystem is case-insensitive.
  let caseInsensitive = false;
  try {
    await fs.access(path.join(workspace, 'a.docx'));
    caseInsensitive = true;
  } catch {
    caseInsensitive = false;
  }
  if (!caseInsensitive) {
    t.skip('filesystem is case-sensitive');
    return;
  }

  const hub = new LexDocxHubService(workspace, 'Prawnik');
  const res = await hub.compareWorkspaceDocuments({ left: 'A.docx', right: 'a.docx' });
  assert.equal(res.ok, false);
  assert.equal(res.code, 'same_file');
  assert.equal(
    res.reason,
    'Wersja A i Wersja B wskazują ten sam plik („A.docx”). Wybierz dwie różne wersje dokumentu.',
  );
  assert.equal((await fs.readdir(workspace)).some((n) => n.toLowerCase().endsWith('.redline.docx')), false);
});

test('R6b-B3 worker timeout terminates worker, returns Polish sentence, and next compare starts a fresh worker', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6bb-timeout-'));
  t.after(async () => {
    runnerApi.setCompareTimeoutMsForTests?.(null);
    runnerApi.setCompareWorkerFactoryForTests?.(null);
    await terminateCompareWorker();
    await fs.rm(workspace, { recursive: true, force: true });
  });

  const a = await readFixture('umowa-lo.docx');
  const b = await editDocumentXml(a, (xml) => xml.replace('dwóch', 'trzech'));
  await fs.writeFile(path.join(workspace, 'A.docx'), a);
  await fs.writeFile(path.join(workspace, 'B.docx'), b);

  assert.equal(typeof runnerApi.setCompareTimeoutMsForTests, 'function', 'compare-runner must support timeout');
  assert.equal(typeof runnerApi.setCompareWorkerFactoryForTests, 'function', 'compare-runner must support worker factory');
  assert.equal(typeof runnerApi.hasCompareWorker, 'function', 'compare-runner must report worker liveness');

  await terminateCompareWorker();
  const hungWorkers: FakeWorker[] = [];
  runnerApi.setCompareTimeoutMsForTests!(80);
  runnerApi.setCompareWorkerFactoryForTests!(() => {
    const w = new FakeWorker(() => {
      // Never responds (simulates hung WASM worker)
    });
    hungWorkers.push(w);
    return w as unknown as Worker;
  });

  const hub = new LexDocxHubService(workspace, 'Prawnik');
  const timedOut = await hub.compareWorkspaceDocuments({ left: 'A.docx', right: 'B.docx' });
  assert.equal(timedOut.ok, false);
  assert.equal(timedOut.code, 'compare_engine_failed');
  assert.equal(timedOut.reason, runnerApi.COMPARE_WORKER_TIMEOUT_MESSAGE);
  assert.equal(hungWorkers[0]?.terminated, true, 'timed-out worker must be terminated');
  assert.equal(runnerApi.hasCompareWorker!(), false, 'timed-out worker handle must be cleared');
  assert.equal((await fs.readdir(workspace)).includes('B.redline.docx'), false);

  // Restore real worker and default timeout: next compare must start a fresh worker and succeed.
  runnerApi.setCompareTimeoutMsForTests!(null);
  runnerApi.setCompareWorkerFactoryForTests!(null);
  const ok = await hub.compareWorkspaceDocuments({ left: 'A.docx', right: 'B.docx' });
  assert.equal(ok.ok, true, ok.ok ? '' : ok.reason);
  assert.equal(runnerApi.hasCompareWorker!(), true);
});

test('R6b-B4 worker errors (error event, crash exit, module load error, spawn throw) map to one sanitized Polish sentence', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6bb-err-'));
  t.after(async () => {
    runnerApi.setCompareWorkerFactoryForTests?.(null);
    await terminateCompareWorker();
    await fs.rm(workspace, { recursive: true, force: true });
  });

  assert.equal(typeof runnerApi.setCompareWorkerFactoryForTests, 'function', 'compare-runner must support worker factory');
  assert.equal(typeof runnerApi.COMPARE_WORKER_ERROR_MESSAGE, 'string');

  const a = await readFixture('umowa-lo.docx');
  const b = await editDocumentXml(a, (xml) => xml.replace('dwóch', 'trzech'));
  await fs.writeFile(path.join(workspace, 'A.docx'), a);
  await fs.writeFile(path.join(workspace, 'B.docx'), b);
  const hub = new LexDocxHubService(workspace, 'Prawnik');

  const scenarios: Array<{ name: string; factory: () => Worker }> = [
    {
      name: 'error event with file path and English message',
      factory: () =>
        new FakeWorker((_msg, self) => {
          setTimeout(() => self.emit('error', new Error('ERR_MODULE_NOT_FOUND: Cannot find /Users/secret/compare-worker.mjs')), 5);
        }) as unknown as Worker,
    },
    {
      name: 'worker crash (exit code 1)',
      factory: () =>
        new FakeWorker((_msg, self) => {
          setTimeout(() => self.emit('exit', 1), 5);
        }) as unknown as Worker,
    },
    {
      name: 'worker caught exception message with stack',
      factory: () =>
        new FakeWorker((msg, self) => {
          const { id } = msg as { id: number };
          setTimeout(() => self.emit('message', { id, error: 'TypeError: Cannot read properties of undefined\n    at /secret/path.ts:42:1' }), 5);
        }) as unknown as Worker,
    },
    {
      name: 'worker spawn throws synchronously',
      factory: () => {
        throw new Error('ENOENT: no such file /secret/compare-worker.mjs');
      },
    },
  ];

  for (const scenario of scenarios) {
    await terminateCompareWorker();
    runnerApi.setCompareWorkerFactoryForTests!(scenario.factory);
    const res = await hub.compareWorkspaceDocuments({ left: 'A.docx', right: 'B.docx' });
    assert.equal(res.ok, false, scenario.name);
    assert.equal(res.code, 'compare_engine_failed', scenario.name);
    assert.equal(res.reason, runnerApi.COMPARE_WORKER_ERROR_MESSAGE, scenario.name);
    assert.doesNotMatch(res.reason, /\/Users|\/secret|Error|Cannot|ENOENT|stack|mjs|\.ts/i, scenario.name);
  }

  // Subsequent compare with real worker succeeds cleanly.
  await terminateCompareWorker();
  runnerApi.setCompareWorkerFactoryForTests!(null);
  const ok = await hub.compareWorkspaceDocuments({ left: 'A.docx', right: 'B.docx' });
  assert.equal(ok.ok, true, ok.ok ? '' : ok.reason);
});

test('R6b-B5 writeFileAtomicSync removes temporary file when final rename fails', async (t: TestContext) => {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6bb-atomic-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));

  assert.equal(typeof hubApi.writeFileAtomicSync, 'function', 'writeFileAtomicSync must be exported for verification');
  const targetDir = path.join(dir, 'B.redline.docx');
  await fs.mkdir(targetDir);

  assert.throws(() => hubApi.writeFileAtomicSync!(targetDir, Buffer.from('hello')));
  const entries = await fs.readdir(dir);
  assert.deepEqual(entries, ['B.redline.docx'], `no *.tmp.* file may remain after failed rename, found: ${entries.join(', ')}`);
});

test('R6b-B6 asymmetric A/B mapping (left: accept, right: reject) applies each policy to its own side in report and redline content', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6bb-ab-'));
  t.after(async () => {
    await terminateCompareWorker();
    await fs.rm(workspace, { recursive: true, force: true });
  });

  // recenzja-lo has Jan Kowalski's 3 open changes: +("łącznie "), -("14"), +("30").
  // v2 additionally changes "dwóch" -> "trzech" outside Jan's changes.
  // With left=accept (A has "łącznie", "30", "dwóch") and right=reject (B has "14", "trzech", no "łącznie", no "30"),
  // redline A -> B MUST delete "30" & "łącznie" & "dwóch" and insert "14" & "trzech".
  const v1 = await readFixture('recenzja-lo.docx');
  const v2 = await editDocumentXml(v1, (xml) => xml.replace('dwóch', 'trzech'));
  await fs.writeFile(path.join(workspace, 'wersja-a.docx'), v1);
  await fs.writeFile(path.join(workspace, 'wersja-b.docx'), v2);

  const hub = new LexDocxHubService(workspace, 'Prawnik');
  const res = await hub.compareWorkspaceDocuments({
    left: 'wersja-a.docx',
    right: 'wersja-b.docx',
    openChanges: { left: 'accept', right: 'reject' },
  });
  assert.equal(res.ok, true, res.ok ? '' : res.reason);
  assert.equal(res.report.left.policy, 'accept');
  assert.equal(res.report.right.policy, 'reject');
  assert.equal(res.report.summary[0], 'Wersja A: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.');
  assert.equal(res.report.summary[1], 'Wersja B: odrzucono do porównania: 3 zmiany autora: Jan Kowalski.');

  const outBytes = await fs.readFile(res.outputPath);
  const zip = await JSZip.loadAsync(outBytes);
  const docXml = await zip.file('word/document.xml')!.async('string');
  const segs = documentSegments(docXml);
  const rejectedView = viewR(segs); // Wersja A (after Jan's changes accepted)
  const acceptedView = viewA(segs); // Wersja B (after Jan's changes rejected)

  assert.match(rejectedView, /łącznie 20%/);
  assert.match(rejectedView, /Termin płatności: 30 dni/);
  assert.doesNotMatch(rejectedView, /Termin płatności: 14 dni/);
  assert.match(rejectedView, /dwóch/);

  assert.doesNotMatch(acceptedView, /łącznie 20%/);
  assert.match(acceptedView, /Termin płatności: 14 dni/);
  assert.doesNotMatch(acceptedView, /Termin płatności: 30 dni/);
  assert.match(acceptedView, /trzech/);

  // Generated changes by Prawnik specifically delete "30" and insert "14" (opposite of reject/accept).
  const delByPrawnik = res.report.generatedChanges.filter((c) => c.kind === 'w:del' && c.author === 'Prawnik').map((c) => c.text).join('|');
  const insByPrawnik = res.report.generatedChanges.filter((c) => c.kind === 'w:ins' && c.author === 'Prawnik').map((c) => c.text).join('|');
  assert.match(delByPrawnik, /30/);
  assert.match(delByPrawnik, /łącznie/);
  assert.match(insByPrawnik, /14/);
  assert.match(insByPrawnik, /trzech/);
});

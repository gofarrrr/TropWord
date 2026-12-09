import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { generateSampleDocxBytes } from '../core/sample-contracts';
import { LexDocxHubService } from './hub-service';

function refusal(fileName: string): string {
  return `Odmowa dostępu: plik „${fileName}” jest dowiązaniem symbolicznym, którego cel leży poza katalogiem roboczym lub nie istnieje ` +
    '(sprawdzono lstat i realpath); nie odczytano go ani nie zapisano.';
}

async function setup(t: TestContext) {
  const base = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh11-'));
  t.after(() => fs.rm(base, { recursive: true, force: true }));
  const workspace = path.join(base, 'sprawy');
  const outside = path.join(base, 'cudze');
  await fs.mkdir(workspace);
  await fs.mkdir(outside);
  const [mine, foreign] = await generateSampleDocxBytes();
  await fs.writeFile(path.join(workspace, 'Umowa.docx'), mine.bytes);
  await fs.writeFile(path.join(outside, 'obce.docx'), foreign.bytes);
  await fs.writeFile(
    path.join(outside, 'obce.session.json'),
    JSON.stringify({ docId: 'x', fileName: 'Umowa.docx', docRevision: 7, mode: 'draft', decisions: [], log: [] }),
  );
  return { workspace, outside, hub: new LexDocxHubService(workspace), foreignDocx: foreign.bytes };
}

test('RH11 a .asystent.docx that is a symlink out of the workspace is refused, not loaded', async (t: TestContext) => {
  const { workspace, outside, hub } = await setup(t);
  await fs.symlink(path.join(outside, 'obce.docx'), path.join(workspace, 'Umowa.asystent.docx'));
  await assert.rejects(hub.openDocument('Umowa.docx'), { message: refusal('Umowa.asystent.docx') });
  assert.equal(hub.getActiveDocId(), null);
});

test('RH11 a .asystent.session.json that is a symlink out of the workspace is refused, not read', async (t: TestContext) => {
  const { workspace, outside, hub } = await setup(t);
  await fs.symlink(path.join(outside, 'obce.session.json'), path.join(workspace, 'Umowa.asystent.session.json'));
  await assert.rejects(hub.openDocument('Umowa.docx'), { message: refusal('Umowa.asystent.session.json') });
  assert.equal(hub.getActiveDocId(), null);
});

test('RH11 a dangling symlink in place of a case file is refused as well', async (t: TestContext) => {
  const { workspace, outside, hub } = await setup(t);
  await fs.symlink(path.join(outside, 'nie-ma.docx'), path.join(workspace, 'Umowa.asystent.docx'));
  await assert.rejects(hub.openDocument('Umowa.docx'), { message: refusal('Umowa.asystent.docx') });
});

test('RH11 an upload next to a symlinked session file is refused and writes nothing', async (t: TestContext) => {
  const { workspace, outside, hub, foreignDocx } = await setup(t);
  await fs.symlink(path.join(outside, 'obce.session.json'), path.join(workspace, 'Nowa.asystent.session.json'));
  await assert.rejects(hub.saveUploadedDocx('Nowa.docx', Buffer.from(foreignDocx)), { message: refusal('Nowa.asystent.session.json') });
  assert.deepEqual((await fs.readdir(workspace)).sort(), ['Nowa.asystent.session.json', 'Umowa.docx']);
});

test('RH11 saving the working copy refuses a session file that became a symlink out of the workspace', async (t: TestContext) => {
  const { workspace, outside, hub } = await setup(t);
  const { docId } = await hub.openDocument('Umowa.docx');
  const session = path.join(workspace, 'Umowa.asystent.session.json');
  const outsideSession = path.join(outside, 'obce.session.json');
  const before = await fs.readFile(outsideSession);
  await fs.rm(session, { force: true });
  await fs.symlink(outsideSession, session);
  await assert.rejects(hub.saveWorkingCopy(docId), { message: refusal('Umowa.asystent.session.json') });
  assert.deepEqual(await fs.readFile(outsideSession), before);
  assert.ok((await fs.lstat(session)).isSymbolicLink(), 'link nie może zostać po cichu podmieniony');
});

test('RH11 a symlink that stays inside the workspace is not refused by this check', async (t: TestContext) => {
  const { workspace, hub } = await setup(t);
  await fs.mkdir(path.join(workspace, 'archiwum'));
  await fs.writeFile(path.join(workspace, 'archiwum', 'sesja.json'), '{"fileName":"Umowa.docx","docRevision":1,"mode":"review"}');
  await fs.symlink(path.join(workspace, 'archiwum', 'sesja.json'), path.join(workspace, 'Umowa.asystent.session.json'));
  const opened = await hub.openDocument('Umowa.docx');
  assert.equal(opened.fileName, 'Umowa.docx');
});

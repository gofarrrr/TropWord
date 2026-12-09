/**
 * R3f (Sol's review of R3e):
 * - item A: the save path refuses a package that changes a part other than the body (story-guard.ts), whatever route
 *   produced it; a body-only change passes;
 * - item B: `leave()` saves pending edits and resolves true only after the hub's answer; false on a refusal or a
 *   timeout (the window then stays on the document).
 * Synthetic fixture: tests/fixtures/edytor/umowa-lo.docx.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { FolioSync, type EditorPort, type SyncView } from './folio-sync';
import { STORY_PART, docxForeignPartChanges } from './story-guard';
import type { EditorSaveOutcome } from '../api/hub-client';

const fixture = fs.readFileSync(path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx'));
const original = fixture.buffer.slice(fixture.byteOffset, fixture.byteOffset + fixture.byteLength) as ArrayBuffer;

async function variant(change: (zip: JSZip) => Promise<void> | void): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(original);
  await change(zip);
  return zip.generateAsync({ type: 'arraybuffer' });
}

const editBody = (zip: JSZip) => zip.file('word/document.xml')!.async('string').then((xml) => {
  zip.file('word/document.xml', xml.replace('Umowę sporządzono', 'Umowę sporządzono bodyq'));
});

test('R3f item A: a body-only change passes the part check; the fixture has footnotes', async () => {
  assert.ok(STORY_PART.test('word/footnotes.xml') && !STORY_PART.test('word/document.xml') && !STORY_PART.test('word/numbering.xml'));
  const zip = await JSZip.loadAsync(original);
  assert.ok(zip.file('word/footnotes.xml'), 'the fixture has a footnotes part');
  assert.deepEqual(await docxForeignPartChanges(original, original), []);
  assert.deepEqual(await docxForeignPartChanges(await variant(editBody), original), []);
});

test('R3f item A: a changed footnote, a new header part or a removed part is found', async () => {
  const footnote = await variant(async (zip) => {
    const xml = await zip.file('word/footnotes.xml')!.async('string');
    zip.file('word/footnotes.xml', xml.replace('</w:t>', ' przypisq</w:t>'));
  });
  assert.deepEqual(await docxForeignPartChanges(footnote, original), ['word/footnotes.xml']);
  const header = await variant((zip) => { zip.file('word/header9.xml', '<w:hdr/>'); });
  assert.deepEqual(await docxForeignPartChanges(header, original), ['word/header9.xml']);
  const removed = await variant((zip) => { zip.remove('word/footnotes.xml'); });
  assert.deepEqual(await docxForeignPartChanges(removed, original), ['word/footnotes.xml']);
  assert.equal(await docxForeignPartChanges(new TextEncoder().encode('nie zip').buffer as ArrayBuffer, original), null);
});

function setup(outgoing: () => ArrayBuffer, hubAnswer: () => Promise<EditorSaveOutcome>) {
  const saves: ArrayBuffer[] = [];
  const timers: Array<() => void> = [];
  let content = 'v1';
  const editor: EditorPort = {
    async save() { return outgoing(); },
    async load() { return content; },
    snapshot() { return content; },
    same(a, b) { return a === b; },
  };
  let view: SyncView = { status: 'saved', conflict: null, revision: 0 };
  const sync = new FolioSync({
    getWorkingCopy: async () => ({ bytes: original, docRevision: 1 }),
    editorSave: async (_base, bytes) => { saves.push(bytes); return hubAnswer(); },
    ack: () => undefined,
  }, { set: (fn) => { timers.push(fn); return timers.length - 1; }, clear: () => undefined }, (v) => { view = v; });
  return {
    sync, saves, timers, editor, view: () => view,
    type(text: string) { content += text; sync.onEdit(); },
  };
}

test('R3f item A: a save that would change word/footnotes.xml is not sent; the window shows why', async () => {
  const footnote = await variant(async (zip) => {
    const xml = await zip.file('word/footnotes.xml')!.async('string');
    zip.file('word/footnotes.xml', xml.replace('</w:t>', ' przypisq</w:t>'));
  });
  const h = setup(() => footnote, async () => ({ status: 'applied', docRevision: 2 }) as EditorSaveOutcome);
  await h.sync.initialLoad();
  h.sync.attach(h.editor);
  h.type(' x');
  await h.sync.save();
  assert.equal(h.saves.length, 0, 'nothing was sent to the hub');
  assert.match(h.view().conflict?.reason ?? '', /word\/footnotes\.xml/);
  assert.equal(h.view().status, 'dirty');
  assert.equal(await h.sync.leave(), false, 'the window may not be left');
});

test('R3f item B: leave() sends pending edits and resolves true after the hub answered', async () => {
  const body = await variant(editBody);
  const h = setup(() => body, async () => ({ status: 'applied', docRevision: 2 }) as EditorSaveOutcome);
  await h.sync.initialLoad();
  h.sync.attach(h.editor);
  h.type(' bodyq');
  assert.equal(h.sync.hasUnsaved(), true);
  assert.equal(await h.sync.leave(), true);
  assert.equal(h.saves.length, 1);
  assert.equal(h.view().status, 'saved');
  assert.equal(h.sync.hasUnsaved(), false);
});

test('R3f item B: leave() resolves false when the hub does not answer in time', async () => {
  const body = await variant(editBody);
  const h = setup(() => body, () => new Promise<EditorSaveOutcome>(() => undefined));
  await h.sync.initialLoad();
  h.sync.attach(h.editor);
  h.type(' bodyq');
  const left = h.sync.leave(5_000);
  await new Promise((resolve) => setTimeout(resolve, 50));
  for (const fire of h.timers.splice(0)) fire(); // the leave timeout (and the autosave timer) elapse
  assert.equal(await left, false);
  assert.equal(h.sync.hasUnsaved(), true);
});

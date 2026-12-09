/**
 * R3: the window's save through the hub (`editorSave`, behind `POST /api/documents/:docId/editor-save`).
 * - stale baseRevision: nothing kept from the bytes, nothing lost on disk (409 at the HTTP level);
 * - T-09 (PROP-04): the lawyer changes "30 dni" to "45 dni"; the agent's propose_edit with oldText "30 dni" is
 *   refused and the lawyer's text stays;
 * - the lawyer's edits arrive as tracked changes authored by the lawyer;
 * - a save that accepts or rejects a change (decision 2: only in the LexDocx panel) is refused;
 * - A4: an original or working copy changed on disk outside the hub refuses the next write with a sentence.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { FolioEngineSession } from '../../src/core/folio-engine-session';
import { validateProposeEdit } from '../../src/core/anchor-validator';
import {
  externalChangeMessage,
  foreignAuthoredMessage,
  staleRevisionMessage,
  untrackedEditMessage,
} from '../../src/hub/editor-sync';
import { movedOrResolvedMessage } from '../../src/hub/editor-save-identity';
import { ENGINES, LAWYER, call, inspect, loadParts, openCase, partText } from './helpers';
import { windowDecide, windowEdit } from './window-sim';

const cellWith = async (c: Awaited<ReturnType<typeof openCase>>, text: string) => {
  const { anchors } = await inspect(c);
  const anchor = anchors.find((candidate) => candidate.visibleText.includes(text));
  assert.ok(anchor, `fixture holds "${text}"`);
  return anchor;
};

async function workingCopy(c: Awaited<ReturnType<typeof openCase>>) {
  return (await c.hub.getWorkingCopy(c.docId));
}

for (const engine of ENGINES) {
  test(`[${engine}] R3 a save with a stale baseRevision is refused and keeps nothing; the disk stays as it was`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = await cellWith(c, '30 dni');
    const { bytes, docRevision } = await workingCopy(c);
    const edited = await windowEdit(bytes, anchor.anchorId, '30 dni', '45 dni', LAWYER);
    // The agent writes first: the revision moves on.
    const agent = await call(c, 'propose_comment', { anchorId: anchor.anchorId, quote: '30 dni', body: 'Termin do sprawdzenia.', category: 'question' });
    assert.equal(agent.status, 'applied', agent.reason);
    const diskBefore = fs.readFileSync(c.workingPath);
    const answer = await c.hub.editorSave(c.docId, docRevision, edited);
    assert.equal(answer.status, 'stale');
    assert.ok('reason' in answer);
    assert.equal(answer.reason, staleRevisionMessage(docRevision, docRevision + 1));
    assert.deepEqual(fs.readFileSync(c.workingPath), diskBefore, 'working copy unchanged');
    assert.equal((await inspect(c)).docRevision, docRevision + 1);
    assert.ok(!(await inspect(c)).anchors.find((a) => a.anchorId === anchor.anchorId)!.visibleText.includes('45 dni'));
  });

  test(`[${engine}] R3 T-09 the lawyer's "45 dni" from the window stays; the agent's edit of "30 dni" is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = await cellWith(c, '30 dni');
    const { bytes, docRevision } = await workingCopy(c);
    const edited = await windowEdit(bytes, anchor.anchorId, '30 dni', '45 dni', LAWYER);
    const saved = await c.hub.editorSave(c.docId, docRevision, edited);
    assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
    assert.equal(saved.docRevision, docRevision + 1);

    const after = await inspect(c);
    const lawyerChanges = after.trackedChanges.filter((change) => change.anchorId === anchor.anchorId);
    assert.ok(lawyerChanges.length > 0, 'the edit is a tracked change');
    for (const change of lawyerChanges) assert.equal(change.author, LAWYER, 'authored by the lawyer, not the assistant');
    assert.ok(!after.trackedChanges.some((change) => change.author === 'Asystent'));

    const agent = await call(c, 'propose_edit', { anchorId: anchor.anchorId, oldText: '30 dni', newText: '60 dni', reason: 'Dłuższy termin' });
    assert.equal(agent.status, 'rejected');
    assert.equal(agent.reason, `nie zastosowano: cytowany fragment oldText nie występuje w kotwicy ${anchor.anchorId} (tekst mógł zostać ręcznie zmieniony przez prawnika)`);
    const parts = await loadParts(fs.readFileSync(c.workingPath));
    const xml = partText(parts, 'word/document.xml');
    assert.ok(xml.includes('45 dni') || /45<\/w:t>/.test(xml), "the lawyer's text stays in the working copy");
    assert.ok(!xml.includes('60 dni'));
    assert.match(xml, new RegExp(`w:author="${LAWYER.replace(/\./g, '\\.')}"`));
  });

  test(`[${engine}] R3 a save that accepts or rejects another author's change is refused (decision 2)`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const { trackedChanges } = await inspect(c);
    const jan = trackedChanges.filter((change) => change.author === 'Jan Kowalski');
    assert.ok(jan.length >= 2);
    for (const action of ['accept', 'reject'] as const) {
      const { bytes, docRevision } = await workingCopy(c);
      const decided = await windowDecide(bytes, jan[0].changeId, action, LAWYER);
      const diskBefore = fs.existsSync(c.workingPath) ? fs.readFileSync(c.workingPath) : null;
      const answer = await c.hub.editorSave(c.docId, docRevision, decided);
      assert.equal(answer.status, 'rejected', action);
      assert.ok('reason' in answer);
      const removed = answer.reason.match(/liczba zmian: (\d+)/)?.[1];
      assert.equal(answer.reason, movedOrResolvedMessage(Number(removed), 'Jan Kowalski'));
      assert.deepEqual(fs.existsSync(c.workingPath) ? fs.readFileSync(c.workingPath) : null, diskBefore);
      assert.equal((await inspect(c)).trackedChanges.length, trackedChanges.length);
      assert.equal((await inspect(c)).docRevision, docRevision);
    }
  });

  test(`[${engine}] R3 a save whose new changes are authored by someone other than the lawyer is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = await cellWith(c, '30 dni');
    const { bytes, docRevision } = await workingCopy(c);
    const edited = await windowEdit(bytes, anchor.anchorId, '30 dni', '45 dni', 'Asystent');
    const answer = await c.hub.editorSave(c.docId, docRevision, edited);
    assert.equal(answer.status, 'rejected');
    assert.ok('reason' in answer);
    const count = Number(answer.reason.match(/\((\d+) zmian/)?.[1]);
    assert.equal(answer.reason, foreignAuthoredMessage(count, 'Asystent', LAWYER));
  });

  test(`[${engine}] R3 in review mode a save that changes text without tracking is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = await cellWith(c, '30 dni');
    const { bytes, docRevision } = await workingCopy(c);
    const window = await FolioEngineSession.open(bytes, {
      docId: 'okno', fileName: 'okno.docx', originalPath: '', workingPath: '', sessionPath: '', originalSha256: '',
      mode: 'draft', docRevision: 1, lastCheckpointAt: null,
    });
    const validation = validateProposeEdit(window.projection, { docId: 'okno', anchorId: anchor.anchorId, oldText: '30 dni', newText: '45 dni', reason: 'x', author: LAWYER });
    assert.ok(validation.ok);
    assert.equal((await window.proposeEdit(validation.command)).status, 'applied');
    const answer = await c.hub.editorSave(c.docId, docRevision, await window.serialize());
    assert.equal(answer.status, 'rejected');
    assert.ok('reason' in answer);
    assert.equal(answer.reason, untrackedEditMessage(anchor.anchorId));
  });

  test(`[${engine}] R3 A4 an original changed on disk outside LexDocx refuses the next write with a sentence`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = await cellWith(c, '30 dni');
    const originalPath = `${c.dir}/${c.fileName}`;
    // A touch with the same bytes is not a change (mtime moves, sha256 stays).
    const later = new Date(Date.now() + 5000);
    fs.utimesSync(originalPath, later, later);
    const touched = await call(c, 'propose_comment', { anchorId: anchor.anchorId, quote: '30 dni', body: 'Uwaga.', category: 'question' });
    assert.equal(touched.status, 'applied', touched.reason);
    const diskBefore = fs.readFileSync(c.workingPath);
    fs.appendFileSync(originalPath, Buffer.from('zmiana poza LexDocx'));
    const agent = await call(c, 'propose_comment', { anchorId: anchor.anchorId, quote: '30 dni', body: 'Druga uwaga.', category: 'question' });
    assert.equal(agent.status, 'rejected');
    assert.equal(agent.reason, externalChangeMessage(originalPath, 'oryginał', 'changed'));
    assert.deepEqual(fs.readFileSync(c.workingPath), diskBefore);
  });

  test(`[${engine}] R3 A4 a working copy rewritten outside LexDocx refuses the window's save`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = await cellWith(c, '30 dni');
    await c.hub.saveWorkingCopy(c.docId);
    const { bytes, docRevision } = await workingCopy(c);
    const edited = await windowEdit(bytes, anchor.anchorId, '30 dni', '45 dni', LAWYER);
    const foreign = Buffer.concat([fs.readFileSync(c.workingPath), Buffer.from('x')]);
    fs.writeFileSync(c.workingPath, foreign);
    const answer = await c.hub.editorSave(c.docId, docRevision, edited);
    assert.equal(answer.status, 'rejected');
    assert.ok('reason' in answer);
    assert.equal(answer.reason, externalChangeMessage(c.workingPath, 'kopia robocza', 'changed'));
    assert.deepEqual(fs.readFileSync(c.workingPath), foreign, 'the external bytes are not overwritten');
  });
}

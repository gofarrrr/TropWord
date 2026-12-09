/**
 * R2c (findings 6 and 7): the file that is renamed into place holds exactly the bytes the guards checked, and a
 * comment resolution that throws leaves no trace in the engine.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { call, ENGINES, inspect, openCase } from '../../tests/acceptance/helpers';

const edit = { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Test.' };

for (const engine of ENGINES) {
  test(`R2c ${engine} (finding 6): bytes read back that differ from the checked bytes are refused, nothing is renamed`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await c.hub.saveWorkingCopy(c.docId);
    const before = fs.readFileSync(c.workingPath);
    // A valid DOCX with another title, written into the temp file between fsync and read-back.
    const zip = await JSZip.loadAsync(c.original);
    const xml = await zip.file('word/document.xml')!.async('string');
    zip.file('word/document.xml', xml.replace('UMOWA O ŚWIADCZENIE', 'UMOWA PODMIENIONA'));
    const other = await zip.generateAsync({ type: 'nodebuffer' });
    const fsync = fs.fsyncSync;
    let swapped = false;
    t.mock.method(fs, 'fsyncSync', (fd: number) => {
      fsync(fd);
      if (swapped) return;
      swapped = true;
      fs.ftruncateSync(fd, 0);
      fs.writeSync(fd, other, 0, other.byteLength, 0);
    });
    const answer = await call(c, 'propose_edit', edit);
    assert.ok(swapped, 'the temp file was swapped');
    assert.equal(answer.status, 'rejected');
    assert.equal(answer.reason, 'Anulowano zapis kopii roboczej. Bajty odczytane z pliku tymczasowego różnią się od bajtów sprawdzonych przez strażników (porównano bajt po bajcie).');
    assert.equal(fs.readFileSync(c.workingPath).equals(before), true, 'the working copy did not change');
    t.mock.restoreAll();
    const anchors = (await inspect(c)).anchors.map((a) => a.visibleText);
    assert.ok(anchors.includes('UMOWA O ŚWIADCZENIE USŁUG'));
    assert.ok(anchors.some((text) => text.startsWith('Wykonawca zobowiązuje')), 'memory is back on the last good bytes');
    assert.equal((await call(c, 'propose_edit', edit)).status, 'applied');
  });
}

test('R2c folio (finding 7): a comment resolution that throws leaves the engine on the last good bytes', async (t) => {
  const c = await openCase('folio', 'recenzja-lo');
  t.after(c.cleanup);
  await c.hub.saveWorkingCopy(c.docId);
  type Reviewer = { resolveComment(id: string, o: { resolved: boolean }): boolean; getComments(): Array<{ id: number; done?: boolean; resolved?: boolean }> };
  const session = (c.hub as unknown as { sessions: Map<string, { reviewer: Reviewer }> }).sessions.get(c.docId)!;
  const reviewer = session.reviewer;
  const resolve = reviewer.resolveComment.bind(reviewer);
  reviewer.resolveComment = (id, options) => {
    resolve(id, options);
    throw new Error('awaria rozwiązywania (test)');
  };
  const thread = (await inspect(c)).comments[0];
  await assert.rejects(() => c.hub.resolveCommentThread(c.docId, thread.id, true), /awaria rozwiązywania/);
  const live = (c.hub as unknown as { sessions: Map<string, { reviewer: Reviewer; projection: { comments: Array<{ id: string; resolved?: boolean }> } }> }).sessions.get(c.docId)!;
  assert.notEqual(live.reviewer, reviewer, 'the engine was reopened from the last good bytes');
  assert.equal(live.projection.comments.find((comment) => comment.id === thread.id)?.resolved, undefined);
  const next = await call(c, 'propose_edit', { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Test.' });
  assert.equal(next.status, 'applied', next.reason);
});

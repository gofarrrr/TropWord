/**
 * R3o B5 (regression found by the full e2e run): a reply of another author that has no range markers of its own in the
 * file (genb-gen) gets Word's reply markers when the editor saves. That is not a change of the reply's anchor; an ordinary
 * body edit in the window must not be refused by the comment protection.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { protectedCommentProblemsOfPackages } from '../../src/core/comment-protection';
import { LAWYER, inspect, openCase } from './helpers';
import { windowEdit } from './window-sim';

test('R3o B5: a window body edit in genb-gen (reply without own markers) is not a comment change', async (t) => {
  const c = await openCase('folio', 'genb-gen');
  t.after(c.cleanup);
  const target = (await inspect(c)).anchors.find((a) => a.visibleText.length > 12 && !a.hasTrackedChanges)!;
  const { bytes } = await c.hub.getWorkingCopy(c.docId);
  const word = target.visibleText.split(' ').find((w) => w.length > 3)!;
  const out = await windowEdit(bytes, target.anchorId, word, `${word}X`, LAWYER);
  const problems = await protectedCommentProblemsOfPackages(await JSZip.loadAsync(bytes), await JSZip.loadAsync(out), LAWYER);
  assert.deepEqual(problems, []);
});

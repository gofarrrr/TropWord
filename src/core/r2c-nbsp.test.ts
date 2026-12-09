/**
 * R2c (finding 8a, plan A23): oldText typed with an ordinary space finds text that holds a non-breaking space.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { call, ENGINES, inspect, openCase, reopenCase } from '../../tests/acceptance/helpers';

for (const engine of ENGINES) {
  test(`R2c ${engine} (finding 8a): oldText "1 000" with a space edits "1\\u00a0000" in p_007`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const p007 = (await inspect(c)).anchors.find((a) => a.anchorId === 'p_007')!.visibleText;
    assert.ok(p007.includes('1 000'), 'the fixture holds a non-breaking space');
    const answer = await call(c, 'propose_edit', { anchorId: 'p_007', oldText: '1 000', occurrence: 1, newText: '2 000', reason: 'Test.' });
    assert.equal(answer.status, 'applied', answer.reason);
    const after = (await inspect(c)).anchors.find((a) => a.anchorId === 'p_007')!.visibleText;
    assert.ok(after.includes('kwotę 2 000'), after);
    const reopened = (await inspect(await reopenCase(c))).anchors.find((a) => a.anchorId === 'p_007')!.visibleText;
    assert.equal(reopened, after, 'the file says the same');
  });
}

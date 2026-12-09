/**
 * R4g D7 i D8 (kontrakt Trop, tylko dodane pola, bez nowej wartosci `action`):
 *  - kazdy wpis dziennika decyzji zapisany przez eksport czysty ma opcjonalne pole `context: "clean_export"`;
 *  - zwykle (bez flagi) zmiany przyjete przez eksport czysty dostaja po jednym wpisie zbiorczym na autora:
 *    `accept_all_by_author` z liczba i `changeIds`, z tym samym polem `context`;
 *  - stare pola wpisu sie nie zmieniaja, a zwykle przyjecie pojedynczej zmiany nie ma pola `context`.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { ENGINES, LAWYER, call, inspect, occurrenceOf, openCase, type Case } from './helpers';
import { confirmationOf } from './r4-helpers';

const OLD_FIELDS = ['id', 'timestamp', 'decidedBy', 'action', 'targetAuthor', 'count', 'changeIds'];

async function propose(c: Case, anchorMatch: RegExp, find: string, newText: string, reason: string): Promise<void> {
  const { anchors } = await inspect(c);
  const target = anchors.find((anchor) => anchorMatch.test(anchor.visibleText))!;
  const answer = await call(c, 'propose_edit', { anchorId: target.anchorId, ...occurrenceOf(target.visibleText, target.visibleText.indexOf(find), find.length), newText, reason });
  assert.equal(answer.status, 'applied', answer.reason);
}

for (const engine of ENGINES) {
  test(`[${engine}] R4g D7 D8 a clean export journals the flagged changes and, once per author, the ordinary ones, all with context clean_export`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await propose(c, /Strony/, 'Strony', 'Umawiające się strony, zgodnie z art. 999 k.c.,', 'Zmiana z cytatem.');
    await propose(c, /^UMOWA/, 'UMOWA', 'KONTRAKT', 'Zmiana bez cytatu.');
    const snapshot = await inspect(c) as unknown as { docRevision: number; trackedChanges: Array<{ changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }> };
    const flagged = snapshot.trackedChanges.filter((change) => change.author === 'Asystent' && change.needsVerification).map((change) => change.changeId);
    const ordinary = snapshot.trackedChanges.filter((change) => change.author === 'Asystent' && !change.needsVerification).map((change) => change.changeId);
    assert.equal(flagged.length, 1);
    assert.ok(ordinary.length >= 1, 'an ordinary change of the assistant exists');
    const before = c.hub.getDecisionLog(c.docId).length;
    await c.hub.exportForClient(c.docId, 'clean', LAWYER, confirmationOf(snapshot as never) as never);
    const entries = c.hub.getDecisionLog(c.docId).slice(before);
    assert.deepEqual(entries.map((entry) => entry.action).sort(), ['accept', 'accept_all_by_author'], 'only the existing values of action');
    for (const entry of entries) {
      assert.equal((entry as unknown as { context?: string }).context, 'clean_export', entry.action);
      for (const field of OLD_FIELDS) assert.ok(field in entry, `${entry.action}: the old field ${field} is still there`);
    }
    const summary = entries.find((entry) => entry.action === 'accept_all_by_author')!;
    assert.equal(summary.targetAuthor, 'Asystent');
    assert.equal(summary.count, ordinary.length);
    assert.deepEqual([...summary.changeIds].sort(), [...ordinary].sort());
    assert.deepEqual(entries.find((entry) => entry.action === 'accept')!.changeIds, flagged);
    const sidecar = JSON.parse(fs.readFileSync(`${c.dir}/umowa-lo.asystent.session.json`, 'utf8')) as { decisions: Array<{ action: string; context?: string }> };
    assert.ok(sidecar.decisions.filter((entry) => entry.context === 'clean_export').length >= 2, 'the field is in X.asystent.session.json');
  });

  test(`[${engine}] R4g D7 an ordinary accept of one change and a redline export have no context and no summary entry`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await propose(c, /^UMOWA/, 'UMOWA', 'KONTRAKT', 'Zmiana bez cytatu.');
    const change = (await inspect(c)).trackedChanges.find((candidate) => candidate.author === 'Asystent')!;
    const before = c.hub.getDecisionLog(c.docId).length;
    await c.hub.exportForClient(c.docId, 'redline', LAWYER);
    assert.equal(c.hub.getDecisionLog(c.docId).length, before, 'a redline export decides nothing');
    await c.hub.resolveChange(c.docId, change.changeId, 'accept');
    const entry = c.hub.getDecisionLog(c.docId).at(-1)!;
    assert.equal(entry.action, 'accept');
    assert.equal('context' in entry, false, 'an ordinary accept has no context field');
  });
}

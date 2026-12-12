import assert from 'node:assert/strict';
import test from 'node:test';
import { createDocStateGate, nextDocStateGateState, shouldApplyDocState } from './doc-state-gate';

const EPOCH = 'epoch-a';

test('first update is always applied', () => {
  assert.equal(shouldApplyDocState(null, { docId: 'd1', stateSeq: 5, hubEpoch: EPOCH }), true);
  const gate = createDocStateGate();
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 5, hubEpoch: EPOCH }), true);
  assert.deepEqual(gate.peek(), { docId: 'd1', hubEpoch: EPOCH, lastSeq: 5 });
});

test('WS then HTTP copy of the same state: HTTP duplicate is dropped', () => {
  const gate = createDocStateGate();
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 1, hubEpoch: EPOCH }), true);
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 2, hubEpoch: EPOCH }), true); // WS
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 2, hubEpoch: EPOCH }), false); // HTTP
  assert.equal(gate.peek()?.lastSeq, 2);
});

test('HTTP then WS copy of the same state: WS duplicate is dropped', () => {
  const gate = createDocStateGate();
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 3, hubEpoch: EPOCH }), true); // HTTP
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 3, hubEpoch: EPOCH }), false); // WS
});

test('stale HTTP answer after a newer WS state is dropped', () => {
  const gate = createDocStateGate();
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 4, hubEpoch: EPOCH }), true); // WS of op 1
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 5, hubEpoch: EPOCH }), true); // WS of op 2 (MCP / other tab)
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 4, hubEpoch: EPOCH }), false); // late HTTP of op 1
  assert.equal(gate.peek()?.lastSeq, 5);
});

test('setWorkMode: same docRevision but higher stateSeq is applied (no docRevision dedup)', () => {
  const gate = createDocStateGate();
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 7, hubEpoch: EPOCH }), true); // docRevision 3, review
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 8, hubEpoch: EPOCH }), true); // docRevision 3, draft
});

test('second tab / live MCP operation: every higher stateSeq is applied', () => {
  const gate = createDocStateGate();
  for (let seq = 1; seq <= 20; seq += 1) {
    assert.equal(gate.offer({ docId: 'd1', stateSeq: seq, hubEpoch: EPOCH }), true);
  }
});

test('hub restart: new hubEpoch with stateSeq reset to 1 is applied', () => {
  const gate = createDocStateGate();
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 42, hubEpoch: EPOCH }), true);
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 1, hubEpoch: 'epoch-b' }), true);
  assert.deepEqual(gate.peek(), { docId: 'd1', hubEpoch: 'epoch-b', lastSeq: 1 });
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 1, hubEpoch: 'epoch-b' }), false);
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 2, hubEpoch: 'epoch-b' }), true);
  // A late update from the old hub process is not compared with the new sequence either.
  assert.equal(shouldApplyDocState(gate.peek(), { docId: 'd1', stateSeq: 1, hubEpoch: EPOCH }), true);
});

test('missing stateSeq (legacy / untagged) is always applied and keeps the known sequence', () => {
  const gate = createDocStateGate();
  assert.equal(gate.offer({ docId: 'd1' }), true);
  assert.equal(gate.offer({ docId: 'd1' }), true);
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 3, hubEpoch: EPOCH }), true);
  assert.equal(gate.offer({ docId: 'd1', hubEpoch: EPOCH }), true);
  assert.equal(gate.peek()?.lastSeq, 3);
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 3, hubEpoch: EPOCH }), false);
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 4, hubEpoch: EPOCH }), true);
});

test('no lastSeq yet for the document: a tagged update is applied', () => {
  assert.equal(shouldApplyDocState({ docId: 'd1', hubEpoch: EPOCH }, { docId: 'd1', stateSeq: 1, hubEpoch: EPOCH }), true);
});

test('document switch resets the gate', () => {
  const gate = createDocStateGate();
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 9, hubEpoch: EPOCH }), true);
  assert.equal(gate.offer({ docId: 'd2', stateSeq: 1, hubEpoch: EPOCH }), true);
  assert.deepEqual(gate.peek(), { docId: 'd2', hubEpoch: EPOCH, lastSeq: 1 });
  // Back to d1: its sequence is compared afresh.
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 10, hubEpoch: EPOCH }), true);
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 10, hubEpoch: EPOCH }), false);
});

test('nextDocStateGateState drops the old sequence on doc switch or epoch change', () => {
  assert.deepEqual(nextDocStateGateState({ docId: 'd1', hubEpoch: EPOCH, lastSeq: 5 }, { docId: 'd2' }), { docId: 'd2', hubEpoch: undefined, lastSeq: undefined });
  assert.deepEqual(nextDocStateGateState({ docId: 'd1', hubEpoch: EPOCH, lastSeq: 5 }, { docId: 'd1', hubEpoch: 'x' }), { docId: 'd1', hubEpoch: 'x', lastSeq: undefined });
});

test('reset forgets the last stamp', () => {
  const gate = createDocStateGate();
  gate.offer({ docId: 'd1', stateSeq: 2, hubEpoch: EPOCH });
  gate.reset();
  assert.equal(gate.peek(), null);
  assert.equal(gate.offer({ docId: 'd1', stateSeq: 2, hubEpoch: EPOCH }), true);
});

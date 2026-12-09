/**
 * R3p B2 (Sol's probe on R3o): two held batches typed at two places of one unchanged paragraph. The first batch shifts
 * the text before the second; the second must still land where it was typed (mapped through the first), not be shown
 * for copying. A target whose paragraph changed before the replay is still never typed elsewhere.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { Schema } from 'prosemirror-model';
import { EditorState, TextSelection, type Transaction } from 'prosemirror-state';
import { replayHeld, targetOf, type HeldItem, type ReplayIo, type ReplayView } from './held-replay';

const schema = new Schema({ nodes: { doc: { content: 'paragraph+' }, paragraph: { attrs: { paraId: { default: null } }, content: 'text*' }, text: {} } });

function makeView(texts: string[]): ReplayView {
  const doc = schema.node('doc', null, texts.map((text, i) => schema.node('paragraph', { paraId: `P${i}` }, text ? [schema.text(text)] : [])));
  const view: ReplayView = {
    state: EditorState.create({ doc }),
    dispatch(tr: Transaction) { view.state = view.state.apply(tr); },
    focus() {},
  };
  return view;
}
const io: ReplayIo = {
  typeText: (view, text) => view.dispatch(view.state.tr.insertText(text)),
  pressKey: () => undefined,
};
const caretAt = (view: ReplayView, pos: number) => view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, pos)));

test('R3p B2: a second held batch in the same paragraph lands after the first batch shifted the text before it', () => {
  const view = makeView(['abcdef']);
  const held: HeldItem[] = [];
  caretAt(view, 2);
  held.push({ input: { text: 'X' }, at: targetOf(view) });
  caretAt(view, 6);
  held.push({ input: { text: 'Y' }, at: targetOf(view) });
  const { lost, refused } = replayHeld(view, held, io);
  assert.deepEqual(lost, []);
  assert.equal(refused, 0);
  assert.equal(view.state.doc.textContent, 'aXbcdeYf');
});

test('R3p B2: a later batch before the first one, and one in another paragraph, land too', () => {
  const view = makeView(['abcdef', 'ghij']);
  const held: HeldItem[] = [];
  caretAt(view, 5);
  held.push({ input: { text: 'X' }, at: targetOf(view) });
  caretAt(view, 2);
  held.push({ input: { text: 'Y' }, at: targetOf(view) });
  caretAt(view, 10);
  held.push({ input: { text: 'Z' }, at: targetOf(view) });
  const { lost } = replayHeld(view, held, io);
  assert.deepEqual(lost, []);
  assert.equal(view.state.doc.child(0).textContent, 'aYbcdXef');
  assert.equal(view.state.doc.child(1).textContent, 'gZhij');
});

test('R3p B2: a batch whose paragraph changed before the replay is not typed anywhere (shown for copying)', () => {
  const view = makeView(['abcdef']);
  caretAt(view, 3);
  const held: HeldItem[] = [{ input: { text: 'X' }, at: targetOf(view) }];
  view.dispatch(view.state.tr.insertText('Q', 1)); // the assistant's change, installed before the replay
  const { lost } = replayHeld(view, held, io);
  assert.deepEqual(lost, ['X']);
  assert.equal(view.state.doc.textContent, 'Qabcdef');
});

test('R3p B2: a batch inside the text the first batch replaced is not typed', () => {
  const view = makeView(['abcdef']);
  const held: HeldItem[] = [];
  view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 2, 5)));
  held.push({ input: { text: 'X' }, at: targetOf(view) });
  caretAt(view, 4);
  held.push({ input: { text: 'Y' }, at: targetOf(view) });
  const { lost } = replayHeld(view, held, io);
  assert.deepEqual(lost, ['Y']);
  assert.equal(view.state.doc.textContent, 'aXef');
});

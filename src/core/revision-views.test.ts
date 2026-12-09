/**
 * R2g: the decision post-condition names what it compared: R, A, or the other pending revisions.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { decisionMismatch, documentSegments, proposalMismatch, viewA, viewR } from './revision-views';

const doc = (body: string) => `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`;
const ins = (id: number, text: string, author = 'Asystent') => `<w:ins w:id="${id}" w:author="${author}"><w:r><w:t>${text}</w:t></w:r></w:ins>`;
const del = (id: number, text: string, author = 'Asystent') => `<w:del w:id="${id}" w:author="${author}"><w:r><w:delText>${text}</w:delText></w:r></w:del>`;
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

// "Żetony kotkot." with both "kot" proposed as "pies": left = del 1 + ins 2, right = del 3 + ins 4.
const before = doc(`<w:p>${run('Żetony ')}${del(1, 'kot')}${ins(2, 'pies')}${del(3, 'kot')}${ins(4, 'pies')}${run('.')}</w:p>`);

test('R2g views: R keeps deleted text without insertions, A the other way round, a paragraph mark is "\\n"', () => {
  const segments = documentSegments(before);
  assert.equal(viewR(segments), 'Żetony kotkot.\n');
  assert.equal(viewA(segments), 'Żetony piespies.\n');
  const marked = doc(`<w:p><w:pPr><w:rPr><w:ins w:id="9" w:author="Asystent"/></w:rPr></w:pPr>${ins(8, 'Nowy')}</w:p><w:p>${run('Stary')}</w:p>`);
  assert.equal(viewR(documentSegments(marked)), 'Stary\n');
  assert.equal(viewA(documentSegments(marked)), 'Nowy\nStary\n');
});

test('R2g views: accepting exactly the left proposal is accepted by the post-condition', () => {
  const after = doc(`<w:p>${run('Żetony pies')}${del(3, 'kot')}${ins(4, 'pies')}${run('.')}</w:p>`);
  assert.equal(decisionMismatch(before, after, new Set([1, 2]), 'accept'), null);
});

test('R2g views: accepting the right proposal instead of the left one changes R → "R"', () => {
  const after = doc(`<w:p>${run('Żetony ')}${del(1, 'kot')}${ins(2, 'pies')}${run('pies.')}</w:p>`);
  assert.equal(decisionMismatch(before, after, new Set([1, 2]), 'accept'), 'R');
});

test('R2g views: an acceptance that also drops another insertion changes A → "A"', () => {
  const after = doc(`<w:p>${run('Żetony pies')}${del(3, 'kot')}${run('.')}</w:p>`);
  assert.equal(decisionMismatch(before, after, new Set([1, 2]), 'accept'), 'A');
});

test('R2g views: the other revisions changed author (same R and A) → "others"', () => {
  const after = doc(`<w:p>${run('Żetony pies')}${del(3, 'kot', 'Ktoś')}${ins(4, 'pies')}${run('.')}</w:p>`);
  assert.equal(decisionMismatch(before, after, new Set([1, 2]), 'accept'), 'others');
});

test('R2g views: a proposal that merges an existing deletion into its own is found (the changed revision)', () => {
  const start = doc(`<w:p>${run('Żetony czekają w ')}${del(1, 'kasetce')}${ins(2, 'XYZ')}${run('.')}</w:p>`);
  const merged = doc(`<w:p>${run('Żetony czekają')}${del(5, ' w kasetce')}${ins(2, 'XYZ')}${run('.')}</w:p>`);
  const changed = proposalMismatch(start, merged);
  assert.ok(changed && changed !== 'R');
  assert.equal(changed.text, 'kasetce');
  const separate = doc(`<w:p>${run('Żetony czekają')}${del(5, ' w ')}${del(1, 'kasetce')}${ins(2, 'XYZ')}${run('.')}</w:p>`);
  assert.equal(proposalMismatch(start, separate), null);
});

test('R2h views (finding 3): rejecting the outer of two nested insertions removes the inner one too', () => {
  const nested = doc(`<w:p>${run('Pay ')}<w:ins w:id="1" w:author="Alice">${run('the ')}${ins(2, 'full ', 'Alice')}${run('amount ')}</w:ins>${run('today.')}</w:p>`);
  const after = doc(`<w:p>${run('Pay today.')}</w:p>`);
  assert.equal(decisionMismatch(nested, after, new Set([1]), 'reject'), null);
  assert.equal(decisionMismatch(nested, after, new Set([1, 2]), 'reject'), null);
  const kept = doc(`<w:p>${run('Pay ')}${ins(2, 'full ', 'Alice')}${run('today.')}</w:p>`);
  assert.equal(decisionMismatch(nested, kept, new Set([1]), 'reject'), 'A');
});

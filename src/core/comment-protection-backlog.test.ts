/**
 * R3p backlog (Sol's re-check of R3o, triaged by the coordinator): known limits of the comment protection that only
 * hand-crafted bytes reach (the window never produces them). Todo tests that state the wanted behaviour; see
 * docs/review/runda-r3n.md, section R3p.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { protectedCommentProblems } from './comment-protection';

const LAWYER = 'r.pr. Jan Kowalski';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const run = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const start = (id: number) => `<w:commentRangeStart w:id="${id}"/>`;
const end = (id: number) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const anchor = (id: number, s: string) => start(id) + run(s) + end(id);
const doc = (body: string) => `<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body><w:p w14:paraId="A1000001">${body}</w:p><w:sectPr/></w:body></w:document>`;
const comments = (items: Array<[number, string, string, string]>) => `<w:comments xmlns:w="${W}" xmlns:w14="${W14}">${items.map(([id, pid, author, body]) =>
  `<w:comment w:id="${id}" w:author="${author}" w:date="2026-12-04T10:00:00Z"><w:p w14:paraId="${pid}">${run(body)}</w:p></w:comment>`).join('')}</w:comments>`;
const ext = (child: string, parent: string) => `<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="${child}" w15:paraIdParent="${parent}"/></w15:commentsEx>`;
const TODO = { todo: 'R3p backlog: needs hand-crafted XML; the window never produces it' };

test('R3p backlog: a protected comment moved to other text inside the same assistant insertion is a change', TODO, () => {
  const c = comments([[0, 'B1000001', 'Asystent', 'Protected comment']]);
  const ins = (inside: string) => `<w:ins w:id="40" w:author="Asystent">${inside}</w:ins>`;
  const before = { comments: c, extended: '', document: doc(ins(anchor(0, 'Alpha') + run('Beta'))) };
  const after = { ...before, document: doc(ins(run('Alpha') + anchor(0, 'Beta'))) };
  assert.notDeepEqual(protectedCommentProblems(before, after, LAWYER), []);
});

// Listed as backlog by the coordinator; the R3p-B5b anchor (occurrence of the range text) already catches it.
test('R3p: stripping a reply\'s own markers so it inherits another occurrence of the parent phrase is a change', () => {
  const c = comments([[0, '30000001', LAWYER, 'Parent'], [2, '30000003', 'Asystent', 'Protected reply']]);
  const extended = ext('30000003', '30000001');
  const before = { comments: c, extended, document: doc(anchor(0, 'identical phrase') + run(' then ') + anchor(2, 'identical phrase')) };
  const after = { ...before, document: doc(anchor(0, 'identical phrase') + run(' then ') + run('identical phrase')) };
  assert.notDeepEqual(protectedCommentProblems(before, after, LAWYER), []);
});

test('R3p backlog: a protected reply moved between two coextensive lawyer threads is a change (hub side)', TODO, () => {
  const c = comments([[0, 'B1000001', LAWYER, 'Parent 1'], [1, 'B1000002', LAWYER, 'Parent 2'], [2, 'B1000003', 'Asystent', 'Protected reply']]);
  const body = doc(start(0) + start(1) + run('common anchor') + end(1) + end(0));
  const before = { comments: c, extended: ext('B1000003', 'B1000001'), document: body };
  const after = { ...before, extended: ext('B1000003', 'B1000002') };
  assert.notDeepEqual(protectedCommentProblems(before, after, LAWYER), []);
});

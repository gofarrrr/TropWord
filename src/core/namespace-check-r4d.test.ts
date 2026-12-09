import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { assertCanonicalNamespaces, namespaceBindingMessage, namespaceBindingProblems } from './namespace-check';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const DC = 'http://purl.org/dc/elements/1.1/';

test('R4d a prefix with a non-ASCII letter is a prefix too (XML NCName): a known namespace under it is a problem', () => {
  const unicode = `<ż:creator xmlns:ż="${DC}">Asystent</ż:creator>`;
  assert.deepEqual(namespaceBindingProblems('docProps/core.xml', unicode).map((problem) => [problem.prefix, problem.expected, problem.kind]), [['ż', ['dc'], 'other-prefix']]);
  const greek = `<ω:ins xmlns:ω="${W}" ω:id="1" ω:author="Asystent"/>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', greek).map((problem) => [problem.prefix, problem.expected]), [['ω', ['w']]]);
});

test('R4d the default namespace bound to a known URI is a problem, on the root and on an inner element', () => {
  const root = `<document xmlns="${W}"><body/></document>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', root).map((problem) => [problem.prefix, problem.kind]), [['', 'other-prefix']]);
  const inner = `<w:document xmlns:w="${W}"><w:body><w:p><ins xmlns="${W}" w:id="1" w:author="Asystent"/></w:p></w:body></w:document>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', inner).map((problem) => [problem.prefix, problem.expected]), [['', ['w']]]);
});

test('R4d a declaration on an inner element counts, also when it is the only one in the part', () => {
  const inner = `<w:document xmlns:w="${W}"><w:body><w:p><x:creator xmlns:x="${DC}">Asystent</x:creator></w:p></w:body></w:document>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', inner).map((problem) => [problem.prefix, problem.expected]), [['x', ['dc']]]);
});

test('R4d a part that is not well-formed XML is refused: it cannot be checked, so it is not let through', async () => {
  const problems = namespaceBindingProblems('word/broken.xml', '<a><b></a>');
  assert.equal(problems.length, 1);
  assert.equal(problems[0].kind, 'unreadable');
  assert.equal(namespaceBindingMessage(problems), 'Część word/broken.xml zawiera niepoprawny składniowo XML.');
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body/></w:document>`);
  zip.file('word/broken.xml', '<a><b></a>');
  await assert.rejects(assertCanonicalNamespaces(await zip.generateAsync({ type: 'uint8array' })), /Część word\/broken\.xml zawiera niepoprawny składniowo XML\.$/);
});

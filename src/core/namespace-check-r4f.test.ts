import test from 'node:test';
import assert from 'node:assert/strict';
import { namespaceBindingProblems } from './namespace-check';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const DC = 'http://purl.org/dc/elements/1.1/';
const CP = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const EP = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';

test('R4f a namespace the export never reads by prefix may have any prefix (extended properties `ap`, wp14)', () => {
  const app = `<ap:Properties xmlns:ap="${EP}"><ap:Application>Google Docs</ap:Application></ap:Properties>`;
  assert.deepEqual(namespaceBindingProblems('docProps/app.xml', app), []);
  const document = `<w:document xmlns:w="${W}" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"><w:body/></w:document>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', document), []);
});

test('R4f the core-properties namespace as the default one is fine: the export reads lastModifiedBy by its local name there', () => {
  const core = `<coreProperties xmlns="${CP}" xmlns:dc="${DC}"><dc:creator>Jan</dc:creator><lastModifiedBy>Jan</lastModifiedBy></coreProperties>`;
  assert.deepEqual(namespaceBindingProblems('docProps/core.xml', core), []);
});

test('R4f an alias that is only declared is harmless; the same alias used on an element or an attribute is a problem', () => {
  const unused = `<w:document xmlns:w="${W}" xmlns:x="${DC}" xmlns:y="${W}"><w:body/></w:document>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', unused), []);
  const used = `<w:document xmlns:w="${W}" xmlns:x="${DC}"><x:creator>Asystent</x:creator></w:document>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', used).map((problem) => [problem.prefix, problem.expected]), [['x', ['dc']]]);
  const attribute = `<w:p xmlns:w="${W}" xmlns:y="${W}" y:rsidR="1"/>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', attribute).map((problem) => [problem.prefix, problem.expected]), [['y', ['w']]]);
});

test('R4f the unprefixed default namespace counts as a prefix of the element that uses it', () => {
  const inner = `<w:document xmlns:w="${W}"><w:body><w:p><ins xmlns="${W}" w:id="1"/></w:p></w:body></w:document>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', inner).map((problem) => [problem.prefix, problem.expected]), [['', ['w']]]);
});

test('R4f a canonical prefix used for another namespace is a problem, declared and unused it is not', () => {
  assert.deepEqual(namespaceBindingProblems('word/document.xml', '<w:p xmlns:w="urn:example:other"/>').map((problem) => problem.kind), ['prefix-for-other-namespace']);
  assert.deepEqual(namespaceBindingProblems('word/document.xml', `<a xmlns:w="urn:example:other"/>`), []);
});

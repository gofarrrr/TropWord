import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { assertCanonicalNamespaces, namespaceBindingMessage, namespaceBindingProblems } from './namespace-check';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const DC = 'http://purl.org/dc/elements/1.1/';

test('R4c canonical bindings of the known namespaces are not a problem (w, w14, w15, w16cid, w16cex, dc, dcterms, cp, r, mc, default extended-properties)', () => {
  const xml = `<w:document xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="${W15}" ` +
    'xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid" xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15"><w:body/></w:document>';
  assert.deepEqual(namespaceBindingProblems('word/document.xml', xml), []);
  const core = `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="${DC}" xmlns:dcterms="http://purl.org/dc/terms/"><dc:creator>A</dc:creator></cp:coreProperties>`;
  assert.deepEqual(namespaceBindingProblems('docProps/core.xml', core), []);
  const app = '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Word</Application></Properties>';
  assert.deepEqual(namespaceBindingProblems('docProps/app.xml', app), []);
  assert.deepEqual(namespaceBindingProblems('word/theme/theme1.xml', '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'), [], 'an unknown namespace is not our business');
});

test('R4c a known namespace under another prefix is a problem, whatever the element it sits on', () => {
  const xml = `<x:creator xmlns:x="${DC}">Asystent</x:creator>`;
  assert.deepEqual(namespaceBindingProblems('docProps/core.xml', xml), [
    { part: 'docProps/core.xml', prefix: 'x', uri: DC, expected: ['dc'], kind: 'other-prefix' },
  ]);
  const onAttribute = `<w:comment xmlns:w="${W}" xmlns:x="${W15}" w:id="1" w:author="Asystent" x:author="Obcy"/>`;
  assert.deepEqual(namespaceBindingProblems('word/comments.xml', onAttribute).map((problem) => [problem.prefix, problem.expected]), [['x', ['w15']]]);
});

test('R4c the URI is compared after the XML entities are decoded', () => {
  const xml = '<p:person xmlns:p="http://schemas.microsoft.com/office/word/2012/&#119;ordml" p:author="Asystent"/>';
  assert.deepEqual(namespaceBindingProblems('word/people.xml', xml).map((problem) => [problem.prefix, problem.uri, problem.kind]), [['p', W15, 'other-prefix']]);
});

test('R4c a canonical prefix bound to another namespace, and a known namespace as the default one, are problems too', () => {
  const rebound = '<w:p xmlns:w="urn:example:other"/>';
  assert.deepEqual(namespaceBindingProblems('word/document.xml', rebound), [
    { part: 'word/document.xml', prefix: 'w', uri: 'urn:example:other', expected: [W], kind: 'prefix-for-other-namespace' },
  ]);
  const byDefault = `<document xmlns="${W}"><body/></document>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', byDefault).map((problem) => [problem.prefix, problem.expected, problem.kind]), [['', ['w'], 'other-prefix']]);
});

test('R4c text that looks like a declaration is not a declaration', () => {
  const xml = `<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>xmlns:x="${DC}"</w:t></w:r></w:p></w:body></w:document>`;
  assert.deepEqual(namespaceBindingProblems('word/document.xml', xml), []);
});

test('R4c the sentence names the part, the namespace and both prefixes; many findings are counted, three are named', () => {
  const one = namespaceBindingProblems('docProps/core.xml', `<x:creator xmlns:x="${DC}">A</x:creator>`);
  assert.equal(
    namespaceBindingMessage(one),
    'Eksport zablokowany. W części pakietu docProps/core.xml przestrzeń nazw „http://purl.org/dc/elements/1.1/” jest przypisana do prefiksu „x” zamiast „dc”. ' +
    'TropWord sprawdza tożsamość autora tylko w plikach z typowymi prefiksami Worda, LibreOffice i Google Docs, więc nie wyeksportuje tego pliku. Zapisz dokument w Wordzie lub LibreOffice i spróbuj ponownie.',
  );
  const rebound = namespaceBindingProblems('word/document.xml', '<w:p xmlns:w="urn:example:other"/>');
  assert.match(namespaceBindingMessage(rebound), /prefiks „w” jest przypisany do innej przestrzeni nazw \(„urn:example:other”\) niż zwykle \(„http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main”\)\./);
  const many = Array.from({ length: 5 }, (_, index) => namespaceBindingProblems(`word/part${index}.xml`, `<x:a xmlns:x="${DC}"/>`)[0]);
  const sentence = namespaceBindingMessage(many);
  assert.equal((sentence.match(/W części pakietu/g) ?? []).length, 3);
  assert.match(sentence, /Liczba dalszych miejsc: 2\./);
});

test('R4c the check reads every XML part of the package and refuses with the sentence', async () => {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body/></w:document>`);
  zip.file('docProps/core.xml', `<x:creator xmlns:x="${DC}">Asystent</x:creator>`);
  await assert.rejects(assertCanonicalNamespaces(await zip.generateAsync({ type: 'uint8array' })), /W części pakietu docProps\/core\.xml przestrzeń nazw „http:\/\/purl\.org\/dc\/elements\/1\.1\/” jest przypisana do prefiksu „x” zamiast „dc”/);
  const fine = new JSZip();
  fine.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body/></w:document>`);
  await assertCanonicalNamespaces(await fine.generateAsync({ type: 'uint8array' }));
});

/**
 * R7a-B1: the scope guard ignores the VALUE of dcterms:modified in docProps/core.xml (folio writes the time of the save there).
 * It must ignore exactly that: the text of the element in the Dublin Core terms namespace that is a child of the
 * coreProperties root. A lookalike (inside CDATA, another namespace, deeper in the tree) is a real change of the part.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { describeScopeViolation } from './scope-guard';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const CP = 'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"';
const core = (inner: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties ${CP}>${inner}</cp:coreProperties>`;

async function pkg(coreXml: string | Uint8Array): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${W}><w:body><w:p><w:r><w:t>Alfa</w:t></w:r></w:p></w:body></w:document>`);
  zip.file('docProps/core.xml', coreXml);
  return zip.generateAsync({ type: 'uint8array' });
}
const check = async (before: string | Uint8Array, after: string | Uint8Array, repack: boolean) =>
  describeScopeViolation(await pkg(before), await pkg(after), { parts: [], paragraphs: new Set(), repack });

const stamp = (value: string) => `<dcterms:modified xsi:type="dcterms:W3CDTF">${value}</dcterms:modified>`;

for (const repack of [false, true]) {
  const mode = repack ? 'repack' : 'selective save';
  test(`R7a-B1 [${mode}] the time of dcterms:modified may change, nothing else of core.xml may`, async () => {
    const title = '<dc:title>Wzór</dc:title>';
    assert.equal(await check(core(title + stamp('2020-01-01T10:00:00Z')), core(title + stamp('2026-12-05T20:15:00Z')), repack), null);
    assert.notEqual(await check(core(title + stamp('2020-01-01T10:00:00Z')), core('<dc:title>Inny</dc:title>' + stamp('2026-12-05T20:15:00Z')), repack), null);
  });

  test(`R7a-B1 [${mode}] a lookalike inside CDATA is text of another element: changing it is refused`, async () => {
    const title = (word: string) => `<dc:title><![CDATA[<fake:modified>${word}</fake:modified>]]></dc:title>`;
    assert.notEqual(await check(core(title('Signed') + stamp('2020-01-01T10:00:00Z')), core(title('Unsigned') + stamp('2020-01-01T10:00:00Z')), repack), null);
  });

  test(`R7a-B1 [${mode}] a "modified" element of another namespace is not the time of the save`, async () => {
    const other = (word: string) => `<x:modified xmlns:x="urn:example:other">${word}</x:modified>`;
    assert.notEqual(await check(core(other('Signed') + stamp('2020-01-01T10:00:00Z')), core(other('Unsigned') + stamp('2020-01-01T10:00:00Z')), repack), null);
    // the Dublin Core elements namespace has no "modified": same local name, other namespace
    const elements = (word: string) => `<dc:modified>${word}</dc:modified>`;
    assert.notEqual(await check(core(elements('Signed')), core(elements('Unsigned')), repack), null);
  });

  test(`R7a-B1 [${mode}] dcterms:modified deeper in the tree is not the property of the root`, async () => {
    const deep = (word: string) => `<cp:keywords><dcterms:modified>${word}</dcterms:modified></cp:keywords>`;
    assert.notEqual(await check(core(deep('Signed')), core(deep('Unsigned')), repack), null);
  });

  test(`R7a-B1 [${mode}] the element may use any prefix bound to the namespace, and its attributes are still compared`, async () => {
    const own = (prefix: string, value: string) => `<${prefix}:modified xmlns:${prefix}="http://purl.org/dc/terms/">${value}</${prefix}:modified>`;
    assert.equal(await check(core(own('t', '2020-01-01T10:00:00Z')), core(own('t', '2026-12-05T20:15:00Z')), repack), null);
    const typed = (type: string) => `<dcterms:modified xsi:type="${type}">2020-01-01T10:00:00Z</dcterms:modified>`;
    assert.notEqual(await check(core(typed('dcterms:W3CDTF')), core(typed('dcterms:Other')), repack), null);
  });

  test(`R7a-B1 [${mode}] a core.xml in UTF-16 is read as it is declared`, async () => {
    const utf16 = (xml: string) => Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(xml.replace('UTF-8', 'UTF-16'), 'utf16le')]);
    const title = (word: string) => `<dc:title>${word}</dc:title>`;
    assert.equal(await check(utf16(core(title('Alfa') + stamp('2020-01-01T10:00:00Z'))), utf16(core(title('Alfa') + stamp('2026-12-05T20:15:00Z'))), repack), null);
    assert.notEqual(await check(utf16(core(title('Alfa') + stamp('2020-01-01T10:00:00Z'))), utf16(core(title('Beta') + stamp('2026-12-05T20:15:00Z'))), repack), null);
  });

  test(`R7a-B1 [${mode}] characters outside the BMP and a comment before the element do not shift what is blanked`, async () => {
    const lead = '<!-- 𝒜 -->' + '<dc:title>Zażółć 😀 gęślą</dc:title><dc:creator><![CDATA[<a>😀</a>]]></dc:creator>';
    assert.equal(await check(core(lead + stamp('2020-01-01T10:00:00Z')), core(lead + stamp('2026-12-05T20:15:00Z')), repack), null);
    assert.notEqual(await check(core(lead + stamp('2020-01-01T10:00:00Z')), core(lead.replace('gęślą', 'gęśli') + stamp('2026-12-05T20:15:00Z')), repack), null);
  });
}

test('R7a-C1 [repack] whitespace between the elements of core.xml is layout: a re-indented part with a new dcterms:modified is not a change', async () => {
  const compact = core('<dc:title>Wzór</dc:title>' + stamp('2020-01-01T10:00:00Z'));
  const indented = core('\n  <dc:title>Wzór</dc:title>\n  ' + stamp('2026-12-05T20:15:00Z') + '\n');
  assert.equal(await check(compact, indented, true), null);
  // the text of an element is still content, indented or not
  assert.notEqual(await check(compact, core('\n  <dc:title>Inny</dc:title>\n  ' + stamp('2026-12-05T20:15:00Z') + '\n'), true), null);
});

test('R7a-C1 [selective save] only the TEXT of dcterms:modified is blanked: a comment or instruction inside it is still compared', async () => {
  const withNode = (node: string) => core(`<dc:title>Wzór</dc:title><dcterms:modified xsi:type="dcterms:W3CDTF">${node}2020-01-01T10:00:00Z</dcterms:modified>`);
  assert.notEqual(await check(withNode('<!-- podpisano -->'), withNode(''), false), null, 'a deleted XML comment inside the element');
  assert.notEqual(await check(withNode(''), withNode('<?pi dane?>'), false), null, 'an added processing instruction inside the element');
  assert.equal(await check(withNode('<!-- podpisano -->'), withNode('<!-- podpisano -->'), false), null, 'the same node is no change');
  // the value itself, in any spelling of a text node, is blanked
  const cdata = core('<dc:title>Wzór</dc:title><dcterms:modified xsi:type="dcterms:W3CDTF"><![CDATA[2020-01-01T10:00:00Z]]></dcterms:modified>');
  assert.equal(await check(cdata, withNode(''), false), null, 'CDATA against plain text');
});

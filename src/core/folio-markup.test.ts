import test from 'node:test';
import assert from 'node:assert/strict';
import { SaxesParser } from 'saxes';
import { stripFolioMarkup } from './folio-markup';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const HISTORY = 'urn:stella:folio:review-history:1';
const SECTION = 'urn:stella:folio:section-reference-history:1';

function wellFormed(xml: string): void {
  new SaxesParser({ xmlns: true }).write(xml).close();
}

test('R4 the folio attributes, their declaration and the Ignorable token go; the rest stays byte for byte', () => {
  const xml = `<w:document ${W} ${MC} mc:Ignorable="w14"><w:body><w:p mc:Ignorable="folio" xmlns:folio="${HISTORY}">` +
    `<w:del w:id="1" w:author="Asystent" folio:resolutionJoins="{&quot;version&quot;:2}"><w:r><w:delText>a</w:delText></w:r></w:del>` +
    `<w:ins w:id="2" w:author="Asystent" folio:review="x" folio:kept="1"><w:r><w:t>b</w:t></w:r></w:ins></w:p></w:body></w:document>`;
  const { xml: out, removed } = stripFolioMarkup(xml);
  assert.equal(out, `<w:document ${W} ${MC} mc:Ignorable="w14"><w:body><w:p>` +
    `<w:del w:id="1" w:author="Asystent"><w:r><w:delText>a</w:delText></w:r></w:del>` +
    `<w:ins w:id="2" w:author="Asystent"><w:r><w:t>b</w:t></w:r></w:ins></w:p></w:body></w:document>`);
  assert.equal(removed, 5, 'the Ignorable token, the declaration and three attributes');
  wellFormed(out);
});

test('R4 the prefix is read from the declaration, and only the folio token leaves a shared Ignorable list', () => {
  const xml = `<w:document ${W} ${MC} xmlns:fx="${HISTORY}" mc:Ignorable="w14 fx wp14"><w:body><w:p><w:ins w:id="1" fx:kept="1" w:author="a"><w:r><w:t>b</w:t></w:r></w:ins></w:p></w:body></w:document>`;
  const { xml: out } = stripFolioMarkup(xml);
  assert.equal(out, `<w:document ${W} ${MC} mc:Ignorable="w14 wp14"><w:body><w:p><w:ins w:id="1" w:author="a"><w:r><w:t>b</w:t></w:r></w:ins></w:p></w:body></w:document>`);
  assert.equal(out.includes('urn:stella:folio'), false);
  wellFormed(out);
});

test('R4 a folio element (section reference history) is removed with its content', () => {
  const xml = `<w:sectPr ${W}><w:sectPrChange w:id="3" w:author="Asystent"><frh:previousReferences xmlns:frh="${SECTION}" ${MC} mc:Ignorable="frh" mc:PreserveElements="frh:previousReferences"><w:headerReference w:type="default" xmlns:r="urn:r" r:id="rId1"/></frh:previousReferences><w:pgSz w:w="1"/></w:sectPrChange></w:sectPr>`;
  const { xml: out } = stripFolioMarkup(xml);
  assert.equal(out, `<w:sectPr ${W}><w:sectPrChange w:id="3" w:author="Asystent"><w:pgSz w:w="1"/></w:sectPrChange></w:sectPr>`);
  wellFormed(out);
});

test('R4 a part without folio markup is returned unchanged (same string), and so is a prefix bound to another namespace', () => {
  const plain = `<w:document ${W}><w:body><w:p w14:paraId="1"/></w:body></w:document>`;
  assert.equal(stripFolioMarkup(plain).xml, plain);
  assert.equal(stripFolioMarkup(plain).removed, 0);
  const other = `<w:document ${W} xmlns:folio="urn:other:ns"><w:body><w:p folio:x="1"/></w:body></w:document>`;
  assert.equal(stripFolioMarkup(other).xml, other, 'a prefix called folio that is not bound to a folio namespace is not folio markup');
});

test('R4b the namespace URI is compared after the XML entities are decoded: an encoded folio URI is still folio', () => {
  const encoded = 'urn:stella:&#102;olio:review-history:1';
  const xml = `<Properties xmlns="urn:app" xmlns:folio="${encoded}"><Application folio:resolutionJoins="{}">LexDocx</Application></Properties>`;
  const { xml: out, removed } = stripFolioMarkup(xml);
  assert.equal(out, '<Properties xmlns="urn:app"><Application>LexDocx</Application></Properties>');
  assert.equal(removed, 2, 'the declaration and the attribute');
  wellFormed(out);
  const hex = stripFolioMarkup('<a xmlns:f="urn:stella:&#x66;olio:section-reference-history:1"><f:previousReferences/><b/></a>');
  assert.equal(hex.xml, '<a><b/></a>');
});

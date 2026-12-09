/**
 * R7a-B3 and R7a-B4: the canonical identity of a foreign element (the folio engine compares foreign changes and comments
 * canonically, because folio rewrites attribute order and run properties). The identity keeps the text of EVERY element
 * (a DrawingML a:t inside a comment is content), resolves prefixes and the default namespace with the bindings in scope at
 * the element's place (root and every ancestor), and ignores the character style of the comment mark only when the run
 * holds nothing but w:annotationRef.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { canonicalForeignXmlIn, collectForeignElements, describeForeignInvariantViolation } from './foreign-invariant';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const OWN = new Set(['Asystent']);
const AUTHOR = 'w:author="Jan Kowalski" w:date="2026-01-01T00:00:00Z"';

const violation = (before: string, after: string, part = 'word/comments.xml'): string | null =>
  describeForeignInvariantViolation(
    collectForeignElements(new Map([[part, before]]), OWN),
    collectForeignElements(new Map([[part, after]]), OWN),
    [],
    { canonical: true },
  );

const comments = (root: string, comment: string) => `<?xml version="1.0"?><w:comments ${W} ${root}>${comment}</w:comments>`;

test('R7a-B3 the text of a DrawingML element inside a foreign comment is part of its identity', () => {
  const root = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
  const drawing = (text: string) =>
    `<w:comment w:id="0" ${AUTHOR}><w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><a:t>${text}</a:t></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:comment>`;
  assert.equal(violation(comments(root, drawing('Signed')), comments(root, drawing('Signed'))), null);
  assert.notEqual(violation(comments(root, drawing('Signed')), comments(root, drawing('Unsigned'))), null);
  // the same through CDATA is the same text
  assert.equal(violation(comments(root, drawing('Signed')), comments(root, drawing('<![CDATA[Signed]]>'))), null);
});

test('R7a-B3 the text of an element of an unknown namespace is part of the identity too', () => {
  const root = 'xmlns:x="urn:example:extension"';
  const comment = (text: string) => `<w:comment w:id="0" ${AUTHOR}><w:p><w:r><x:note>${text}</x:note></w:r></w:p></w:comment>`;
  assert.notEqual(violation(comments(root, comment('Signed')), comments(root, comment('Unsigned'))), null);
});

test('R7a-B3 folio\'s harmless rewrite (attribute order, an empty rPr, a run split) is still the same comment', () => {
  const root = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  const before = comments(root, `<w:comment w:id="0" ${AUTHOR}><w:p><w:r><w:drawing><a:t>X</a:t></w:drawing></w:r><w:r><w:t>Uwaga</w:t></w:r></w:p></w:comment>`);
  const after = comments(root, '<w:comment w:date="2026-01-01T00:00:00Z" w:author="Jan Kowalski" w:id="0"><w:p><w:r><w:rPr/><w:drawing><a:t>X</a:t></w:drawing></w:r><w:r><w:t>Uwaga</w:t></w:r></w:p></w:comment>');
  assert.equal(violation(before, after), null);
});

test('R7a-B3 a prefix bound on an ancestor of the element means what that binding says: another URI is another element', () => {
  const doc = (uri: string) =>
    `<?xml version="1.0"?><w:document ${W}><w:body><w:sdt xmlns:x="${uri}"><w:sdtContent><w:p><w:ins w:id="1" ${AUTHOR}><w:r><x:mark/></w:r></w:ins></w:p></w:sdtContent></w:sdt></w:body></w:document>`;
  assert.equal(violation(doc('urn:one'), doc('urn:one'), 'word/document.xml'), null);
  assert.notEqual(violation(doc('urn:one'), doc('urn:two'), 'word/document.xml'), null);
});

test('R7a-B3 the default namespace in scope at the element\'s place is part of its meaning', () => {
  const doc = (uri: string) =>
    `<?xml version="1.0"?><w:document ${W}><w:body><w:sdt xmlns="${uri}"><w:sdtContent><w:p><w:ins w:id="1" ${AUTHOR}><w:r><mark/></w:r></w:ins></w:p></w:sdtContent></w:sdt></w:body></w:document>`;
  assert.equal(violation(doc('urn:one'), doc('urn:one'), 'word/document.xml'), null);
  assert.notEqual(violation(doc('urn:one'), doc('urn:two'), 'word/document.xml'), null);
  // and one declared on the root of the part, with the element nested deeper
  const rooted = (uri: string) => `<?xml version="1.0"?><w:document ${W} xmlns="${uri}"><w:body><w:p><w:ins w:id="1" ${AUTHOR}><w:r><mark/></w:r></w:ins></w:p></w:body></w:document>`;
  assert.notEqual(violation(rooted('urn:one'), rooted('urn:two'), 'word/document.xml'), null);
});

const mark = (inner: string) => `<w:comment w:id="0" ${AUTHOR}><w:p><w:r>${inner}</w:r></w:p></w:comment>`;

test('R7a-B4 the style of a run that holds nothing but annotationRef is not part of the identity', () => {
  const styled = (style: string) => comments('', mark(`<w:rPr><w:rStyle w:val="${style}"/></w:rPr><w:annotationRef/>`));
  assert.equal(violation(styled('a5'), styled('CommentReference')), null);
  assert.equal(violation(styled('Odwoaniedokomentarza'), comments('', mark('<w:annotationRef/>'))), null);
  // a prefix other than w for the Word namespace, and attributes the canonical form ignores, change nothing
  const spelled = '<q:comment q:id="0" q:author="Jan Kowalski" q:date="2026-01-01T00:00:00Z"><q:p><q:r q:rsidR="00AB12CD"><q:rPr><q:rStyle q:val="a5"/></q:rPr><q:annotationRef/></q:r></q:p></q:comment>';
  const plain = `<w:comment w:id="0" ${AUTHOR}><w:p><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r></w:p></w:comment>`;
  assert.equal(canonicalForeignXmlIn(spelled, 'xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'), canonicalForeignXmlIn(plain));
});

test('R7a-B4 a run that holds annotationRef AND other content keeps its style in the identity', () => {
  const run = (style: string) => comments('', mark(`<w:rPr><w:rStyle w:val="${style}"/></w:rPr><w:annotationRef/><w:t>Treść</w:t>`));
  assert.equal(violation(run('a5'), run('a5')), null);
  assert.notEqual(violation(run('a5'), run('CommentReference')), null);
  // any other property of the mark is still a different mark (R2b nit 8)
  const coloured = comments('', mark('<w:rPr><w:color w:val="FF0000"/></w:rPr><w:annotationRef/>'));
  assert.notEqual(violation(coloured, comments('', mark('<w:annotationRef/>'))), null);
  // a style change that is itself tracked is not hidden
  const tracked = comments('', mark('<w:rPr><w:rStyle w:val="a5"/><w:rPrChange w:id="2" w:author="Jan Kowalski" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:annotationRef/>'));
  assert.notEqual(violation(tracked, comments('', mark('<w:annotationRef/>'))), null);
});

// ---- R7a-C3

test('R7a-C3 mixed content keeps its order: an extension prefix declared on the enclosing paragraph does not let text move past an element', () => {
  const doc = (inner: string) =>
    `<?xml version="1.0"?><w:document ${W}><w:body><w:p xmlns:x="urn:example:extension"><w:ins w:id="1" ${AUTHOR}>${inner}</w:ins></w:p></w:body></w:document>`;
  assert.equal(violation(doc('before<x:y/>after'), doc('before<x:y/>after'), 'word/document.xml'), null);
  assert.notEqual(violation(doc('before<x:y/>after'), doc('beforeafter<x:y/>'), 'word/document.xml'), null);
  assert.notEqual(violation(doc('before<x:y/>after'), doc('<x:y/>beforeafter'), 'word/document.xml'), null);
});

test('R7a-C3 a namespace declaration is not part of the identity: an unused default namespace declared or removed changes nothing', () => {
  const comment = `<w:comment w:id="0" ${AUTHOR}><w:p><w:r><w:t>Uwaga</w:t></w:r></w:p></w:comment>`;
  assert.equal(violation(comments('xmlns="urn:example:unused"', comment), comments('', comment)), null);
  assert.equal(violation(comments('', comment), comments('xmlns="urn:example:unused" xmlns:u="urn:example:u"', comment)), null);
  // the same declaration on the element itself instead of the root
  assert.equal(violation(comments('xmlns:u="urn:example:u"', comment), comments('', comment.replace('<w:comment ', '<w:comment xmlns:u="urn:example:u" '))), null);
  // but a default namespace that an element USES is meaning
  const plain = `<w:comment w:id="0" ${AUTHOR}><w:p><w:r><mark/></w:r></w:p></w:comment>`;
  assert.notEqual(violation(comments('xmlns="urn:example:one"', plain), comments('xmlns="urn:example:two"', plain)), null);
});

interface Fragment { name: string; xml: string; scope: string; swaps: Array<[string, string]> }
const DRAWING = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
const FRAGMENTS: Fragment[] = [
  {
    name: 'a revision with mixed content in an extension namespace',
    xml: `<w:ins w:id="1" ${AUTHOR}>before<x:y a="1"/>after<x:z>tekst</x:z></w:ins>`,
    scope: 'xmlns:x="urn:example:extension"',
    swaps: [['before<x:y a="1"/>after', 'beforeafter<x:y a="1"/>'], ['<x:y a="1"/>after<x:z>tekst</x:z>', '<x:z>tekst</x:z><x:y a="1"/>after']],
  },
  {
    name: 'a comment with a drawing',
    xml: `<w:comment w:id="0" ${AUTHOR}><w:p><w:r><w:t>Uwaga</w:t></w:r><w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="urn:u"><a:t>Tekst rysunku</a:t></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:comment>`,
    scope: DRAWING,
    swaps: [['<w:r><w:t>Uwaga</w:t></w:r><w:r><w:drawing>', '<w:r><w:drawing>']],
  },
  {
    name: 'a deletion of two runs',
    xml: `<w:del w:id="2" ${AUTHOR}><w:r><w:delText>Usuniete</w:delText></w:r><w:r><w:t>drugi</w:t></w:r></w:del>`,
    scope: '',
    swaps: [['<w:r><w:delText>Usuniete</w:delText></w:r><w:r><w:t>drugi</w:t></w:r>', '<w:r><w:t>drugi</w:t></w:r><w:r><w:delText>Usuniete</w:delText></w:r>']],
  },
];
// the order swap of the drawing fragment is built from the whole fragment, not a substring
FRAGMENTS[1].swaps = [[FRAGMENTS[1].xml, FRAGMENTS[1].xml.replace(/(<w:p>)(<w:r><w:t>Uwaga<\/w:t><\/w:r>)(<w:r><w:drawing>[\s\S]*<\/w:drawing><\/w:r>)(<\/w:p>)/, '$1$3$2$4')]];

const identity = (fragment: Fragment, xml = fragment.xml, scope = fragment.scope) => canonicalForeignXmlIn(xml, scope);

test('R7a-C3 any single change of text, element order, attribute value or element name changes the identity', () => {
  for (const fragment of FRAGMENTS) {
    const base = identity(fragment);
    // text: every text node, one at a time
    const texts = [...fragment.xml.matchAll(/>([^<>]*[^<>\s][^<>]*)</g)];
    assert.ok(texts.length > 0, `${fragment.name}: has text`);
    for (const match of texts) {
      const at = match.index! + 1 + match[1].length;
      assert.notEqual(identity(fragment, `${fragment.xml.slice(0, at)}X${fragment.xml.slice(at)}`), base, `${fragment.name}: text "${match[1]}"`);
    }
    // attributes: every one, one at a time (declarations excluded)
    const attributes = [...fragment.xml.matchAll(/\s((?!xmlns)[\w:.-]+)="([^"]*)"/g)].filter((match) => !/rsid|paraId|textId/.test(match[1]));
    assert.ok(attributes.length > 0, `${fragment.name}: has attributes`);
    for (const match of attributes) {
      const at = match.index! + match[0].length - 1;
      assert.notEqual(identity(fragment, `${fragment.xml.slice(0, at)}X${fragment.xml.slice(at)}`), base, `${fragment.name}: attribute ${match[1]}`);
    }
    // element names: every distinct name, renamed everywhere it occurs
    const names = [...new Set([...fragment.xml.matchAll(/<([\w]+:[\w.-]+)[\s/>]/g)].map((match) => match[1]))];
    for (const name of names) {
      const renamed = fragment.xml.replace(new RegExp(`(<\\/?)${name}(?=[\\s/>])`, 'g'), `$1${name}Z`);
      assert.notEqual(identity(fragment, renamed), base, `${fragment.name}: element ${name}`);
    }
    // order: text against element, element against element
    for (const [from, to] of fragment.swaps) {
      assert.ok(fragment.xml.includes(from) && from !== to, `${fragment.name}: the swap applies`);
      assert.notEqual(identity(fragment, fragment.xml.replace(from, to)), base, `${fragment.name}: order of ${from.slice(0, 30)}`);
    }
  }
});

test('R7a-C3 the spelling of namespaces and attributes is not identity: other prefix names, extra declarations, a declaration on the element, attribute order', () => {
  for (const fragment of FRAGMENTS) {
    const base = identity(fragment);
    // the same URIs under other prefix names
    const prefixes = [...fragment.scope.matchAll(/xmlns:([\w.-]+)=/g)].map((match) => match[1]);
    let xml = fragment.xml;
    let scope = fragment.scope;
    for (const prefix of prefixes) {
      xml = xml.replace(new RegExp(`(<\\/?)${prefix}:`, 'g'), `$1${prefix}p:`);
      scope = scope.replace(`xmlns:${prefix}=`, `xmlns:${prefix}p=`);
    }
    assert.equal(identity(fragment, xml, scope), base, `${fragment.name}: prefix names`);
    // declarations nobody uses: in scope, and on the element itself
    assert.equal(identity(fragment, fragment.xml, `${fragment.scope} xmlns="urn:example:unused" xmlns:unused="urn:example:u"`), base, `${fragment.name}: unused declarations in scope`);
    assert.equal(identity(fragment, fragment.xml.replace(/^<([\w:.-]+)/, '<$1 xmlns:unused="urn:example:u"'), fragment.scope), base, `${fragment.name}: an unused declaration on the element`);
    // the in-scope declarations moved onto the element
    assert.equal(identity(fragment, fragment.xml.replace(/^<([\w:.-]+)/, `<$1 ${fragment.scope}`), ''), base, `${fragment.name}: declarations on the element instead of in scope`);
    // attribute order of the element
    const open = /^<[\w:.-]+((?:\s[\w:.-]+="[^"]*")+)\s*>/.exec(fragment.xml);
    if (open) {
      const reversed = [...open[1].matchAll(/\s[\w:.-]+="[^"]*"/g)].map((match) => match[0]).reverse().join('');
      assert.equal(identity(fragment, fragment.xml.replace(open[1], reversed)), base, `${fragment.name}: attribute order`);
    }
  }
});

// ---- R7a-D

test('R7a-D2 text and attribute values cannot imitate markup in the identity', () => {
  const ins = (inner: string) => `<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:ins w:id="1" ${AUTHOR}>${inner}</w:ins></w:p></w:body></w:document>`;
  const oneText = ins('<w:r><w:t>alpha&lt;/&gt;&lt;w:t&gt;beta</w:t></w:r>');
  const twoTexts = ins('<w:r><w:t>alpha</w:t><w:t>beta</w:t></w:r>');
  assert.equal(violation(oneText, oneText, 'word/document.xml'), null);
  assert.notEqual(violation(oneText, twoTexts, 'word/document.xml'), null, 'one w:t that spells out two w:t is not two w:t');
  assert.notEqual(violation(twoTexts, oneText, 'word/document.xml'), null);
  // a quote in an attribute value cannot end the attribute and start another
  const attributes = (open: string) => `<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:ins ${open}/></w:p></w:body></w:document>`;
  assert.notEqual(
    violation(attributes(`w:id="1" w:author='Jan Kowalski" w:date="2026-01-01T00:00:00Z'`), attributes(`w:id="1" ${AUTHOR}`), 'word/document.xml'),
    null,
    'an author whose name spells out a date attribute is not an author and a date',
  );
});

test('R7a-D2 whitespace between elements is layout only where xml:space="preserve" is not in scope', () => {
  const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
  const doc = (paragraphOpen: string, insOpen: string, between: string) =>
    `<?xml version="1.0"?><w:document ${W}><w:body><w:p${paragraphOpen}><w:ins w:id="1" ${AUTHOR}${insOpen}>${run('a')}${between}${run('b')}</w:ins></w:p></w:body></w:document>`;
  // no xml:space: whitespace between the runs is layout
  assert.equal(violation(doc('', '', '\n  '), doc('', '', ''), 'word/document.xml'), null);
  // xml:space="preserve" on the element itself
  assert.notEqual(violation(doc('', ' xml:space="preserve"', ' '), doc('', ' xml:space="preserve"', ''), 'word/document.xml'), null);
  // inherited from an ancestor outside the fragment
  assert.notEqual(violation(doc(' xml:space="preserve"', '', ' '), doc(' xml:space="preserve"', '', ''), 'word/document.xml'), null);
  // xml:space="default" below a preserving ancestor turns layout back on
  assert.equal(violation(doc(' xml:space="preserve"', ' xml:space="default"', ' '), doc(' xml:space="preserve"', ' xml:space="default"', ''), 'word/document.xml'), null);
  // and inside mixed content of an extension element
  const mixed = (between: string) => `<w:comment w:id="0" ${AUTHOR} xml:space="preserve"><w:p><x:a/>${between}<x:b/></w:p></w:comment>`;
  assert.notEqual(violation(comments('xmlns:x="urn:example:extension"', mixed(' ')), comments('xmlns:x="urn:example:extension"', mixed(''))), null);
});

test('R7a-E xml:space and namespace declarations are read only from real attributes, never from inside an attribute value', () => {
  const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
  const doc = (paragraphOpen: string, between: string) =>
    `<?xml version="1.0"?><w:document ${W} xmlns:x="urn:example:extension"><w:body><w:p${paragraphOpen}><w:ins w:id="1" ${AUTHOR}>${run('a')}${between}${run('b')}</w:ins></w:p></w:body></w:document>`;
  // a value that merely contains the text xml:space="default" does not cancel the real xml:space="preserve" after it
  const hidden = ` x:note='literal xml:space="default"' xml:space="preserve"`;
  assert.notEqual(violation(doc(hidden, ' '), doc(hidden, ''), 'word/document.xml'), null);
  // a value that merely contains the text xml:space="preserve" does not turn layout whitespace into content
  const fake = ` x:note='literal xml:space="preserve"'`;
  assert.equal(violation(doc(fake, '\n  '), doc(fake, ''), 'word/document.xml'), null);
  // U+1680 is whitespace to JavaScript but a legal name character in XML: `a\u1680xml:space` is one attribute, not xml:space
  const ogham = ` xml:space="preserve" xmlns:a\u1680xml="urn:example:ogham" a\u1680xml:space="default"`;
  assert.notEqual(violation(doc(ogham, ' '), doc(ogham, ''), 'word/document.xml'), null);
});

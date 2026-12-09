/**
 * R5: the common helper for a valid package (ADR-003, unknown 2). Hub tests build small packages from a few XML parts
 * (word/document.xml, word/comments.xml, ...). The old engine opened a bare document.xml; folio refuses it ("Package
 * relationships not found") because a real .docx always has `_rels/.rels` and `[Content_Types].xml`. This helper adds the
 * parts a Word file always has and that the test did not write itself: nothing the test wrote is changed or replaced.
 * Test code only; nothing here is on the production path.
 */
import JSZip from 'jszip';

const RELS_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

interface PartKind {
  pattern: RegExp;
  contentType: string;
  relationship: string;
}

/** Parts that a test may add next to document.xml, with the content type and the relationship type Word gives them. */
const KINDS: readonly PartKind[] = [
  { pattern: /^word\/comments\.xml$/, contentType: `${CT}.comments+xml`, relationship: `${RELS_TYPE}/comments` },
  { pattern: /^word\/commentsExtended\.xml$/, contentType: `${CT}.commentsExtended+xml`, relationship: 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended' },
  { pattern: /^word\/commentsIds\.xml$/, contentType: `${CT}.commentsIds+xml`, relationship: 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds' },
  { pattern: /^word\/commentsExtensible\.xml$/, contentType: `${CT}.commentsExtensible+xml`, relationship: 'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible' },
  { pattern: /^word\/people\.xml$/, contentType: `${CT}.people+xml`, relationship: 'http://schemas.microsoft.com/office/2011/relationships/people' },
  { pattern: /^word\/footnotes\.xml$/, contentType: `${CT}.footnotes+xml`, relationship: `${RELS_TYPE}/footnotes` },
  { pattern: /^word\/endnotes\.xml$/, contentType: `${CT}.endnotes+xml`, relationship: `${RELS_TYPE}/endnotes` },
  { pattern: /^word\/header[^/]*\.xml$/, contentType: `${CT}.header+xml`, relationship: `${RELS_TYPE}/header` },
  { pattern: /^word\/footer[^/]*\.xml$/, contentType: `${CT}.footer+xml`, relationship: `${RELS_TYPE}/footer` },
  { pattern: /^word\/styles\.xml$/, contentType: `${CT}.styles+xml`, relationship: `${RELS_TYPE}/styles` },
  { pattern: /^word\/numbering\.xml$/, contentType: `${CT}.numbering+xml`, relationship: `${RELS_TYPE}/numbering` },
  { pattern: /^word\/settings\.xml$/, contentType: `${CT}.settings+xml`, relationship: `${RELS_TYPE}/settings` },
];

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

/**
 * folio refuses a document that points at a note which the package does not hold ("Footnote 2 is referenced but not present").
 * A test that only wants a footnote mark in the text gets a notes part with one short note per referenced id.
 */
function noteParts(zip: JSZip, documentXml: string): Array<[string, string]> {
  const parts: Array<[string, string]> = [];
  for (const [kind, plural] of [['footnote', 'footnotes'], ['endnote', 'endnotes']] as const) {
    if (zip.file(`word/${plural}.xml`)) continue;
    const ids = [...new Set([...documentXml.matchAll(new RegExp(`<w:${kind}Reference\\b[^>]*\\bw:id="(\\d+)"`, 'g'))].map((match) => match[1]!))];
    if (ids.length === 0) continue;
    const notes = ids.map((id) => `<w:${kind} w:id="${id}"><w:p><w:r><w:t>Przypis ${id}.</w:t></w:r></w:p></w:${kind}>`).join('');
    parts.push([`word/${plural}.xml`, `${XML_DECLARATION}<w:${plural} ${W_NS}>${notes}</w:${plural}>`]);
  }
  return parts;
}

/**
 * Adds `[Content_Types].xml`, `_rels/.rels` and `word/_rels/document.xml.rels` when the package has none of them, listing
 * the known parts it already holds (and a notes part for a footnote or endnote the text refers to). A file the test wrote is
 * never touched. Returns the same zip.
 */
export async function withPackageSkeleton(zip: JSZip): Promise<JSZip> {
  const documentXml = (await zip.file('word/document.xml')?.async('string')) ?? '';
  for (const [name, xml] of noteParts(zip, documentXml)) zip.file(name, xml);
  const names = Object.keys(zip.files).filter((name) => !zip.files[name]!.dir);
  const known = names.flatMap((name) => {
    const kind = KINDS.find((candidate) => candidate.pattern.test(name));
    return kind ? [{ name, kind }] : [];
  });
  if (!zip.file('[Content_Types].xml')) {
    const overrides = [
      `<Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/>`,
      ...known.map(({ name, kind }) => `<Override PartName="/${name}" ContentType="${kind.contentType}"/>`),
    ].join('');
    zip.file(
      '[Content_Types].xml',
      `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        `<Default Extension="xml" ContentType="application/xml"/>${overrides}</Types>`,
    );
  }
  if (!zip.file('_rels/.rels')) {
    zip.file(
      '_rels/.rels',
      `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="${RELS_TYPE}/officeDocument" Target="word/document.xml"/></Relationships>`,
    );
  }
  if (!zip.file('word/_rels/document.xml.rels') && known.length > 0) {
    const relationships = known
      .map(({ name, kind }, index) => `<Relationship Id="rIdR5p${index + 1}" Type="${kind.relationship}" Target="${name.slice('word/'.length)}"/>`)
      .join('');
    zip.file('word/_rels/document.xml.rels', `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships}</Relationships>`);
  }
  return zip;
}

/** The bytes of a valid package made from the given parts (the test's own parts are kept as they are). */
export async function validPackage(parts: Record<string, string | Uint8Array>): Promise<Buffer> {
  const zip = new JSZip();
  for (const [name, content] of Object.entries(parts)) zip.file(name, content);
  return (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });
}

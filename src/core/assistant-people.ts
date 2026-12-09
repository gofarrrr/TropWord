import JSZip from 'jszip';
import { normaliseAuthorName } from './author-name';
import { applyXmlEdits } from './ooxml-structure';
import { findCommentParts } from './comment-parts';
import { declaredAsUtf8, decodeXmlBytes } from './xml-text';
import { flattenScoped, scopedAttributeValues, scopeXml, word15Namespace, wordCommentExtensibleNamespace, wordNamespaces, type ScopedElement } from './xml-scope';

/**
 * R4b: `word/people.xml` holds a record per author with the identity of the account (`userId`, `providerId`). The
 * record of the assistant has no use in a file that leaves without the assistant's comments, and it must not name the
 * assistant. Names are read by namespace URI, whatever the prefix.
 */
const authorNamespaces = [...wordNamespaces, word15Namespace, wordCommentExtensibleNamespace];

const isAssistantPerson = (element: ScopedElement, assistant: string): boolean =>
  element.local === 'person' && element.ns === word15Namespace &&
  scopedAttributeValues(element, authorNamespaces, 'author').some((author) => normaliseAuthorName(author) === normaliseAuthorName(assistant));

/** Takes the person records of the assistant out of word/people.xml. Returns the package as it came when there are none. */
export async function dropAssistantPeople(
  bytes: Uint8Array | ArrayBuffer | Buffer,
  assistant = 'Asystent',
): Promise<{ buffer: Uint8Array; removed: number }> {
  const original = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes as ArrayBuffer);
  const zip = await JSZip.loadAsync(bytes);
  // R4c: the people parts are found by the type of their relationship, whatever they are called.
  let removed = 0;
  for (const name of (await findCommentParts(zip)).people) {
    const entry = zip.file(name);
    if (!entry) continue;
    const xml = decodeXmlBytes(await entry.async('uint8array'), false);
    const edits = flattenScoped(scopeXml(xml))
      .filter((element) => isAssistantPerson(element, assistant))
      .map((element) => ({ span: { start: element.span.start, end: element.span.end }, replacement: '' }));
    if (edits.length === 0) continue;
    zip.file(name, declaredAsUtf8(applyXmlEdits(xml, edits)));
    removed += edits.length;
  }
  if (removed === 0) return { buffer: original, removed: 0 };
  return { buffer: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), removed };
}

/**
 * R4h D: takes out the person records of the given authors (compared as author names are everywhere else), for the authors
 * of comments that left the file and who have no other comment in it. Returns the package as it came when there are none.
 */
export async function dropPeopleOf(
  bytes: Uint8Array | ArrayBuffer | Buffer,
  authors: ReadonlySet<string>,
): Promise<{ buffer: Uint8Array; removed: number }> {
  const original = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes as ArrayBuffer);
  if (authors.size === 0) return { buffer: original, removed: 0 };
  const wanted = new Set([...authors].map(normaliseAuthorName));
  const zip = await JSZip.loadAsync(bytes);
  let removed = 0;
  for (const name of (await findCommentParts(zip)).people) {
    const entry = zip.file(name);
    if (!entry) continue;
    const xml = decodeXmlBytes(await entry.async('uint8array'), false);
    const edits = flattenScoped(scopeXml(xml))
      .filter((element) => element.local === 'person' && element.ns === word15Namespace &&
        scopedAttributeValues(element, authorNamespaces, 'author').some((author) => wanted.has(normaliseAuthorName(author))))
      .map((element) => ({ span: { start: element.span.start, end: element.span.end }, replacement: '' }));
    if (edits.length === 0) continue;
    zip.file(name, declaredAsUtf8(applyXmlEdits(xml, edits)));
    removed += edits.length;
  }
  if (removed === 0) return { buffer: original, removed: 0 };
  return { buffer: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), removed };
}

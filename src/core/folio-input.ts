import JSZip from 'jszip';
import { decodeXmlBytes, inXmlDeclaration } from './xml-text';
import { equalBytes } from './bytes';

/**
 * R7a-2: folio-core reads every `.xml` part of a package as UTF-8 text (boundedArchive.readEntryString), and its resource
 * preflight refuses a part stored in UTF-16 as "malformed markup", so the whole file is refused. OPC allows UTF-16 parts
 * and SharePoint-written files from Word carry them (customXml/item*.xml: ArrayOfDocumentLink, content-type schemas).
 *
 * The session therefore gives folio a VIEW of the package in which such parts are UTF-8 (the XML declaration says
 * so too), and puts the original bytes back into every package folio saves, for each part folio left as it read it.
 * A part folio changed stays as folio wrote it (valid UTF-8 XML). A package without a UTF-16 part is returned as it is.
 *
 * R7a-B2: the view is made from the bytes it is given, every time (toFolioView), never from a copy kept since the session
 * was opened: a part the engine has rewritten is UTF-8 already and must reach the next reviewer as the engine wrote it.
 * The map taken at the opening serves one purpose only: recognising a saved part that is still exactly its view, which
 * gets its original bytes back. The view covers every xml part, not only customXml: a UTF-16 word/comments.xml or
 * word/document.xml would otherwise make folio refuse the whole file, and the part keeps its content because a changed
 * part is never replaced.
 */
export interface Utf16Part {
  original: Uint8Array;
  view: Uint8Array;
}
export type Utf16Parts = ReadonlyMap<string, Utf16Part>;

export const NO_UTF16_PARTS: Utf16Parts = new Map();

const isXmlName = (name: string): boolean => /\.(xml|rels)$/i.test(name);

/** The same test decodeXmlBytes uses: a BOM or the first "<" in UTF-16. */
export function isUtf16Xml(bytes: Uint8Array): boolean {
  const [first, second] = bytes;
  return (first === 0xff && second === 0xfe) || (first === 0xfe && second === 0xff) || (first === 0x3c && second === 0) || (first === 0 && second === 0x3c);
}

const sameBytes = equalBytes;

/** The UTF-8 text of a part stored in UTF-16: no BOM, the declaration says utf-8. */
const viewOf = (original: Uint8Array): Uint8Array =>
  new TextEncoder().encode(inXmlDeclaration(decodeXmlBytes(original, false).replace(/^\uFEFF/, ''), (declaration) => declaration.replace(/(\sencoding\s*=\s*["'])utf-16(?:le|be)?(["'])/i, '$1utf-8$2')));

export async function utf16Parts(bytes: Uint8Array): Promise<Utf16Parts> {
  const zip = await JSZip.loadAsync(bytes);
  const found = new Map<string, Utf16Part>();
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !isXmlName(entry.name)) continue;
    const original = await entry.async('uint8array');
    if (isUtf16Xml(original)) found.set(entry.name, { original, view: viewOf(original) });
  }
  return found;
}

async function rewritten(bytes: Uint8Array, replacements: ReadonlyMap<string, Uint8Array>): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  for (const [name, content] of replacements) {
    const entry = zip.file(name);
    // The entry keeps its date and no folder entries are added, so the result depends on the input only.
    if (entry) zip.file(name, content, { date: entry.date, createFolders: false });
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** The package as folio reads it: every UTF-16 part it holds NOW replaced by its UTF-8 text (the same object when there is none). */
export async function toFolioView(bytes: Uint8Array): Promise<Uint8Array> {
  const now = await utf16Parts(bytes);
  if (now.size === 0) return bytes;
  return rewritten(bytes, new Map([...now].map(([name, part]) => [name, part.view])));
}

/** A package folio saved, with the original bytes of every UTF-16 part of the opening that folio did not change (`parts`: see utf16Parts). */
export async function fromFolioView(saved: Uint8Array, parts: Utf16Parts): Promise<Uint8Array> {
  if (parts.size === 0) return saved;
  const zip = await JSZip.loadAsync(saved);
  const back = new Map<string, Uint8Array>();
  for (const [name, part] of parts) {
    const entry = zip.file(name);
    if (entry && sameBytes(await entry.async('uint8array'), part.view)) back.set(name, part.original);
  }
  return back.size === 0 ? saved : rewritten(saved, back);
}

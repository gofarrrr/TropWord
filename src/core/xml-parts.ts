import type JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { decodeXmlBytes } from './xml-text';

/**
 * R4e: which parts of a package are XML is decided by what the package says about them, never by the extension of the
 * name alone. A part is XML when (1) its name ends in `.xml` or `.rels`, or (2) its content type (an `Override` for the
 * part, else the `Default` for its extension) is an XML type (`application/xml`, `text/xml` or any `...+xml`), or (3) its
 * bytes, read as text, are a well-formed XML document that starts with `<`. A package can call a part
 * `word/comments.data`; the scans and the cleanups reach it all the same.
 */
const xmlContentType = /^(?:application|text)\/xml$|\+xml$/i;

export interface ContentTypes {
  defaults: Map<string, string>;
  overrides: Map<string, string>;
}

export async function readContentTypes(zip: JSZip): Promise<ContentTypes> {
  const result: ContentTypes = { defaults: new Map(), overrides: new Map() };
  const entry = zip.file('[Content_Types].xml');
  if (!entry) return result;
  const parser = new SaxesParser({ xmlns: false });
  parser.on('error', () => undefined);
  parser.on('opentag', (node) => {
    const attributes = node.attributes as Record<string, string>;
    const local = node.name.slice(node.name.lastIndexOf(':') + 1);
    if (local === 'Default' && attributes.Extension && attributes.ContentType) result.defaults.set(attributes.Extension.toLowerCase(), attributes.ContentType);
    if (local === 'Override' && attributes.PartName && attributes.ContentType) result.overrides.set(attributes.PartName.replace(/^\//, ''), attributes.ContentType);
  });
  try {
    parser.write(decodeXmlBytes(await entry.async('uint8array'), false)).close();
  } catch {
    // what could be read before the error stays; the namespace check refuses a part that does not parse
  }
  return result;
}

export function contentTypeOf(types: ContentTypes, name: string): string | undefined {
  const override = types.overrides.get(name);
  if (override) return override;
  const dot = name.lastIndexOf('.');
  return dot >= 0 ? types.defaults.get(name.slice(dot + 1).toLowerCase()) : undefined;
}

/** True when the bytes are a complete, well-formed XML document (and start with `<` after the byte order mark and blanks). */
function sniffsAsXml(bytes: Uint8Array): boolean {
  let start = 0;
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) start = 3;
  while (start < bytes.length && (bytes[start] === 0x20 || bytes[start] === 0x09 || bytes[start] === 0x0a || bytes[start] === 0x0d)) start += 1;
  const utf16 = bytes.length >= 2 && ((bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff));
  if (!utf16 && bytes[start] !== 0x3c) return false;
  const parser = new SaxesParser({ xmlns: false });
  let failed = false;
  parser.on('error', () => { failed = true; });
  try {
    parser.write(decodeXmlBytes(bytes, false)).close();
  } catch {
    return false;
  }
  return !failed;
}

/** The names of every part of the package that is XML (see above), in name order. */
export async function xmlPartNames(zip: JSZip): Promise<string[]> {
  const types = await readContentTypes(zip);
  const names: string[] = [];
  for (const entry of Object.values(zip.files).sort((a, b) => a.name.localeCompare(b.name))) {
    if (entry.dir) continue;
    if (/\.(?:xml|rels)$/i.test(entry.name)) { names.push(entry.name); continue; }
    const type = contentTypeOf(types, entry.name);
    if (type && xmlContentType.test(type)) { names.push(entry.name); continue; }
    if (type && /^(?:image|video|audio)\//i.test(type) && !/svg/i.test(type)) continue;
    if (sniffsAsXml(await entry.async('uint8array'))) names.push(entry.name);
  }
  return names;
}

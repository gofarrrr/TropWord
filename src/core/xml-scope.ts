import { indexXmlElements, type XmlElementSpan } from './xml-spans';
import { unescapeXml } from './xml-text';

/**
 * Reads names the way XML defines them: an element or an attribute belongs to a namespace by the URI that its prefix
 * is bound to at that place, not by the letters of the prefix. A package that binds WordprocessingML to `x` is the
 * same package as one that binds it to `w` (R4b). The URIs in declarations are compared after the XML entities are
 * decoded, so `urn:stella:&#102;olio` is `urn:stella:folio`.
 */
export const wordNamespaces: readonly string[] = [
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/wordprocessingml/main',
];
export const word14Namespace = 'http://schemas.microsoft.com/office/word/2010/wordml';
export const word15Namespace = 'http://schemas.microsoft.com/office/word/2012/wordml';
export const wordCommentIdsNamespace = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
export const wordCommentExtensibleNamespace = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';

export interface ScopedAttribute {
  /** The namespace URI; empty for an attribute without a prefix (it is in no namespace). */
  ns: string;
  local: string;
  /** Unescaped value. */
  value: string;
}

export interface ScopedElement {
  span: XmlElementSpan;
  /** The namespace URI of the element; empty when it is in none. */
  ns: string;
  local: string;
  attributes: ScopedAttribute[];
  children: ScopedElement[];
}

const attributePattern = /([^\s=<'"/>]+)\s*=\s*(["'])(.*?)\2/gs;

/** The tree of elements of one XML part with every name resolved through the declarations in scope. */
export function scopeXml(xml: string): ScopedElement[] {
  const visit = (span: XmlElementSpan, inherited: ReadonlyMap<string, string>): ScopedElement => {
    const open = xml.slice(span.start, span.openEnd);
    const scope = new Map(inherited);
    const raw: Array<[string, string]> = [];
    for (const [, name, , value] of open.matchAll(attributePattern)) {
      if (name === 'xmlns') scope.set('', unescapeXml(value));
      else if (name.startsWith('xmlns:')) scope.set(name.slice('xmlns:'.length), unescapeXml(value));
      else raw.push([name, value]);
    }
    const attributes = raw.map(([name, value]): ScopedAttribute => {
      const colon = name.indexOf(':');
      return colon < 0
        ? { ns: '', local: name, value: unescapeXml(value) }
        : { ns: scope.get(name.slice(0, colon)) ?? '', local: name.slice(colon + 1), value: unescapeXml(value) };
    });
    const colon = span.name.indexOf(':');
    const prefix = colon < 0 ? '' : span.name.slice(0, colon);
    return {
      span,
      ns: scope.get(prefix) ?? '',
      local: colon < 0 ? span.name : span.name.slice(colon + 1),
      attributes,
      children: span.children.map((child) => visit(child, scope)),
    };
  };
  return indexXmlElements(xml).map((root) => visit(root, new Map()));
}

export function flattenScoped(elements: readonly ScopedElement[]): ScopedElement[] {
  return elements.flatMap((element) => [element, ...flattenScoped(element.children)]);
}

export const isWordElement = (element: ScopedElement, local: string): boolean => element.local === local && wordNamespaces.includes(element.ns);

/** The value of the attribute `local` in one of the namespaces; `bare` also accepts the attribute without a prefix. */
export function scopedAttribute(element: ScopedElement, namespaces: readonly string[], local: string, bare = false): string | undefined {
  return element.attributes.find((attribute) => attribute.local === local && (namespaces.includes(attribute.ns) || (bare && attribute.ns === '')))?.value;
}

/** Every value of an attribute named `local`, in the given namespaces or without a prefix. */
export function scopedAttributeValues(element: ScopedElement, namespaces: readonly string[], local: string): string[] {
  return element.attributes.filter((attribute) => attribute.local === local && (attribute.ns === '' || namespaces.includes(attribute.ns))).map((attribute) => attribute.value);
}

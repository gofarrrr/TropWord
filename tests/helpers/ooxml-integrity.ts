/**
 * R7a: structural checks of a .docx package that need no Word. They check what a package must satisfy for Word to open it
 * without a repair message AS FAR AS THE RULES ARE KNOWN FROM THE SPECIFICATION AND FROM OTHER PROJECTS (Docxodus
 * docs/ooxml_corner_cases.md, folio ensureParaIds). A clean result does NOT prove that Word opens the file silently;
 * that is R7b (manual, in Word). The names of the checks say exactly what each one tests:
 *
 *   wellformed        every XML part parses (namespace-aware: an undeclared prefix is an error), is valid UTF-8/UTF-16, and declares the
 *                     encoding its bytes are in (R7a-C2: UTF-8 bytes under encoding="UTF-16" are not readable)
 *   relationships     every internal relationship target exists, Id unique per .rels, r:id/r:embed/... resolve in the part's .rels
 *   content-types     every part has a content type (Default or Override); every Override names an existing part
 *   ids               unique where Word needs it: revisions (w:ins, w:del, ... w:id), bookmarks, comments, notes, sdt ids,
 *                     drawing ids, w14:paraId (package-wide, 1..0x7FFFFFFF), w14:textId range, durableId (unique, < 0x7FFFFFFF)
 *   references        comment and note references resolve both ways; the threading parts (commentsExtended, commentsIds,
 *                     commentsExtensible) name existing comment paragraphs; complex fields (w:fldChar begin/separate/end) are balanced
 *   namespaces        mc:Ignorable prefixes are declared on the part root; an attribute or element of a Microsoft extension
 *                     namespace is covered by mc:Ignorable of the root (or sits inside an mc:Choice that Requires it);
 *                     mc:Choice/@Requires prefixes resolve
 *
 * Each finding has a stable `code` and `key`, so a test can say "no finding that the original package did not already have".
 */
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { decodeXmlBytes } from '../../src/core/xml-text';

export type IntegrityCheck = 'wellformed' | 'relationships' | 'content-types' | 'ids' | 'references' | 'namespaces';

export interface Finding {
  check: IntegrityCheck;
  code: string;
  part: string;
  detail: string;
  /** Stable identity of the finding inside its package, for comparing two packages. */
  key: string;
}

const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  w16cid: 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
  w16cex: 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
} as const;

/** Namespaces that only newer Word versions understand: older consumers must be told to ignore them (mc:Ignorable). */
const EXTENSION_NAMESPACE = /^http:\/\/schemas\.microsoft\.com\/office\/word\/20\d\d\//;
const MC_REQUIRES_EXEMPT = new Set<string>([NS.mc]);

interface Attr { ns: string; local: string; prefix: string; value: string }
interface XNode {
  ns: string;
  local: string;
  prefix: string;
  attrs: Attr[];
  children: XNode[];
  parent?: XNode;
  /** Prefix to namespace bindings in scope at this element (own declarations included). */
  scope: Map<string, string>;
  /** Prefixes declared on this very element. */
  declared: Set<string>;
  text: string;
}

const attr = (node: XNode, ns: string, local: string): string | undefined => node.attrs.find((a) => a.ns === ns && a.local === local)?.value;

export function parseXml(text: string): XNode {
  const parser = new SaxesParser({ xmlns: true });
  let root: XNode | undefined;
  let current: XNode | undefined;
  let error: Error | undefined;
  parser.on('error', (e) => {
    error ??= e;
  });
  parser.on('opentag', (tag) => {
    const parentScope = current?.scope ?? new Map<string, string>([['xml', 'http://www.w3.org/XML/1998/namespace']]);
    const scope = new Map(parentScope);
    const declared = new Set<string>();
    const attrs: Attr[] = [];
    for (const a of Object.values(tag.attributes)) {
      if (a.prefix === 'xmlns') {
        scope.set(a.local, a.value);
        declared.add(a.local);
      } else if (a.prefix === '' && a.local === 'xmlns') {
        scope.set('', a.value);
        declared.add('');
      } else attrs.push({ ns: a.uri, local: a.local, prefix: a.prefix, value: a.value });
    }
    const node: XNode = { ns: tag.uri, local: tag.local, prefix: tag.prefix, attrs, children: [], parent: current, scope, declared, text: '' };
    if (current) current.children.push(node);
    else root = node;
    current = node;
  });
  parser.on('closetag', () => {
    current = current?.parent;
  });
  parser.on('text', (value) => {
    if (current) current.text += value;
  });
  parser.write(text).close();
  if (error) throw error;
  if (!root) throw new Error('Brak elementu głównego.');
  return root;
}

function* walk(node: XNode): Generator<XNode> {
  yield node;
  for (const child of node.children) yield* walk(child);
}

const isW = (node: XNode, local: string): boolean => node.ns === NS.w && node.local === local;
const wAttr = (node: XNode, local: string): string | undefined => attr(node, NS.w, local);

function dirOf(part: string): string {
  const slash = part.lastIndexOf('/');
  return slash === -1 ? '' : part.slice(0, slash);
}

/** Resolves a relationship target against the part that owns the relationships. */
export function resolveTarget(sourcePart: string, target: string): string {
  const raw = target.startsWith('/') ? target.slice(1) : `${dirOf(sourcePart)}/${target}`;
  const out: string[] = [];
  for (const segment of raw.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') out.pop();
    else out.push(segment);
  }
  return out.join('/');
}

/** The part a .rels file describes: `word/_rels/document.xml.rels` -> `word/document.xml`; the package one -> ''. */
export function sourceOfRels(relsPart: string): string {
  const match = /^(.*)_rels\/(.*)\.rels$/.exec(relsPart);
  if (!match) return '';
  return `${match[1]}${match[2]}`;
}

const REVISION_ELEMENTS = new Set([
  'ins', 'del', 'moveFrom', 'moveTo', 'rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tcPrChange', 'trPrChange',
  'tblGridChange', 'tblPrExChange', 'numberingChange', 'cellIns', 'cellDel', 'cellMerge',
]);

const isXmlPartName = (name: string): boolean => /\.(xml|rels)$/i.test(name);
const hex = (value: string): number | undefined => (/^[0-9A-Fa-f]{1,8}$/.test(value) ? Number.parseInt(value, 16) : undefined);

export interface PackageView {
  parts: Map<string, Uint8Array>;
  trees: Map<string, XNode>;
}

/** The encoding the bytes of an XML part are in (the same sniffing as decodeXmlBytes: a BOM, or a first "<" in UTF-16). */
function bytesEncoding(bytes: Uint8Array): 'utf-8' | 'utf-16le' | 'utf-16be' {
  const [first, second] = bytes;
  if ((first === 0xff && second === 0xfe) || (first === 0x3c && second === 0)) return 'utf-16le';
  if ((first === 0xfe && second === 0xff) || (first === 0 && second === 0x3c)) return 'utf-16be';
  return 'utf-8';
}

export async function checkPackage(bytes: Uint8Array): Promise<Finding[]> {
  const findings: Finding[] = [];
  // R7a-B5: the key of a finding that repeats (the same duplicate id a third time) carries the number of the occurrence,
  // so newFindings, which compares keys, sees a third bookmark with an id that was already duplicated.
  const occurrences = new Map<string, number>();
  const add = (check: IntegrityCheck, code: string, part: string, detail: string, keyExtra = ''): void => {
    const base = `${code}|${part}|${keyExtra || detail}`;
    const n = (occurrences.get(base) ?? 0) + 1;
    occurrences.set(base, n);
    findings.push({ check, code, part, detail, key: n === 1 ? base : `${base}#${n}` });
  };

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch (error) {
    add('wellformed', 'zip-unreadable', '(package)', `Pakiet nie jest czytelnym archiwum ZIP: ${(error as Error).message}`);
    return findings;
  }
  const parts = new Map<string, Uint8Array>();
  for (const entry of Object.values(zip.files)) if (!entry.dir) parts.set(entry.name, await entry.async('uint8array'));
  const lowerNames = new Map([...parts.keys()].map((name) => [name.toLowerCase(), name]));

  // ---- wellformed
  const trees = new Map<string, XNode>();
  for (const [name, content] of parts) {
    if (!isXmlPartName(name)) continue;
    try {
      trees.set(name, parseXml(decodeXmlBytes(content, true)));
    } catch (error) {
      add('wellformed', 'xml-not-well-formed', name, `${(error as Error).message.replace(/\s+/g, ' ').slice(0, 200)}`, 'parse');
    }
  }

  // R7a-C2: the encoding an XML part DECLARES is the encoding its bytes are in. A strict parser (and Word) reads the bytes
  // as declared; a part rewritten as UTF-8 under a declaration of UTF-16 (or the reverse) is not readable.
  for (const [name, content] of parts) {
    if (!isXmlPartName(name)) continue;
    const actual = bytesEncoding(content);
    const declared = /^\uFEFF?\s*<\?xml\b[^>]*\sencoding\s*=\s*["']([^"']+)["']/i.exec(decodeXmlBytes(content, false))?.[1].toLowerCase();
    if (declared === undefined) continue;
    const family = /^utf-?16/.test(declared) ? 'utf-16' : /^utf-?8$/.test(declared) ? 'utf-8' : undefined;
    const endian = declared === 'utf-16le' ? 'utf-16le' : declared === 'utf-16be' ? 'utf-16be' : undefined;
    if ((family === 'utf-16' && !actual.startsWith('utf-16')) || (family === 'utf-8' && actual !== 'utf-8') || (endian && actual !== endian)) {
      add('wellformed', 'encoding-declaration-mismatch', name, `Część ${name} deklaruje kodowanie ${declared}, a jej bajty są w ${actual}.`, `${declared}/${actual}`);
    }
  }

  // ---- content types
  const contentTypes = trees.get('[Content_Types].xml');
  if (!contentTypes) add('content-types', 'content-types-missing', '[Content_Types].xml', 'Brak [Content_Types].xml.');
  else {
    const defaults = new Set<string>();
    const overrides = new Set<string>();
    for (const node of walk(contentTypes)) {
      if (node.ns !== NS.ct) continue;
      if (node.local === 'Default') defaults.add((attr(node, '', 'Extension') ?? '').toLowerCase());
      if (node.local === 'Override') overrides.add((attr(node, '', 'PartName') ?? '').toLowerCase());
    }
    for (const name of parts.keys()) {
      if (name === '[Content_Types].xml') continue;
      const extension = name.includes('.') ? name.slice(name.lastIndexOf('.') + 1).toLowerCase() : '';
      if (!overrides.has(`/${name.toLowerCase()}`) && !defaults.has(extension)) add('content-types', 'part-without-content-type', name, `Część ${name} nie ma typu treści (ani Override, ani Default dla rozszerzenia „${extension}”).`);
    }
    for (const partName of overrides) {
      if (!lowerNames.has(partName.slice(1))) add('content-types', 'override-without-part', partName, `Override w [Content_Types].xml wskazuje nieistniejącą część ${partName}.`);
    }
  }

  // ---- relationships
  const relIds = new Map<string, Map<string, { target: string; external: boolean; type: string }>>();
  for (const [name, tree] of trees) {
    if (!name.endsWith('.rels')) continue;
    const source = sourceOfRels(name);
    const ids = new Map<string, { target: string; external: boolean; type: string }>();
    for (const node of walk(tree)) {
      if (node.ns !== NS.rel || node.local !== 'Relationship') continue;
      const id = attr(node, '', 'Id') ?? '';
      const target = attr(node, '', 'Target') ?? '';
      const external = (attr(node, '', 'TargetMode') ?? '') === 'External';
      if (ids.has(id)) add('relationships', 'relationship-id-duplicate', name, `Id „${id}” występuje w ${name} więcej niż raz.`, id);
      ids.set(id, { target, external, type: attr(node, '', 'Type') ?? '' });
      if (!external) {
        const resolved = resolveTarget(source, target);
        if (!parts.has(resolved) && !lowerNames.has(resolved.toLowerCase())) add('relationships', 'relationship-target-missing', name, `Relacja „${id}” w ${name} wskazuje nieistniejącą część ${resolved}.`, `${id}->${resolved}`);
      }
    }
    relIds.set(name, ids);
  }
  for (const [name, tree] of trees) {
    if (name.endsWith('.rels') || name === '[Content_Types].xml') continue;
    const dir = dirOf(name);
    const file = name.slice(name.lastIndexOf('/') + 1);
    const ids = relIds.get(`${dir ? `${dir}/` : ''}_rels/${file}.rels`);
    for (const node of walk(tree)) {
      for (const a of node.attrs) {
        if (a.ns !== NS.r || a.value === '') continue;
        if (!ids?.has(a.value)) add('relationships', 'relationship-reference-unresolved', name, `Atrybut r:${a.local}="${a.value}" w ${name} nie ma relacji o tym Id${ids ? '' : ' (część nie ma pliku .rels)'}.`, `${a.local}=${a.value}`);
      }
    }
  }

  // ---- ids and references
  const storyParts = [...trees.keys()].filter((name) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$/i.test(name));
  const bodyStories = storyParts.filter((name) => !/comments\.xml$/i.test(name));

  const seen = new Map<string, string>();
  const unique = (scope: string, id: string, where: string, code: string, label: string): void => {
    const key = `${scope}|${id}`;
    const first = seen.get(key);
    if (first !== undefined) add('ids', code, where, `${label} ${id} występuje więcej niż raz (pierwszy raz w ${first}).`, `${scope}:${id}`);
    else seen.set(key, where);
  };

  const paraIdsOf = new Map<string, Set<string>>();
  for (const name of storyParts) {
    const tree = trees.get(name)!;
    const own = new Set<string>();
    paraIdsOf.set(name, own);
    for (const node of walk(tree)) {
      if (node.ns === NS.w && node.local === 'p') {
        const paraId = attr(node, NS.w14, 'paraId');
        if (paraId !== undefined) {
          const value = hex(paraId);
          if (value === undefined || paraId.length !== 8) add('ids', 'paraid-malformed', name, `w14:paraId „${paraId}” nie jest ośmiocyfrową liczbą szesnastkową.`, paraId);
          else if (value === 0 || value >= 0x80000000) add('ids', 'paraid-out-of-range', name, `w14:paraId ${paraId} jest poza zakresem 00000001..7FFFFFFF.`, paraId);
          unique('paraId', paraId.toUpperCase(), name, 'paraid-duplicate', 'w14:paraId');
          own.add(paraId.toUpperCase());
        }
        const textId = attr(node, NS.w14, 'textId');
        if (textId !== undefined) {
          const value = hex(textId);
          if (value === undefined || value >= 0x80000000) add('ids', 'textid-out-of-range', name, `w14:textId „${textId}” jest poza zakresem poniżej 80000000.`, textId);
        }
      }
      if (node.ns === NS.w && REVISION_ELEMENTS.has(node.local)) {
        const id = wAttr(node, 'id');
        if (id !== undefined) unique('revision', id, name, 'revision-id-duplicate', `Identyfikator zmiany (w:${node.local} w:id)`);
      }
      if (isW(node, 'bookmarkStart')) {
        const id = wAttr(node, 'id');
        if (id !== undefined) unique('bookmark', id, name, 'bookmark-id-duplicate', 'Identyfikator zakładki');
      }
      if (isW(node, 'sdtPr')) {
        for (const child of node.children) if (isW(child, 'id')) unique('sdt', wAttr(child, 'val') ?? '', name, 'sdt-id-duplicate', 'Identyfikator kontrolki treści');
      }
      if (node.ns === NS.wp && node.local === 'docPr') {
        let inFallback = false;
        for (let up = node.parent; up; up = up.parent) if (up.ns === NS.mc && up.local === 'Fallback') inFallback = true;
        const id = attr(node, '', 'id');
        if (id !== undefined && !inFallback) unique('docPr', id, name, 'docpr-id-duplicate', 'Identyfikator rysunku (wp:docPr)');
      }
    }
  }
  // bookmarks: every end closes a start of the same part, every start has an end
  for (const name of storyParts) {
    const starts = new Set<string>();
    const ends = new Set<string>();
    for (const node of walk(trees.get(name)!)) {
      if (isW(node, 'bookmarkStart')) starts.add(wAttr(node, 'id') ?? '');
      if (isW(node, 'bookmarkEnd')) ends.add(wAttr(node, 'id') ?? '');
    }
    for (const id of starts) if (!ends.has(id)) add('references', 'bookmark-start-without-end', name, `Zakładka ${id} ma początek bez końca.`, id);
    for (const id of ends) if (!starts.has(id)) add('references', 'bookmark-end-without-start', name, `Zakładka ${id} ma koniec bez początku.`, id);
  }

  // complex fields (w:fldChar begin/separate/end): balanced within every independent story flow
  const isFieldScopeBoundary = (node: XNode): boolean =>
    (node.ns === NS.w && (node.local === 'txbxContent' || node.local === 'footnote' || node.local === 'endnote' || node.local === 'comment')) ||
    (node.ns === NS.mc && (node.local === 'Choice' || node.local === 'Fallback'));
  for (const name of storyParts) {
    const checkFieldScope = (root: XNode): void => {
      const stack: Array<{ hasSeparate: boolean }> = [];
      const visit = (node: XNode): void => {
        if (node !== root && isFieldScopeBoundary(node)) {
          checkFieldScope(node);
          return;
        }
        if (isW(node, 'fldChar')) {
          const kind = wAttr(node, 'fldCharType');
          if (kind === 'begin') {
            stack.push({ hasSeparate: false });
          } else if (kind === 'separate') {
            if (stack.length === 0) {
              add('references', 'field-separate-without-begin', name, `Znacznik w:fldCharType="separate" w ${name} bez otwierającego begin.`, 'separate-without-begin');
            } else if (stack[stack.length - 1]!.hasSeparate) {
              add('references', 'field-duplicate-separate', name, `Powtórzony znacznik w:fldCharType="separate" w jednym polu w ${name}.`, 'duplicate-separate');
            } else {
              stack[stack.length - 1]!.hasSeparate = true;
            }
          } else if (kind === 'end') {
            if (stack.length === 0) {
              add('references', 'field-end-without-begin', name, `Znacznik w:fldCharType="end" w ${name} bez otwierającego begin.`, 'end-without-begin');
            } else {
              stack.pop();
            }
          }
        }
        for (const child of node.children) visit(child);
      };
      visit(root);
      for (let i = 0; i < stack.length; i += 1) {
        add('references', 'field-begin-without-end', name, `Niezamknięte pole w:fldCharType="begin" bez zamykającego end w ${name}.`, 'begin-without-end');
      }
    };
    checkFieldScope(trees.get(name)!);
  }

  // comments: both ways
  const commentsPart = [...trees.keys()].find((name) => /^word\/comments\.xml$/i.test(name));
  const commentIds = new Set<string>();
  const commentParaIds = new Set<string>();
  if (commentsPart) {
    for (const node of walk(trees.get(commentsPart)!)) {
      if (isW(node, 'comment')) {
        const id = wAttr(node, 'id') ?? '';
        if (commentIds.has(id)) add('ids', 'comment-id-duplicate', commentsPart, `Komentarz o w:id ${id} występuje więcej niż raz.`, id);
        commentIds.add(id);
      }
    }
    for (const id of paraIdsOf.get(commentsPart) ?? []) commentParaIds.add(id);
  }
  // A comment range starts and ends in the SAME story (document, header, footer, footnotes, endnotes): a start in
  // document.xml and an end in header1.xml is not a range. R7a-B5: checked per story, not pooled.
  const referenced = { start: new Set<string>(), end: new Set<string>(), ref: new Set<string>() };
  const rangesIn = new Map<string, { start: Set<string>; end: Set<string> }>();
  for (const name of bodyStories) {
    const here = { start: new Set<string>(), end: new Set<string>() };
    rangesIn.set(name, here);
    for (const node of walk(trees.get(name)!)) {
      const id = wAttr(node, 'id');
      if (id === undefined) continue;
      if (isW(node, 'commentRangeStart')) { referenced.start.add(id); here.start.add(id); }
      if (isW(node, 'commentRangeEnd')) { referenced.end.add(id); here.end.add(id); }
      if (isW(node, 'commentReference')) referenced.ref.add(id);
    }
  }
  for (const [kind, set] of Object.entries(referenced)) {
    for (const id of set) if (!commentIds.has(id)) add('references', 'comment-reference-dangling', 'word/document.xml', `Znacznik komentarza (${kind}) o w:id ${id} nie ma komentarza w comments.xml.`, `${kind}:${id}`);
  }
  for (const id of commentIds) {
    if (!referenced.ref.has(id)) add('references', 'comment-without-reference', commentsPart ?? '', `Komentarz ${id} nie ma znacznika w:commentReference w żadnej części treści.`, id);
  }
  for (const [name, here] of rangesIn) {
    for (const id of here.start) if (!here.end.has(id)) add('references', 'comment-range-without-end', name, `Zakres komentarza ${id} ma początek bez końca w tej samej części (${name}).`, id);
    for (const id of here.end) if (!here.start.has(id)) add('references', 'comment-range-without-start', name, `Zakres komentarza ${id} ma koniec bez początku w tej samej części (${name}).`, id);
  }

  // threading parts
  const durable = new Map<string, string>();
  for (const [name, tree] of trees) {
    const lower = name.toLowerCase();
    if (lower === 'word/commentsextended.xml') {
      for (const node of walk(tree)) {
        if (node.ns !== NS.w15 || node.local !== 'commentEx') continue;
        for (const field of ['paraId', 'paraIdParent'] as const) {
          const value = attr(node, NS.w15, field)?.toUpperCase();
          if (value !== undefined && !commentParaIds.has(value)) add('references', 'threading-paraid-unresolved', name, `commentsExtended: ${field} ${value} nie jest w14:paraId akapitu żadnego komentarza.`, `${field}:${value}`);
        }
      }
    }
    if (lower === 'word/commentsids.xml') {
      for (const node of walk(tree)) {
        if (node.ns !== NS.w16cid || node.local !== 'commentId') continue;
        const paraId = attr(node, NS.w16cid, 'paraId')?.toUpperCase();
        const durableId = attr(node, NS.w16cid, 'durableId')?.toUpperCase();
        if (paraId !== undefined && !commentParaIds.has(paraId)) add('references', 'threading-paraid-unresolved', name, `commentsIds: paraId ${paraId} nie jest w14:paraId akapitu żadnego komentarza.`, `paraId:${paraId}`);
        if (durableId !== undefined) {
          const value = hex(durableId);
          if (value === undefined || value >= 0x7fffffff) add('ids', 'durableid-out-of-range', name, `durableId ${durableId} jest poza zakresem poniżej 7FFFFFFF.`, durableId);
          if (durable.has(durableId)) add('ids', 'durableid-duplicate', name, `durableId ${durableId} występuje więcej niż raz.`, durableId);
          durable.set(durableId, paraId ?? '');
        }
      }
    }
  }
  for (const [name, tree] of trees) {
    if (name.toLowerCase() !== 'word/commentsextensible.xml') continue;
    for (const node of walk(tree)) {
      if (node.ns !== NS.w16cex || node.local !== 'commentExtensible') continue;
      const id = attr(node, NS.w16cex, 'durableId')?.toUpperCase();
      if (id !== undefined && !durable.has(id)) add('references', 'threading-durableid-unresolved', name, `commentsExtensible: durableId ${id} nie ma wpisu w commentsIds.`, id);
    }
  }

  // notes: both ways
  for (const [partRe, definition, reference, label] of [
    [/^word\/footnotes\.xml$/i, 'footnote', 'footnoteReference', 'przypis dolny'],
    [/^word\/endnotes\.xml$/i, 'endnote', 'endnoteReference', 'przypis końcowy'],
  ] as const) {
    const notesPart = [...trees.keys()].find((name) => partRe.test(name));
    const defined = new Set<string>();
    const normal = new Set<string>();
    if (notesPart) {
      for (const node of walk(trees.get(notesPart)!)) {
        if (!isW(node, definition)) continue;
        const id = wAttr(node, 'id') ?? '';
        if (defined.has(id)) add('ids', 'note-id-duplicate', notesPart, `${label} o w:id ${id} występuje więcej niż raz.`, id);
        defined.add(id);
        if (wAttr(node, 'type') === undefined || wAttr(node, 'type') === 'normal') normal.add(id);
      }
    }
    const used = new Set<string>();
    for (const name of bodyStories) {
      if (name === notesPart) continue;
      for (const node of walk(trees.get(name)!)) if (isW(node, reference)) used.add(wAttr(node, 'id') ?? '');
    }
    for (const id of used) if (!defined.has(id)) add('references', 'note-reference-dangling', notesPart ?? 'word/document.xml', `Odwołanie do przypisu (${label}) ${id} nie ma treści w ${notesPart ?? 'pakiecie'}.`, id);
    for (const id of normal) if (!used.has(id)) add('references', 'note-without-reference', notesPart ?? '', `Treść przypisu (${label}) ${id} nie ma odwołania w tekście.`, id);
  }

  // ---- namespaces
  for (const [name, tree] of trees) {
    if (name.endsWith('.rels') || name === '[Content_Types].xml') continue;
    const ignorable = (attr(tree, NS.mc, 'Ignorable') ?? '').split(/\s+/).filter(Boolean);
    const ignorableNs = new Set<string>();
    for (const prefix of ignorable) {
      if (!tree.declared.has(prefix)) add('namespaces', 'ignorable-prefix-not-declared-on-root', name, `mc:Ignorable wymienia prefiks „${prefix}”, który nie jest zadeklarowany na elemencie głównym ${name}.`, prefix);
      else ignorableNs.add(tree.scope.get(prefix)!);
    }
    for (const node of walk(tree)) {
      if (node.ns === NS.mc && node.local === 'Choice') {
        for (const prefix of (attr(node, '', 'Requires') ?? '').split(/\s+/).filter(Boolean)) {
          if (!node.scope.has(prefix)) add('namespaces', 'choice-requires-unresolved', name, `mc:Choice Requires="${prefix}": prefiks nie jest zadeklarowany.`, prefix);
        }
      }
      const required = new Set<string>();
      for (let up: XNode | undefined = node; up; up = up.parent) {
        if (up.ns === NS.mc && up.local === 'Choice') for (const prefix of (attr(up, '', 'Requires') ?? '').split(/\s+/).filter(Boolean)) {
          const uri = up.scope.get(prefix);
          if (uri) required.add(uri);
        }
      }
      // A part written entirely in an extension namespace (commentsExtended, commentsIds, ...) needs no mc:Ignorable: it is that vocabulary.
      const covered = (uri: string): boolean => ignorableNs.has(uri) || required.has(uri) || MC_REQUIRES_EXEMPT.has(uri) || tree.ns === uri;
      if (node.ns && EXTENSION_NAMESPACE.test(node.ns) && !covered(node.ns)) {
        add('namespaces', 'extension-element-not-ignorable', name, `Element <${node.prefix}:${node.local}> z przestrzeni nazw rozszerzenia Worda (${node.ns}) nie jest objęty mc:Ignorable elementu głównego ${name}.`, `${node.ns}#${node.local}`);
      }
      for (const a of node.attrs) {
        if (a.ns && EXTENSION_NAMESPACE.test(a.ns) && !covered(a.ns)) {
          add('namespaces', 'extension-attribute-not-ignorable', name, `Atrybut ${a.prefix}:${a.local} z przestrzeni nazw rozszerzenia Worda (${a.ns}) nie jest objęty mc:Ignorable elementu głównego ${name}.`, `${a.ns}#${a.local}`);
        }
      }
    }
  }

  return findings;
}

/** The findings of `output` that `original` did not already have (same code, part and identity). */
export function newFindings(original: readonly Finding[], output: readonly Finding[]): Finding[] {
  const known = new Set(original.map((finding) => finding.key));
  return output.filter((finding) => !known.has(finding.key));
}

export const describeFindings = (findings: readonly Finding[]): string => findings.map((finding) => `[${finding.check}/${finding.code}] ${finding.detail}`).join('\n');

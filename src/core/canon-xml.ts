/**
 * Kanonizacja XML pakietu .docx do porownan "kanonicznych" (R0 planu folio).
 *
 * Port `canon.py` z sondy porownawczej silnikow. Plik jest czysty (bez zapisu, bez JSZip): przyjmuje teksty XML albo
 * mapy czesci pakietu (nazwa -> bajty), wiec moze sluzyc zarowno testom bramki silnika, jak pozniejszemu straznikowi
 * zasiegu zmiany (R2). Nie zmienia niczego na sciezce produkcyjnej.
 *
 * NORMALIZACJA (dokladnie to i nic wiecej):
 *  N1. Nazwy elementow i atrybutow w notacji przestrzeni nazw ({uri}nazwa); prefiksy nie maja znaczenia.
 *  N2. Atrybuty sa sortowane alfabetycznie; deklaracje xmlns:* nie sa atrybutami.
 *  N3. Pomijane atrybuty: wszystkie `w:rsid*` (rsidR, rsidRPr, rsidRDefault, rsidP, rsidDel, rsidTr, rsidSect ...),
 *      `w14:paraId`, `w14:textId` i `xml:space`.
 *  N4. `w:rPr` jest porownywany jako ZBIOR kanonicznych dzieci (kolejnosc wlasciwosci bez znaczenia). Pusty `w:rPr`,
 *      `w:pPr`, `w:trPr` i `w:tcPr` rowna sie brakowi.
 *  N5. Podzial przebiegow: sasiednie fragmenty tekstu (`w:t` albo `w:delText`) o identycznym kanonicznym `rPr`,
 *      lezace w tym samym kontenerze (akapit / ta sama `w:ins`, `w:del`, hiperlacze ...), sa sklejane. Puste przebiegi
 *      i puste `w:t` sa pomijane.
 *  N6. Kazdy element nietekstowy przebiegu (`w:tab`, `w:br`, `w:footnoteReference`, `w:fldChar`, `w:instrText`,
 *      `w:drawing`, `w:sym`, `w:commentReference` ...) jest osobna pozycja (rPr przebiegu + kanoniczny XML elementu);
 *      kolejnosc MA znaczenie.
 *  N7. Elementy poziomu akapitu (zakladki, `w:commentRangeStart/End`, `w:ins`/`w:del` z `w:id`, `w:author`, `w:date`,
 *      hiperlacza, `w:sdt`) sa pozycjami w kolejnosci dokumentu i NIE sa normalizowane (identyfikator zmiany MA
 *      znaczenie), chyba ze wlaczono `ignoreComments` (pomija znaczniki komentarzy) albo `ignoreRevIds` (pomija `w:id`
 *      na `w:ins`/`w:del`/`w:moveFrom`/`w:moveTo`).
 *  N8. Biale znaki miedzy elementami strukturalnymi nie sa porownywane; tekst w `w:t`, `w:delText`, `w:instrText` jest
 *      porownywany co do znaku.
 *  N9. Atrybut `mc:Ignorable` (lista prefiksow) jest porownywany jako zbior.
 *  Nic innego nie jest normalizowane: wlasciwosci akapitu, numeracja (`w:numPr`), tabele (tblPr, tblGrid, trPr, tcPr),
 *  `w:sectPr`, style i kolejnosc elementow musza byc identyczne.
 *
 * Widoki (`view`): `raw` (domyslny) zostawia znaczniki zmian jako pozycje OPEN/CLOSE; `after` pokazuje tresc tak,
 * jakby wszystkie zmiany przyjeto; `before` jakby wszystkie odrzucono.
 */
import { SaxesParser } from 'saxes';
import { decodeXmlBytes } from './xml-text';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const XML = 'http://www.w3.org/XML/1998/namespace';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
const SHORT: Record<string, string> = {
  [W]: 'w',
  [W14]: 'w14',
  [W15]: 'w15',
  [XML]: 'xml',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships': 'r',
  'http://schemas.openxmlformats.org/markup-compatibility/2006': 'mc',
};

export interface XmlElement {
  /** Nazwa w notacji Clarka: `{uri}lokalna` albo sama nazwa lokalna. */
  tag: string;
  attrs: Array<[string, string]>;
  children: XmlElement[];
  /** Polaczony tekst wezlow tekstowych bezposrednio w elemencie (istotny tylko dla w:t, w:delText, w:instrText). */
  text: string;
  /** R7a-C3: zawartosc w kolejnosci dokumentu: kolejne wezly tekstowe (scalone) i elementy potomne. */
  order?: Array<string | XmlElement>;
}

const clark = (uri: string, local: string): string => (uri ? `{${uri}}${local}` : local);
const q = (name: string): string => `{${W}}${name}`;

function short(tag: string): string {
  if (!tag.startsWith('{')) return tag;
  const end = tag.indexOf('}');
  const uri = tag.slice(1, end);
  const local = tag.slice(end + 1);
  return `${SHORT[uri] ?? `{${uri}}`}${SHORT[uri] ? ':' : ''}${local}`;
}

export function parseXml(xml: string): XmlElement {
  const parser = new SaxesParser({ xmlns: true });
  const stack: XmlElement[] = [];
  let root: XmlElement | undefined;
  parser.on('opentag', (tag) => {
    const attrs: Array<[string, string]> = [];
    for (const attribute of Object.values(tag.attributes)) {
      if (attribute.uri === XMLNS || attribute.prefix === 'xmlns' || attribute.name === 'xmlns') continue;
      attrs.push([clark(attribute.uri, attribute.local), attribute.value]);
    }
    const element: XmlElement = { tag: clark(tag.uri, tag.local), attrs, children: [], text: '', order: [] };
    if (stack.length) {
      const parent = stack[stack.length - 1];
      parent.children.push(element);
      parent.order!.push(element);
    } else root = element;
    stack.push(element);
  });
  parser.on('closetag', () => {
    stack.pop();
  });
  const addText = (text: string) => {
    if (!stack.length) return;
    const top = stack[stack.length - 1];
    top.text += text;
    const last = top.order![top.order!.length - 1];
    if (typeof last === 'string') top.order![top.order!.length - 1] = last + text;
    else top.order!.push(text);
  };
  parser.on('text', addText);
  parser.on('cdata', addText);
  parser.write(xml.charCodeAt(0) === 0xfeff ? xml.slice(1) : xml).close();
  if (!root) throw new Error('Pusty dokument XML.');
  return root;
}

function ignoredAttr(name: string): boolean {
  if (name.startsWith(`{${W}}rsid`)) return true;
  return name === `{${W14}}paraId` || name === `{${W14}}textId` || name === `{${XML}}space`;
}

const TEXTY = new Set([q('t'), q('delText'), q('instrText'), q('delInstrText')]);
const EMPTY_AS_ABSENT = new Set([q('rPr'), q('pPr'), q('trPr'), q('tcPr')]);
const WRAPPERS = new Set([q('ins'), q('del'), q('moveFrom'), q('moveTo'), q('hyperlink'), q('smartTag'), q('fldSimple'), q('sdt'), q('sdtContent'), q('customXml')]);
const REV = new Set([q('ins'), q('del'), q('moveFrom'), q('moveTo')]);
const COMMENT_MARKS = new Set([q('commentRangeStart'), q('commentRangeEnd')]);
const CONTAINERS = new Set([q('footnote'), q('endnote'), q('comment')]);

function canonAttrs(el: XmlElement, dropAttrs: readonly string[] = []): Array<[string, string]> {
  return el.attrs
    .filter(([name]) => !ignoredAttr(name) && !dropAttrs.includes(short(name)))
    .map(([name, value]): [string, string] => [short(name), short(name) === 'mc:Ignorable' ? value.split(/\s+/).filter(Boolean).sort().join(' ') : value])
    .sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : a[1] < b[1] ? -1 : a[1] > b[1] ? 1 : 0));
}

/** Kanoniczny zapis elementu (N1-N4, N8). Pusty ciag oznacza "brak" dla pustych rPr/pPr/trPr/tcPr. */
export function canonicalizeElement(el: XmlElement, dropAttrs: readonly string[] = [], allText = false, preserve = false): string {
  if (EMPTY_AS_ABSENT.has(el.tag) && el.children.length === 0 && el.attrs.length === 0) return '';
  const attrs = canonAttrs(el, dropAttrs);
  if (allText && el.order) {
    // R7a-C3: the content in document order, every text node included (a foreign element is compared as the content it is).
    // R7a-D2: names, attribute values and text are written as JSON strings, so no text can imitate markup (a w:t that holds
    // "</><w:t>" is one text node, not two elements); whitespace between child elements is layout only where
    // xml:space="preserve" is not in scope (set on this element or an ancestor, "default" turns it off again).
    const space = el.attrs.find(([name]) => name === `{${XML}}space`)?.[1];
    const keep = space === 'preserve' ? true : space === 'default' ? false : preserve;
    const layoutOnly = el.children.length > 0 && !keep;
    const head = `<${JSON.stringify(short(el.tag))}${attrs.map(([k, v]) => ` ${JSON.stringify(k)}=${JSON.stringify(v)}`).join('')}>`;
    const parts: string[] = [];
    for (const node of el.order) {
      if (typeof node === 'string') {
        if (!(layoutOnly && node.trim() === '')) parts.push(`\u0001${JSON.stringify(node)}`);
      } else {
        const kid = canonicalizeElement(node, [], true, keep);
        if (kid !== '') parts.push(kid);
      }
    }
    if (EMPTY_AS_ABSENT.has(el.tag) && parts.length === 0 && attrs.length === 0) return '';
    if (el.tag === q('rPr')) parts.sort();
    return `${head}${parts.join('')}</>`;
  }
  const head = `<${short(el.tag)}${attrs.map(([k, v]) => ` ${k}="${v}"`).join('')}>`;
  let kids = el.children.map((child) => canonicalizeElement(child)).filter((kid) => kid !== '');
  if (el.tag === q('rPr')) kids = [...kids].sort();
  if (EMPTY_AS_ABSENT.has(el.tag) && kids.length === 0 && attrs.length === 0) return '';
  const text = TEXTY.has(el.tag) ? el.text : '';
  return `${head}${text}${kids.join('')}</>`;
}

/** Kanoniczny zapis calego korzenia czesci (bez sklejania przebiegow). Uzywany do porownan czesci innych niz document.xml. */
export function canonicalizeXml(xml: string): string {
  return canonicalizeElement(parseXml(xml));
}

const rprOf = (run: XmlElement): string => {
  const rPr = run.children.find((child) => child.tag === q('rPr'));
  return rPr ? canonicalizeElement(rPr) : '';
};

export type CanonItem = readonly [kind: 'T' | 'D' | 'X' | 'OPEN' | 'CLOSE', a: string, b: string];
export type CanonBlock =
  | { kind: 'P'; ppr: string; items: CanonItem[] }
  | { kind: 'TBL'; pr: string; grid: string; rows: Array<{ pr: string; cells: Array<{ pr: string; blocks: CanonBlock[] }> }> }
  | { kind: 'SDT'; pr: string; blocks: CanonBlock[] }
  /** Kontener notatki/komentarza (w:footnote, w:endnote, w:comment): naglowek (nazwa + atrybuty) i akapity w srodku. Rozszerzenie wzgledem canon.py. */
  | { kind: 'C'; head: string; blocks: CanonBlock[] }
  | { kind: 'E'; xml: string };

export type CanonView = 'raw' | 'before' | 'after';
export interface CanonOptions {
  /** Pomija w:commentRangeStart/End i w:commentReference. */
  ignoreComments?: boolean;
  /** Pomija w:id na w:ins/w:del/w:moveFrom/w:moveTo. */
  ignoreRevIds?: boolean;
  view?: CanonView;
}

function paragraphItems(p: XmlElement, opt: CanonOptions): CanonItem[] {
  let items: CanonItem[] = [];
  const pushText = (kind: 'T' | 'D', rpr: string, text: string) => {
    if (text === '') return;
    const last = items[items.length - 1];
    if (last && last[0] === kind && last[1] === rpr) items[items.length - 1] = [kind, rpr, last[2] + text];
    else items.push([kind, rpr, text]);
  };
  const walk = (parent: readonly XmlElement[]) => {
    for (const el of parent) {
      if (el.tag === q('pPr')) continue;
      if (el.tag === q('r')) {
        const rpr = rprOf(el);
        for (const c of el.children) {
          if (c.tag === q('rPr')) continue;
          if (c.tag === q('t')) pushText('T', rpr, c.text);
          else if (c.tag === q('delText')) pushText('D', rpr, c.text);
          else if (c.tag === q('commentReference') && opt.ignoreComments) continue;
          else items.push(['X', rpr, canonicalizeElement(c)]);
        }
      } else if (WRAPPERS.has(el.tag)) {
        const view = opt.view ?? 'raw';
        if (REV.has(el.tag) && view !== 'raw') {
          const inserted = el.tag === q('ins') || el.tag === q('moveTo');
          if (inserted === (view === 'after')) {
            // Tresc widoczna w tym widoku: w:delText liczymy jak w:t.
            const mark = items.length;
            walk(el.children);
            for (let i = mark; i < items.length; i += 1) {
              if (items[i][0] === 'D') items[i] = ['T', items[i][1], items[i][2]];
            }
            const merged: CanonItem[] = [];
            for (const item of items) {
              const last = merged[merged.length - 1];
              if (last && item[0] === 'T' && last[0] === 'T' && last[1] === item[1]) merged[merged.length - 1] = ['T', item[1], last[2] + item[2]];
              else merged.push(item);
            }
            items = merged;
          }
          continue;
        }
        const drop = opt.ignoreRevIds && REV.has(el.tag) ? ['w:id'] : [];
        const attrs = canonAttrs(el, drop);
        const props = el.children.filter((c) => c.tag === q('sdtPr') || c.tag === q('sdtEndPr')).map((c) => canonicalizeElement(c)).join('');
        items.push(['OPEN', short(el.tag), JSON.stringify(attrs) + props]);
        walk(el.children.filter((c) => c.tag !== q('sdtPr') && c.tag !== q('sdtEndPr')));
        items.push(['CLOSE', short(el.tag), '']);
      } else if (COMMENT_MARKS.has(el.tag) && opt.ignoreComments) {
        continue;
      } else {
        items.push(['X', '', canonicalizeElement(el)]);
      }
    }
  };
  walk(p.children);
  return items;
}

function blocksOf(children: readonly XmlElement[], opt: CanonOptions): CanonBlock[] {
  const out: CanonBlock[] = [];
  for (const el of children) {
    if (el.tag === q('p')) {
      const ppr = el.children.find((c) => c.tag === q('pPr'));
      out.push({ kind: 'P', ppr: ppr ? canonicalizeElement(ppr) : '', items: paragraphItems(el, opt) });
    } else if (el.tag === q('tbl')) {
      const rows = el.children
        .filter((c) => c.tag === q('tr'))
        .map((tr) => {
          const trPr = tr.children.find((c) => c.tag === q('trPr'));
          const cells = tr.children
            .filter((c) => c.tag === q('tc'))
            .map((tc) => {
              const tcPr = tc.children.find((c) => c.tag === q('tcPr'));
              return { pr: tcPr ? canonicalizeElement(tcPr) : '', blocks: blocksOf(tc.children.filter((c) => c.tag !== q('tcPr')), opt) };
            });
          return { pr: trPr ? canonicalizeElement(trPr) : '', cells };
        });
      const tblPr = el.children.find((c) => c.tag === q('tblPr'));
      const tblGrid = el.children.find((c) => c.tag === q('tblGrid'));
      out.push({ kind: 'TBL', pr: tblPr ? canonicalizeElement(tblPr) : '', grid: tblGrid ? canonicalizeElement(tblGrid) : '', rows });
    } else if (el.tag === q('sdt')) {
      const content = el.children.find((c) => c.tag === q('sdtContent'));
      out.push({ kind: 'SDT', pr: el.children.filter((c) => c.tag !== q('sdtContent')).map((c) => canonicalizeElement(c)).join(''), blocks: blocksOf(content ? content.children : [], opt) });
    } else if (CONTAINERS.has(el.tag)) {
      out.push({ kind: 'C', head: `<${short(el.tag)}${canonAttrs(el).map(([k, v]) => ` ${k}="${v}"`).join('')}>`, blocks: blocksOf(el.children, opt) });
    } else {
      const xml = canonicalizeElement(el);
      if (xml) out.push({ kind: 'E', xml });
    }
  }
  return out;
}

/** Kanoniczne bloki czesci: dla word/document.xml dzieci w:body, dla pozostalych czesci dzieci korzenia. */
export function canonicalizeBlocks(xml: string, opt: CanonOptions = {}): CanonBlock[] {
  const root = parseXml(xml);
  if (root.tag === q('document')) {
    const body = root.children.find((c) => c.tag === q('body'));
    return blocksOf(body ? body.children : [], opt);
  }
  return blocksOf(root.children, opt);
}

type FlatEntry = [path: string, value: string];

function flat(blocks: readonly CanonBlock[], prefix = ''): FlatEntry[] {
  const out: FlatEntry[] = [];
  blocks.forEach((block, i) => {
    const path = `${prefix}${i}`;
    if (block.kind === 'P') {
      out.push([`${path}:P.pPr`, block.ppr]);
      out.push([`${path}:P.items`, JSON.stringify(block.items)]);
    } else if (block.kind === 'TBL') {
      out.push([`${path}:TBL.pr`, JSON.stringify([block.pr, block.grid])]);
      block.rows.forEach((row, ri) => {
        out.push([`${path}:r${ri}.trPr`, row.pr]);
        row.cells.forEach((cell, ci) => {
          out.push([`${path}:r${ri}c${ci}.tcPr`, cell.pr]);
          out.push(...flat(cell.blocks, `${path}:r${ri}c${ci}/`));
        });
      });
    } else if (block.kind === 'SDT') {
      out.push([`${path}:SDT.pr`, block.pr]);
      out.push(...flat(block.blocks, `${path}/`));
    } else if (block.kind === 'C') {
      out.push([`${path}:C.head`, block.head]);
      out.push(...flat(block.blocks, `${path}/`));
    } else {
      out.push([`${path}:E`, block.xml]);
    }
  });
  return out;
}

export interface CanonDiff {
  equal: boolean;
  nDiffs: number;
  diffs: Array<{ where: string; a: string; b: string }>;
}

/** Porownanie kanonicznych blokow; `where` wskazuje akapit/komorke (np. `3:P.items`, `5:r1c0.tcPr`). */
export function diffCanonical(a: readonly CanonBlock[], b: readonly CanonBlock[], limit = 6): CanonDiff {
  const fa = flat(a);
  const fb = flat(b);
  const diffs: CanonDiff['diffs'] = [];
  if (fa.length !== fb.length) diffs.push({ where: 'struktura', a: `pozycji: ${fa.length}`, b: `pozycji: ${fb.length}` });
  for (let i = 0; i < Math.min(fa.length, fb.length); i += 1) {
    const [pa, va] = fa[i];
    const [pb, vb] = fb[i];
    if (pa !== pb || va !== vb) diffs.push({ where: pa === pb ? pa : `${pa} / ${pb}`, a: va, b: vb });
  }
  return { equal: diffs.length === 0, nDiffs: diffs.length, diffs: diffs.slice(0, limit) };
}

/** Skrot: kanoniczne porownanie dwoch tekstow XML tej samej czesci. */
export function compareParts(a: string, b: string, opt: CanonOptions = {}): CanonDiff {
  return diffCanonical(canonicalizeBlocks(a, opt), canonicalizeBlocks(b, opt));
}

/** Oczekiwany stan po przyjeciu: zamiana pierwszego wystapienia `oldText` w jednej pozycji tekstowej (po N5). */
export function replaceTextInBlocks(blocks: readonly CanonBlock[], oldText: string, newText: string): CanonBlock[] {
  let done = false;
  const fix = (list: readonly CanonBlock[]): CanonBlock[] =>
    list.map((block): CanonBlock => {
      if (block.kind === 'P' && !done) {
        const items = block.items.map((item): CanonItem => {
          if (item[0] === 'T' && !done && item[2].includes(oldText)) {
            done = true;
            return ['T', item[1], item[2].replace(oldText, newText)];
          }
          return item;
        });
        return { ...block, items };
      }
      if (block.kind === 'TBL') return { ...block, rows: block.rows.map((row) => ({ ...row, cells: row.cells.map((cell) => ({ ...cell, blocks: fix(cell.blocks) })) })) };
      if (block.kind === 'SDT' || block.kind === 'C') return { ...block, blocks: fix(block.blocks) };
      return block;
    });
  const result = fix(blocks);
  if (!done) throw new Error(`nie znaleziono tekstu do zamiany w jednej pozycji: ${oldText}`);
  return result;
}

/** Widoczny tekst akapitow (w tabelach i kontrolkach tresci tez) w danym widoku; tabulator jako \t. */
export function visibleParagraphTexts(xml: string, view: CanonView = 'after'): string[] {
  const out: string[] = [];
  const go = (blocks: readonly CanonBlock[]) => {
    for (const block of blocks) {
      if (block.kind === 'P') {
        out.push(block.items.map((item) => (item[0] === 'T' ? item[2] : item[0] === 'X' && item[2].startsWith('<w:tab') ? '\t' : '')).join(''));
      } else if (block.kind === 'TBL') {
        for (const row of block.rows) for (const cell of row.cells) go(cell.blocks);
      } else if (block.kind === 'SDT' || block.kind === 'C') {
        go(block.blocks);
      }
    }
  };
  go(canonicalizeBlocks(xml, { view, ignoreComments: true }));
  return out;
}

const INVENTORY = new Set([
  'w:tab', 'w:br', 'w:footnoteReference', 'w:endnoteReference', 'w:drawing', 'w:sym', 'w:noBreakHyphen', 'w:fldChar', 'w:instrText',
  'w:bookmarkStart', 'w:hyperlink', 'w:commentRangeStart', 'w:commentReference', 'w:numPr', 'w:tbl', 'w:tr', 'w:tc', 'w:b', 'w:i', 'w:u',
]);

/** Liczba elementow nietekstowych w czesci (do liczby "utraconych elementow"). */
export function nonTextInventory(xml: string): Record<string, number> {
  const inventory: Record<string, number> = {};
  const visit = (el: XmlElement) => {
    const name = short(el.tag);
    if (INVENTORY.has(name)) inventory[name] = (inventory[name] ?? 0) + 1;
    el.children.forEach(visit);
  };
  visit(parseXml(xml));
  return Object.fromEntries(Object.entries(inventory).sort(([a], [b]) => (a < b ? -1 : 1)));
}

/** Czesci pakietu: nazwa wpisu ZIP -> bajty. */
export type PackageParts = Map<string, Uint8Array>;

export interface PackageDiff {
  missing: string[];
  added: string[];
  byteDiff: string[];
  /** Czesci rozne po kanonizacji calego korzenia (bez sklejania przebiegow); niepoprawny XML liczy sie jako roznica. */
  canonDiff: string[];
  same: number;
}

const bytesEqual = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((value, i) => value === b[i]);
const decode = (bytes: Uint8Array): string => decodeXmlBytes(bytes, false);

export function diffPackages(a: PackageParts, b: PackageParts): PackageDiff {
  const result: PackageDiff = { missing: [], added: [], byteDiff: [], canonDiff: [], same: 0 };
  for (const name of [...a.keys()].sort()) if (!b.has(name)) result.missing.push(name);
  for (const name of [...b.keys()].sort()) if (!a.has(name)) result.added.push(name);
  for (const name of [...a.keys()].sort()) {
    const left = a.get(name)!;
    const right = b.get(name);
    if (!right) continue;
    if (bytesEqual(left, right)) {
      result.same += 1;
      continue;
    }
    result.byteDiff.push(name);
    if (!/\.(xml|rels)$/i.test(name)) {
      result.canonDiff.push(name);
      continue;
    }
    try {
      if (canonicalizeXml(decode(left)) !== canonicalizeXml(decode(right))) result.canonDiff.push(name);
    } catch {
      result.canonDiff.push(name);
    }
  }
  return result;
}

export interface RevisionInfo {
  part: string;
  kind: string;
  id: string | null;
  author: string | null;
  date: string | null;
  text: string;
  canon: string;
}

const REVISION_KINDS = new Set([
  'w:ins', 'w:del', 'w:moveFrom', 'w:moveTo', 'w:rPrChange', 'w:pPrChange', 'w:sectPrChange', 'w:tblPrChange', 'w:trPrChange', 'w:tcPrChange',
  'w:numberingChange', 'w:cellIns', 'w:cellDel',
]);
const attr = (el: XmlElement, name: string): string | null => el.attrs.find(([key]) => key === name)?.[1] ?? null;

function textOf(el: XmlElement): string {
  let text = '';
  const visit = (node: XmlElement) => {
    if (node.tag === q('t') || node.tag === q('delText')) text += node.text;
    node.children.forEach(visit);
  };
  visit(el);
  return text;
}

/** Wszystkie zmiany sledzone we wszystkich czesciach XML pakietu. */
export function listRevisions(parts: PackageParts): RevisionInfo[] {
  const out: RevisionInfo[] = [];
  for (const name of [...parts.keys()].sort()) {
    if (!name.endsWith('.xml')) continue;
    let root: XmlElement;
    try {
      root = parseXml(decode(parts.get(name)!));
    } catch {
      continue;
    }
    const visit = (el: XmlElement) => {
      const kind = short(el.tag);
      if (REVISION_KINDS.has(kind)) {
        out.push({ part: name, kind, id: attr(el, q('id')), author: attr(el, q('author')), date: attr(el, q('date')), text: textOf(el), canon: canonicalizeElement(el) });
      }
      el.children.forEach(visit);
    };
    visit(root);
  }
  return out;
}

export interface CommentInfo {
  id: string | null;
  author: string | null;
  date: string | null;
  initials: string | null;
  paraId: string | null;
  text: string;
  /** Id komentarza nadrzednego wg word/commentsExtended.xml (w15:paraIdParent). */
  parent: string | null;
  done: string | null;
  anchors: { rangeStart: number; rangeEnd: number; reference: number };
}

/** Komentarze z watkami: rodzic wg commentsExtended po w14:paraId ostatniego akapitu komentarza. */
export function listComments(parts: PackageParts): CommentInfo[] {
  const raw = parts.get('word/comments.xml');
  if (!raw) return [];
  const out: CommentInfo[] = [];
  for (const comment of parseXml(decode(raw)).children.filter((c) => c.tag === q('comment'))) {
    const paragraphs: XmlElement[] = [];
    const collect = (el: XmlElement) => {
      if (el.tag === q('p')) paragraphs.push(el);
      el.children.forEach(collect);
    };
    collect(comment);
    out.push({
      id: attr(comment, q('id')),
      author: attr(comment, q('author')),
      date: attr(comment, q('date')),
      initials: attr(comment, q('initials')),
      paraId: paragraphs.length ? attr(paragraphs[paragraphs.length - 1], `{${W14}}paraId`) : null,
      text: textOf(comment),
      parent: null,
      done: null,
      anchors: { rangeStart: 0, rangeEnd: 0, reference: 0 },
    });
  }
  const extended = parts.get('word/commentsExtended.xml');
  if (extended) {
    const byParaId = new Map(out.filter((c) => c.paraId).map((c) => [c.paraId!.toUpperCase(), c]));
    for (const entry of parseXml(decode(extended)).children) {
      const pid = (attr(entry, `{${W15}}paraId`) ?? '').toUpperCase();
      const parentPid = attr(entry, `{${W15}}paraIdParent`);
      const comment = byParaId.get(pid);
      if (!comment) continue;
      comment.done = attr(entry, `{${W15}}done`);
      const parent = parentPid ? byParaId.get(parentPid.toUpperCase()) : undefined;
      if (parent) comment.parent = parent.id;
    }
  }
  const documentXml = decode(parts.get('word/document.xml') ?? new Uint8Array());
  for (const comment of out) {
    const id = (comment.id ?? '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const count = (tag: string) => documentXml.match(new RegExp(`<w:${tag}\\b[^>]*w:id="${id}"`, 'g'))?.length ?? 0;
    comment.anchors = { rangeStart: count('commentRangeStart'), rangeEnd: count('commentRangeEnd'), reference: count('commentReference') };
  }
  return out;
}

/**
 * Surowe (bajtowe) zapisy NAJWYZSZEGO poziomu elementow zmian `w:ins`/`w:del`/`w:moveFrom`/`w:moveTo` z podanym autorem
 * (albo wszystkie, gdy autor nie jest podany). Wynik to dokladne podciagi `xml`, uzywane do sprawdzenia, czy cudze zmiany
 * sa bajtowo identyczne po zapisie. Wymaga, by XML byl poprawny; zagniezdzone elementy tego samego rodzaju sa liczone.
 */
export function extractRawRevisionElements(xml: string, author?: string): string[] {
  const out: string[] = [];
  const token = /<(\/?)w:(ins|del|moveFrom|moveTo)\b([^>]*?)(\/?)>/g;
  const stack: Array<{ name: string; start: number; attrs: string }> = [];
  let match: RegExpExecArray | null;
  while ((match = token.exec(xml))) {
    const [whole, closing, name, attrs, selfClosing] = match;
    if (!closing) {
      if (selfClosing) {
        if (stack.length === 0 && matchesAuthor(attrs, author)) out.push(whole);
      } else {
        stack.push({ name, start: match.index, attrs });
      }
    } else {
      const open = stack.pop();
      if (open && stack.length === 0 && matchesAuthor(open.attrs, author)) out.push(xml.slice(open.start, match.index + whole.length));
    }
  }
  return out;
}

function matchesAuthor(attrs: string, author?: string): boolean {
  if (author === undefined) return true;
  const found = /\bw:author="([^"]*)"/.exec(attrs);
  return !!found && found[1] === author;
}

/**
 * R7a: the two content checks of the pipeline test, as functions that a unit test can aim at a deliberately broken output.
 *   (g) assistantTraces: the parts of a package that hold the word "Asystent", whatever the encoding of the part;
 *   (h) foreignContent: the tracked changes and comments of authors other than `own`, as a sorted list that two packages
 *       can be compared by. A tracked change is its kind, author, date AND TEXT; a comment is its author, date, body AND
 *       POSITION (the text its range covers, in the order of the story). Run splits, attribute order and empty run
 *       properties do not matter; text inserted by an own author is not part of what a foreign range covers.
 *
 * R7a-B6: the first version matched the XML with regular expressions over text decoded as UTF-8: it saw neither the text
 * of a change nor the range of a comment, and a part stored in UTF-16 was invisible to both checks.
 */
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { decodeXmlBytes } from '../../src/core/xml-text';

export interface ForeignContent {
  revisions: string[];
  comments: string[];
}

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const STORY = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;
const REVISIONS = new Set(['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tcPrChange', 'trPrChange', 'tblGridChange']);
const INSERTIONS = new Set(['ins', 'moveTo']);
const TEXT = new Set(['t', 'delText', 'instrText', 'delInstrText']);

async function partsOf(bytes: Uint8Array): Promise<Map<string, Uint8Array>> {
  const zip = await JSZip.loadAsync(bytes);
  const parts = new Map<string, Uint8Array>();
  for (const entry of Object.values(zip.files)) if (!entry.dir) parts.set(entry.name, await entry.async('uint8array'));
  return parts;
}

const utf16Of = (text: string, bigEndian: boolean): Buffer => {
  const little = Buffer.from(text, 'utf16le');
  return bigEndian ? little.swap16() : little;
};

/** Names of the parts that hold "Asystent": read as declared (BOM or first "<"), and searched as raw UTF-16 either way. */
export async function assistantTraces(bytes: Uint8Array): Promise<string[]> {
  const found: string[] = [];
  for (const [name, content] of await partsOf(bytes)) {
    const buffer = Buffer.from(content);
    const raw = buffer.includes('Asystent') || buffer.includes(utf16Of('Asystent', false)) || buffer.includes(utf16Of('Asystent', true));
    if (raw || /Asystent/.test(decodeXmlBytes(content, false))) found.push(name);
  }
  return found;
}

interface Attributes { [name: string]: { uri: string; local: string; value: string } }
const wAttribute = (attributes: Attributes, local: string): string => Object.values(attributes).find((attribute) => attribute.uri === W && attribute.local === local)?.value ?? '';

/** The text a foreign comment covers, by comment id, over all the stories ("story:text"), and the foreign revisions of a story. */
function readStory(name: string, xml: string, own: readonly string[], covered: Map<string, string>, revisions: string[]): void {
  const parser = new SaxesParser({ xmlns: true });
  const stack: Array<{ w: boolean; local: string; own?: 'insertion' | 'other' }> = [];
  const foreign: Array<{ kind: string; author: string; date: string; text: string }> = [];
  const open = new Map<string, string>();
  let ownInsertions = 0;
  parser.on('opentag', (tag) => {
    const isWord = tag.uri === W;
    const entry: (typeof stack)[number] = { w: isWord, local: tag.local };
    if (isWord && REVISIONS.has(tag.local)) {
      const author = wAttribute(tag.attributes, 'author');
      if (own.includes(author)) {
        entry.own = INSERTIONS.has(tag.local) ? 'insertion' : 'other';
        if (entry.own === 'insertion') ownInsertions += 1;
      } else {
        foreign.push({ kind: tag.local, author, date: wAttribute(tag.attributes, 'date'), text: '' });
      }
    } else if (isWord && foreign.length > 0 && foreign[foreign.length - 1].kind.endsWith('Change')) {
      // a property change: the properties it records are its content (their names; the text of a run split is not)
      for (const change of foreign) if (change.kind.endsWith('Change')) change.text += `<${tag.local}>`;
    }
    if (isWord && tag.local === 'commentRangeStart') open.set(wAttribute(tag.attributes, 'id'), '');
    if (isWord && tag.local === 'commentRangeEnd') {
      const id = wAttribute(tag.attributes, 'id');
      const text = open.get(id);
      if (text !== undefined) {
        covered.set(id, `${covered.get(id) ?? ''}${name}:${text}`);
        open.delete(id);
      }
    }
    stack.push(entry);
  });
  parser.on('closetag', () => {
    const entry = stack.pop();
    if (!entry) return;
    if (entry.w && REVISIONS.has(entry.local)) {
      if (entry.own === 'insertion') ownInsertions -= 1;
      else if (!entry.own) {
        const change = foreign.pop()!;
        revisions.push(`${name}|${change.kind}|${change.author}|${change.date}|${change.text}`);
      }
    }
    if (entry.w && entry.local === 'p') for (const [id, text] of open) open.set(id, `${text}¶`);
  });
  const addText = (text: string): void => {
    const top = stack[stack.length - 1];
    if (!top || !top.w || !TEXT.has(top.local) || ownInsertions > 0) return;
    for (const change of foreign) if (!change.kind.endsWith('Change')) change.text += text;
    for (const [id, covers] of open) open.set(id, covers + text);
  };
  parser.on('text', addText);
  parser.on('cdata', addText);
  parser.write(xml.charCodeAt(0) === 0xfeff ? xml.slice(1) : xml).close();
}

/** Comments: author, date, body (all the text) and position, for the authors that are not `own`. */
function readComments(xml: string, own: readonly string[], covered: ReadonlyMap<string, string>, comments: string[]): void {
  const parser = new SaxesParser({ xmlns: true });
  let current: { id: string; author: string; date: string; body: string } | undefined;
  parser.on('opentag', (tag) => {
    if (tag.uri === W && tag.local === 'comment') {
      current = { id: wAttribute(tag.attributes, 'id'), author: wAttribute(tag.attributes, 'author'), date: wAttribute(tag.attributes, 'date'), body: '' };
    }
  });
  parser.on('closetag', (tag) => {
    if (tag.uri === W && tag.local === 'comment' && current) {
      if (!own.includes(current.author)) comments.push(`${current.author}|${current.date}|${current.body}|${covered.get(current.id) ?? '(no range)'}`);
      current = undefined;
    }
  });
  const addText = (text: string): void => {
    if (current) current.body += text;
  };
  parser.on('text', addText);
  parser.on('cdata', addText);
  parser.write(xml.charCodeAt(0) === 0xfeff ? xml.slice(1) : xml).close();
}

/** The tracked changes and comments of authors other than `own`, each as one sorted line. */
export async function foreignContent(bytes: Uint8Array, own: readonly string[] = ['Asystent']): Promise<ForeignContent> {
  const revisions: string[] = [];
  const comments: string[] = [];
  const covered = new Map<string, string>();
  const parts = await partsOf(bytes);
  for (const [name, content] of parts) if (STORY.test(name)) readStory(name, decodeXmlBytes(content, false), own, covered, revisions);
  const commentsPart = parts.get('word/comments.xml');
  if (commentsPart) readComments(decodeXmlBytes(commentsPart, false), own, covered, comments);
  return { revisions: revisions.sort(), comments: comments.sort() };
}

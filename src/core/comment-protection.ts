/**
 * R3o B5: protection of the comments of other authors and of the assistant against a window save, by identity.
 *
 * Both save guards (the window's story-guard.ts and the hub's editor save) used to compare the comments by author and text
 * alone, so a save could swap the bodies of two assistant comments between their threads, or change an assistant comment's
 * date, and pass. Here every comment whose author is not the lawyer (the assistant is such an author) is read as a fact
 *  - its author, date, initials and text (paragraph by paragraph),
 *  - its anchor in word/document.xml: how many commentRangeStart / commentRangeEnd / commentReference elements carry its
 *    id, the text the range covers as it reads with every tracked change rejected (the lawyer's tracked typing and deleting
 *    inside the range is not a change of the anchor), and its place: where the range starts among the text as it reads with
 *    every tracked change rejected (R3p B5, below),
 *    (a reply without markers of its own reads as anchored where its parent is: the editor writes Word's reply markers),
 *  - its thread: the comment its commentsExtended entry names as parent ('lawyer' for a parent of the lawyer, whose
 *    comments are free, otherwise the parent's author and text),
 *  - its w14:paraId values (the identity the editor and the hub use; w:id is renumbered by the editor and is not an identity;
 *    the anchor is read through it, so a w:id moved to another comment shows as a changed anchor).
 * Each protected comment of the file as it is must be found again in the saved file with every fact the same, exactly once;
 * no protected comment may appear; and a paraId of a protected comment must stay on that comment alone.
 *
 * R3p B5 (the place of the anchor): the w14:paraId of the paragraph a range starts in is not an anchor. The lawyer's own
 * tracked Enter (a split) at the start of an assistant range moves the range into a new paragraph with a new paraId, and a
 * tracked paragraph mark is an insertion, so the split changes nothing in the rejected text. The place is therefore:
 *  - for a range with text: the occurrence index of that text among the occurrences in the rejected text (0 = the first),
 *    so moving the comment to other text, or to another occurrence of the same text, is a changed anchor;
 *  - for an empty range: the rejected text before its start (its last 40 characters).
 * Rejected text is the body's text outside insertions (deleted text counts as it was) with no paragraph separators, so a
 * paragraph split or merge by the lawyer, and any tracked typing or deleting of the lawyer, leave every place as it was.
 *
 * Author comparison (one rule, the hub's): exact after trimming surrounding whitespace, case-sensitive. A name that only
 * resembles the lawyer's name ("jan kowalski") is the name of another author, and so is "asystent" next to "Asystent".
 * Browser-safe (string work and JSZip types only).
 */
import type JSZip from 'jszip';

const MAIN_NAMESPACE = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const decode = (bytes: Uint8Array): string => new TextDecoder('utf-8').decode(bytes).replace(/^﻿/, '');

const xmlText = (value: string): string => value
  .replace(/&#x([0-9a-f]+);/gi, (_m, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
  .replace(/&#(\d+);/g, (_m, dec: string) => String.fromCodePoint(Number(dec)))
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

/** Attributes of an element start by local name (the prefix is not the meaning). */
function attributesOf(start: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const match of start.matchAll(/(?:^|\s)(?:[\w.-]+:)?([\w.-]+)\s*=\s*"([^"]*)"/g)) out[match[1]] = xmlText(match[2]);
  return out;
}

/** The comment parts and the body of a package: what the protection reads. */
export interface CommentSources {
  comments: string;
  extended: string;
  document: string;
}

export async function readCommentSources(zip: JSZip): Promise<CommentSources> {
  const text = async (name: string): Promise<string> => {
    const bytes = await zip.file(name)?.async('uint8array');
    return bytes ? decode(bytes) : '';
  };
  const [comments, extended, document] = await Promise.all([text('word/comments.xml'), text('word/commentsExtended.xml'), text('word/document.xml')]);
  return { comments, extended, document };
}

interface RawComment {
  id: string;
  author: string;
  date: string;
  initials: string;
  text: string;
  paraIds: string[];
}

function readRawComments(xml: string): RawComment[] | null {
  const found: RawComment[] = [];
  const full = /<((?:[\w.-]+:)?)comment((?:\s[^>]*?)?)(?:\/>|>([\s\S]*?)<\/\1comment>)/g;
  for (const match of xml.matchAll(full)) {
    const attributes = attributesOf(match[2] ?? '');
    const body = match[3] ?? '';
    const paragraphs = body.split(/<(?:[\w.-]+:)?p[\s>]/).slice(1);
    found.push({
      id: attributes.id ?? '',
      author: attributes.author ?? '',
      date: attributes.date ?? '',
      initials: attributes.initials ?? '',
      text: paragraphs.map((paragraph) => [...paragraph.matchAll(/<(?:[\w.-]+:)?(?:t|delText)(?:\s[^>]*)?>([^<]*)<\/(?:[\w.-]+:)?(?:t|delText)>/g)].map((part) => xmlText(part[1])).join('')).join('\n'),
      paraIds: [...body.matchAll(/\s[\w.-]+:paraId="([^"]*)"/g), ...body.matchAll(/\sparaId="([^"]*)"/g)].map((id) => id[1].toUpperCase()),
    });
  }
  const starts = [...xml.matchAll(/<(?:[\w.-]+:)?comment[\s>/]/g)].length;
  return starts === found.length ? found : null;
}

interface Anchor {
  starts: number;
  ends: number;
  references: number;
  /** The text the range covers with every tracked change rejected (paragraph marks are not part of it). */
  text: string;
  /** Where the range starts among the rejected text (R3p B5): an occurrence index of `text`, or the text before it when empty. */
  place: string;
}

/** The anchors of the comments in the body by w:id, or null when the body cannot be read with certainty. */
function readAnchors(documentXml: string): Map<string, Anchor> | null {
  const out = new Map<string, Anchor>();
  if (documentXml === '') return out;
  const root = /<(?:[\w.-]+:)?document\b[^>]*>/.exec(documentXml)?.[0] ?? '';
  const prefix = [...root.matchAll(/\sxmlns:([\w.-]+)\s*=\s*"([^"]*)"/g)].find((match) => match[2] === MAIN_NAMESPACE)?.[1];
  if (prefix === undefined) return /commentRange|commentReference/.test(documentXml) ? null : out;
  const p = prefix.replace(/[.-]/g, '\\$&');
  const token = new RegExp(
    `<${p}:(t|delText)(?:\\s[^>]*)?>([^<]*)</${p}:\\1>|<(/?)${p}:(ins|del|moveTo|moveFrom|commentRangeStart|commentRangeEnd|commentReference)((?:\\s[^>]*?)?)(/?)>`,
    'g',
  );
  /** The body's text with every tracked change rejected: outside insertions, deleted text included, no paragraph marks. */
  let rejected = '';
  let inserted = 0;
  const active = new Set<string>();
  const startAt = new Map<string, number>();
  const anchor = (id: string): Anchor => {
    let value = out.get(id);
    if (!value) out.set(id, value = { starts: 0, ends: 0, references: 0, text: '', place: '' });
    return value;
  };
  for (const match of documentXml.matchAll(token)) {
    if (match[1] !== undefined) {
      // Text: what the range reads with changes rejected is the text outside insertions (deleted text counts).
      if (inserted === 0) {
        rejected += xmlText(match[2]);
        for (const id of active) anchor(id).text += xmlText(match[2]);
      }
      continue;
    }
    const closing = match[3] === '/';
    const name = match[4];
    const selfClosing = match[6] === '/';
    const attributes = attributesOf(match[5] ?? '');
    if (name === 'ins' || name === 'moveTo') {
      if (selfClosing) continue; // a paragraph-mark marker inside the paragraph properties
      inserted = Math.max(0, inserted + (closing ? -1 : 1));
    } else if (name === 'del' || name === 'moveFrom') {
      // Deleted text is read as the original text; nothing to count.
    } else if (name === 'commentRangeStart' && !closing) {
      const id = attributes.id ?? '';
      const value = anchor(id);
      value.starts += 1;
      if (!startAt.has(id)) startAt.set(id, rejected.length);
      active.add(id);
    } else if (name === 'commentRangeEnd' && !closing) {
      const id = attributes.id ?? '';
      anchor(id).ends += 1;
      active.delete(id);
    } else if (name === 'commentReference' && !closing) {
      anchor(attributes.id ?? '').references += 1;
    }
  }
  for (const [id, value] of out) {
    const at = startAt.get(id);
    if (at === undefined) continue;
    value.place = value.text === ''
      ? `before:${rejected.slice(Math.max(0, at - 40), at)}`
      : `occurrence:${occurrenceIndex(rejected, value.text, at)}`;
  }
  return out;
}

/** The index of the occurrence of `text` that starts at `at` among the occurrences in `haystack` (0 = the first). */
function occurrenceIndex(haystack: string, text: string, at: number): number {
  let index = 0;
  for (let found = haystack.indexOf(text); found !== -1 && found < at; found = haystack.indexOf(text, found + 1)) index += 1;
  return index;
}

interface CommentFact {
  author: string;
  date: string;
  initials: string;
  text: string;
  paraIds: string[];
  /** Everything but the paraIds that must stay with the comment (canonical string). */
  content: string;
  protectedComment: boolean;
}

/**
 * Author comparison, as the hub does it (editor-sync.ts): exact after trimming whitespace, case-sensitive.
 * The lawyer's own comments are the ones this returns true for.
 */
export const isLawyerAuthor = (author: string, lawyer: string): boolean => author.trim() === lawyer.trim();

/** Every comment of the package as a fact, or null when the comments or the body cannot be read with certainty. */
function readFacts(sources: CommentSources, lawyer: string): CommentFact[] | null {
  const raw = sources.comments === '' ? [] : readRawComments(sources.comments);
  const anchors = readAnchors(sources.document);
  if (raw === null || anchors === null) return null;

  const parentOf = new Map<string, string>();
  for (const match of sources.extended.matchAll(/<(?:[\w.-]+:)?commentEx((?:\s[^>]*?)?)\/?>/g)) {
    const attributes = attributesOf(match[1] ?? '');
    if (attributes.paraId && attributes.paraIdParent) parentOf.set(attributes.paraId.toUpperCase(), attributes.paraIdParent.toUpperCase());
  }
  const byParaId = new Map<string, RawComment>();
  for (const comment of raw) for (const paraId of comment.paraIds) byParaId.set(paraId, comment);

  const none: Anchor = { starts: 0, ends: 0, references: 0, text: '', place: '' };
  return raw.map((comment) => {
    const parentParaId = comment.paraIds.map((paraId) => parentOf.get(paraId)).find((value) => value !== undefined);
    const parent = parentParaId === undefined ? undefined : byParaId.get(parentParaId);
    // A reply without markers of its own is anchored where its parent is: Word writes a reply's range next to its parent's,
    // other producers (and the fixtures) leave it out, and the editor writes it on save. Both read as the parent's anchor.
    const own = anchors.get(comment.id);
    const anchor = own && (own.starts + own.ends + own.references) > 0 ? own : (parent ? anchors.get(parent.id) ?? none : own ?? none);
    const thread = parentParaId === undefined ? 'none' : !parent ? 'orphan' : isLawyerAuthor(parent.author, lawyer) ? 'lawyer' : `${parent.author.trim()}\u0000${parent.text}`;
    return {
      author: comment.author.trim(),
      date: comment.date,
      initials: comment.initials,
      text: comment.text,
      paraIds: comment.paraIds,
      content: JSON.stringify([comment.author.trim(), comment.date, comment.initials, comment.text, anchor.starts, anchor.ends, anchor.references, anchor.text, anchor.place, thread]),
      protectedComment: !isLawyerAuthor(comment.author, lawyer),
    };
  });
}

const FIELDS = ['autor', 'data', 'inicjały', 'treść', 'liczba początków zakresu', 'liczba końców zakresu', 'liczba odwołań', 'tekst objęty komentarzem', 'miejsce zakresu w tekście', 'wątek'] as const;
const differing = (x: CommentFact, y: CommentFact): string[] => {
  const a = JSON.parse(x.content) as unknown[];
  const b = JSON.parse(y.content) as unknown[];
  return FIELDS.map((name, i) => (a[i] === b[i] ? null : name)).filter((name): name is typeof FIELDS[number] => name !== null);
};

const sharesParaId = (x: CommentFact, y: CommentFact): boolean => x.paraIds.some((paraId) => y.paraIds.includes(paraId));
const label = (comment: CommentFact): string => `${comment.author === 'Asystent' ? 'komentarz Asystenta' : `komentarz autora „${comment.author}”`} „${comment.text.slice(0, 40)}”`;

/**
 * What a save does to the protected comments: one Polish clause per comment that was changed, moved, re-threaded,
 * re-identified or removed, and per protected comment that was added. Empty when every protected comment is as it was.
 * null when the packages cannot be read with certainty (the caller then keeps its old, stricter rule).
 */
export function protectedCommentProblems(before: CommentSources, after: CommentSources, lawyer: string, options: { allowAdded?: boolean } = {}): string[] | null {
  const was = readFacts(before, lawyer);
  const now = readFacts(after, lawyer);
  if (was === null || now === null) return null;
  const problems: string[] = [];
  const protectedNow = now.filter((comment) => comment.protectedComment);
  const taken = new Set<CommentFact>();

  // Comments that have a paraId are matched through it first (it is the identity); the others by their content.
  const ordered = [...was.filter((comment) => comment.protectedComment)].sort((x, y) => Number(y.paraIds.length > 0) - Number(x.paraIds.length > 0));
  for (const old of ordered) {
    const candidates = protectedNow.filter((candidate) => !taken.has(candidate) && candidate.content === old.content
      && (old.paraIds.length === 0 || sharesParaId(old, candidate)));
    const found = candidates[0];
    if (found) {
      taken.add(found);
      // The paraIds of the comment must stay on it alone (a repeated paraId can no longer tell the comments apart).
      if (old.paraIds.length > 0 && now.some((other) => other !== found && sharesParaId(old, other))) problems.push(`${label(old)}: jego identyfikator (w14:paraId) powtarza się w innym komentarzu`);
      continue;
    }
    const near = protectedNow.find((candidate) => !taken.has(candidate) && (sharesParaId(old, candidate) || candidate.text === old.text))
      ?? now.find((candidate) => sharesParaId(old, candidate));
    if (!near) {
      problems.push(`${label(old)}: usunięty`);
    } else if (!near.protectedComment) {
      problems.push(`${label(old)}: jego identyfikator (w14:paraId) przeniesiono na komentarz prawnika`);
    } else {
      const what = differing(old, near);
      problems.push(`${label(old)}: zmieniono ${what.length ? what.join(', ') : 'identyfikator (w14:paraId)'}`);
    }
  }
  // The hub's editor save lets a comment of another author appear (a reply by a person the file already names, R4h D); the window may not add one.
  if (!options.allowAdded) for (const added of protectedNow) if (!taken.has(added)) problems.push(`dodany ${label(added)}`);
  return problems;
}

/** The problems of a save between two packages (`before` is the file as it is, `after` what the window sent). */
export async function protectedCommentProblemsOfPackages(before: JSZip, after: JSZip, lawyer: string, options: { allowAdded?: boolean } = {}): Promise<string[] | null> {
  const [x, y] = await Promise.all([readCommentSources(before), readCommentSources(after)]);
  return protectedCommentProblems(x, y, lawyer, options);
}

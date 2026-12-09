import { isAssistantName, normaliseAuthorName } from './author-name';
import { polishCount } from './polish';
import type { AuthorAliasKind, AuthorAliasWarning, TrackedChangeSummary } from './types';

/**
 * R-WC5 (G4, docs/review/sonda-wordcraft.md):
 * Extensible list of generic / default editor author names (stored folded: lower-case,
 * diacritics removed, whitespace collapsed). Never auto-treated as own — surfaced as a
 * clear Polish warning so the lawyer explicitly confirms whether those edits are theirs.
 */
export interface DefaultAuthorAliasEntry {
  readonly normalized: string;
  readonly description: string;
}

export const KNOWN_DEFAULT_AUTHOR_ALIASES: readonly DefaultAuthorAliasEntry[] = [
  { normalized: 'wordcraft user', description: 'domyślna nazwa użytkownika edytora WordCraft' },
  { normalized: 'author', description: 'domyślna nazwa „Author” z zewnętrznego edytora' },
  { normalized: 'autor', description: 'domyślna nazwa „Autor” z zewnętrznego edytora' },
  { normalized: 'microsoft office user', description: 'domyślna nazwa użytkownika programu Microsoft Word' },
  { normalized: 'word user', description: 'domyślna nazwa użytkownika programu Word' },
  { normalized: 'user', description: 'domyślna nazwa „User” z zewnętrznego edytora' },
  { normalized: 'uzytkownik', description: 'domyślna nazwa „Użytkownik” z zewnętrznego edytora' },
  { normalized: 'unknown author', description: 'domyślna nazwa „Unknown Author” z zewnętrznego edytora' },
];

const DEFAULT_ALIAS_BY_FOLDED = new Map<string, DefaultAuthorAliasEntry>(
  KNOWN_DEFAULT_AUTHOR_ALIASES.map((entry) => [entry.normalized, entry]),
);

/**
 * Folds Polish and Latin diacritics (including Polish `ł` -> `l`, which Unicode NFD
 * does not decompose), invisible format characters, case, and whitespace.
 */
export function foldAuthorDiacritics(value: string): string {
  return normaliseAuthorName(value)
    .replace(/ł/g, 'l')
    .replace(/đ/g, 'd')
    .replace(/ø/g, 'o')
    .replace(/ß/g, 'ss')
    .normalize('NFD')
    .replace(/\p{Diacritic}/gu, '');
}

/**
 * Multi-word and single-word Polish legal / academic titles stripped when comparing
 * likely variants of the configured lawyer name (e.g. "r.pr. Anna Nowak" vs "Anna Nowak",
 * "r. pr. Anna Nowak", "adw. Anna Nowak", "mec. Anna Nowak", "dr hab. Anna Nowak").
 */
const MULTI_WORD_TITLE_PATTERNS: readonly RegExp[] = [
  /\bradca\s+prawny\b/g,
  /\baplikant\s+radcowski\b/g,
  /\baplikant\s+adwokacki\b/g,
  /\bdoradca\s+podatkowy\b/g,
  /\br\s*\.\s*pr\s*\.?/g,
  /\bdr\s+hab\s*\.?/g,
  /\bapl\s*\.\s*(?:radc|adw)\s*\.?/g,
  /\bdor\s*\.\s*pod\s*\.?/g,
];

const SINGLE_TOKEN_TITLES = new Set([
  'rpr',
  'adw',
  'adwokat',
  'mec',
  'mecenas',
  'not',
  'notariusz',
  'prof',
  'dr',
  'hab',
  'mgr',
  'lic',
  'inz',
]);

/**
 * Produces a canonical comparison form of a person name for variant matching only:
 * ignores case, diacritics, legal/academic titles, punctuation, and spacing.
 * Stored document bytes are never rewritten with this value.
 */
export function canonicalPersonTokens(value: string): string[] {
  let folded = foldAuthorDiacritics(value);
  for (const pattern of MULTI_WORD_TITLE_PATTERNS) {
    folded = folded.replace(pattern, ' ');
  }
  const rawTokens = folded
    .replace(/[.,;:/\\()[\]{}"'„”«»\-–—]+/g, ' ')
    .split(/\s+/)
    .filter(Boolean);
  return rawTokens.filter((token) => !SINGLE_TOKEN_TITLES.has(token));
}

export interface AliasClassification {
  kind: AuthorAliasKind;
  detail: string;
}

/**
 * Classifies an author string found in a document relative to `defaultAuthor`.
 * Returns `null` when the author is `Asystent`, exact `defaultAuthor`, empty, or
 * a genuinely different person (no false positives for opposing counsel).
 */
export function classifyAuthorAlias(
  candidateAuthor: string,
  defaultAuthor: string,
  extraDefaultAliases: readonly DefaultAuthorAliasEntry[] = [],
): AliasClassification | null {
  const trimmed = candidateAuthor.trim();
  if (!trimmed) return null;
  if (candidateAuthor === defaultAuthor) return null;
  if (isAssistantName(trimmed)) return null;

  const foldedCandidate = foldAuthorDiacritics(candidateAuthor);
  const defaultEntry =
    DEFAULT_ALIAS_BY_FOLDED.get(foldedCandidate) ??
    extraDefaultAliases.find((entry) => entry.normalized === foldedCandidate);
  if (defaultEntry) {
    return { kind: 'default_alias', detail: defaultEntry.description };
  }

  // Exact match after collapsing whitespace/case/diacritics (e.g. "r.pr. Anna Nowak" vs "R.PR. ANNA NOWAK" or extra space).
  const foldedDefault = foldAuthorDiacritics(defaultAuthor);
  if (foldedDefault.length >= 2 && foldedCandidate === foldedDefault) {
    return { kind: 'name_variant', detail: `wariant pisowni nazwiska „${defaultAuthor}”` };
  }

  const candidateTokens = canonicalPersonTokens(candidateAuthor);
  const defaultTokens = canonicalPersonTokens(defaultAuthor);
  if (candidateTokens.length === 0 || defaultTokens.length === 0) return null;
  // Require the same number of name tokens (never match a single surname "Nowak" to "Anna Nowak").
  if (candidateTokens.length !== defaultTokens.length) return null;
  const joinedCandidate = candidateTokens.join(' ');
  const joinedDefault = defaultTokens.join(' ');
  if (joinedCandidate.length < 2) return null;

  if (joinedCandidate === joinedDefault) {
    return { kind: 'name_variant', detail: `wariant nazwiska „${defaultAuthor}” (różnica w tytule, wielkości liter, znakach diakrytycznych lub odstępach)` };
  }
  // Reversed name order (e.g. "Nowak, Anna" vs "r.pr. Anna Nowak") for multi-token names.
  if (
    candidateTokens.length >= 2 &&
    [...candidateTokens].sort().join(' ') === [...defaultTokens].sort().join(' ')
  ) {
    return { kind: 'name_variant', detail: `wariant kolejności nazwiska „${defaultAuthor}”` };
  }
  return null;
}

export function isWordCraftDefaultAuthor(value: string): boolean {
  return foldAuthorDiacritics(value) === 'wordcraft user';
}

export function isWordCraftApplication(value: string): boolean {
  return /^wordcraft(?:\b|[\s/0-9.-]|$)/i.test(value.trim());
}

function formatAliasCounts(trackedChangesCount: number, commentsCount: number): string {
  const parts: string[] = [];
  if (trackedChangesCount > 0) {
    parts.push(polishCount(trackedChangesCount, 'otwarta zmiana śledzona', 'otwarte zmiany śledzone', 'otwartych zmian śledzonych'));
  }
  if (commentsCount > 0) {
    parts.push(polishCount(commentsCount, 'komentarz', 'komentarze', 'komentarzy'));
  }
  return parts.join(' i ');
}

export function buildAuthorAliasWarningMessage(params: {
  alias: string;
  kind: AuthorAliasKind;
  detail: string;
  defaultAuthor: string;
  trackedChangesCount: number;
  commentsCount: number;
}): string {
  const { alias, kind, detail, defaultAuthor, trackedChangesCount, commentsCount } = params;
  const counts = formatAliasCounts(trackedChangesCount, commentsCount);
  const intro =
    kind === 'default_alias'
      ? `Wykryto autora „${alias}” (${detail}; ${counts}).`
      : `Wykryto autora „${alias}” — prawdopodobny ${detail} (${counts}).`;
  return (
    `${intro} Bez Twojego potwierdzenia TropWord traktuje te wpisy jak zmiany innego autora: ` +
    `blokuje eksport czysty (.final.docx / .final.pdf) i pozostawia nazwę „${alias}” w .klient.docx. ` +
    `Jeśli to Twoje poprawki, potwierdź „${alias}” jako własnego autora („${defaultAuthor}”) dla tego dokumentu.`
  );
}

/**
 * Scans open tracked changes and comments in the document for unconfirmed author aliases
 * (default editor aliases or likely variants of `defaultAuthor`).
 */
export function detectAuthorAliasWarnings(input: {
  trackedChanges: ReadonlyArray<Pick<TrackedChangeSummary, 'author'>>;
  comments: ReadonlyArray<{ author: string; replies: ReadonlyArray<{ author: string }> }>;
  defaultAuthor: string;
  confirmedAliases?: readonly string[];
  extraDefaultAliases?: readonly DefaultAuthorAliasEntry[];
}): AuthorAliasWarning[] {
  const { trackedChanges, comments, defaultAuthor, confirmedAliases = [], extraDefaultAliases = [] } = input;
  const confirmed = new Set(confirmedAliases);
  const counts = new Map<string, { trackedChangesCount: number; commentsCount: number }>();

  const bumpChange = (author: string) => {
    const row = counts.get(author) ?? { trackedChangesCount: 0, commentsCount: 0 };
    row.trackedChangesCount += 1;
    counts.set(author, row);
  };
  const bumpComment = (author: string) => {
    const row = counts.get(author) ?? { trackedChangesCount: 0, commentsCount: 0 };
    row.commentsCount += 1;
    counts.set(author, row);
  };

  for (const ch of trackedChanges) {
    if (ch.author) bumpChange(ch.author);
  }
  for (const thread of comments) {
    if (thread.author) bumpComment(thread.author);
    for (const reply of thread.replies) {
      if (reply.author) bumpComment(reply.author);
    }
  }

  const warnings: AuthorAliasWarning[] = [];
  for (const [alias, { trackedChangesCount, commentsCount }] of counts) {
    if (confirmed.has(alias)) continue;
    const classified = classifyAuthorAlias(alias, defaultAuthor, extraDefaultAliases);
    if (!classified) continue;
    warnings.push({
      alias,
      kind: classified.kind,
      trackedChangesCount,
      commentsCount,
      message: buildAuthorAliasWarningMessage({
        alias,
        kind: classified.kind,
        detail: classified.detail,
        defaultAuthor,
        trackedChangesCount,
        commentsCount,
      }),
    });
  }

  // Deterministic order: default aliases first, then name variants, sorted by alias name.
  warnings.sort((a, b) => {
    if (a.kind !== b.kind) return a.kind === 'default_alias' ? -1 : 1;
    return a.alias.localeCompare(b.alias, 'pl');
  });
  return warnings;
}

/**
 * Builds the additive Polish hint appended to the clean-export refusal message when one or more
 * blocking foreign authors are unconfirmed suspected aliases of the lawyer.
 */
export function buildCleanExportAliasHint(
  blockingAliases: readonly AuthorAliasWarning[],
  defaultAuthor: string,
): string {
  if (blockingAliases.length === 0) return '';
  const names = blockingAliases.map((w) => `„${w.alias}”`).join(', ');
  if (blockingAliases.length === 1) {
    return (
      ` Wykryto prawdopodobny alias własnego autora (${names} względem „${defaultAuthor}”) — ` +
      `jeśli to Twoje poprawki z innego edytora, potwierdź go jako własnego autora w oknie TropWord ` +
      `(albo ustaw nazwisko „${defaultAuthor}” w tym edytorze).`
    );
  }
  return (
    ` Wykryto prawdopodobne aliasy własnego autora (${names} względem „${defaultAuthor}”) — ` +
    `jeśli to Twoje poprawki z innego edytora, potwierdź je jako własnego autora w oknie TropWord ` +
    `(albo ustaw nazwisko „${defaultAuthor}” w tym edytorze).`
  );
}

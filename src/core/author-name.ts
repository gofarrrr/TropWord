/**
 * Folds an author name for comparison only: format and default-ignorable characters
 * (soft hyphen, U+034F, variation selectors, fillers, tag characters) are dropped,
 * Unicode is normalised, white space is collapsed and case is ignored. Stored bytes
 * are never rewritten with this value.
 */
export function normaliseAuthorName(value: string): string {
  return value
    .replace(/[\p{Cf}\p{Default_Ignorable_Code_Point}]/gu, '')
    .normalize('NFC')
    .replace(/\p{White_Space}+/gu, ' ')
    .trim()
    .toLowerCase();
}

/** True when the name is "Asystent" up to case, white space and invisible characters. */
export function isAssistantName(value: string): boolean {
  return normaliseAuthorName(value) === 'asystent';
}

export const assistantExportNameMessage =
  'Nie można zapisać wersji dla klienta pod nazwą „Asystent” ani pod jej odmianą różniącą się wielkością liter, odstępami lub niewidocznymi znakami. Wpisz własne nazwisko.';

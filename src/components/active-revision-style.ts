/**
 * Pure helper for Stage 3 #1a: builds a scoped reactive <style> ruleset highlighting
 * the currently selected body tracked change(s) on Folio's A4 canvas without mutating
 * ProseMirror DOM or colliding with headers, footers, or footnotes/endnotes.
 */
export const FOLIO_NON_BODY_SELECTOR =
  '[data-note-kind], .layout-page-header, .layout-page-footer, [data-hf-slot-kind], [data-hf-r-id], [data-hf-rid]';

export function sanitizeRevisionIds(revisionIds?: readonly number[]): number[] {
  if (!revisionIds || revisionIds.length === 0) return [];
  const seen = new Set<number>();
  const out: number[] = [];
  for (const id of revisionIds) {
    if (Number.isInteger(id) && id >= 0 && !seen.has(id)) {
      seen.add(id);
      out.push(id);
    }
  }
  return out;
}

export function buildActiveRevisionStyleCss(revisionIds?: readonly number[]): string {
  const ids = sanitizeRevisionIds(revisionIds);
  if (ids.length === 0) return '';
  const bodySelectors = ids.flatMap((id) => [
    `.lexdocx-folio .layout-page .layout-page-content .docx-insertion[data-revision-id="${id}"]`,
    `.lexdocx-folio .layout-page .layout-page-content .docx-deletion[data-revision-id="${id}"]`,
  ]);
  const nonBodySelectors = ids.flatMap((id) => [
    `.lexdocx-folio .layout-page :is(${FOLIO_NON_BODY_SELECTOR}) .docx-insertion[data-revision-id="${id}"]`,
    `.lexdocx-folio .layout-page :is(${FOLIO_NON_BODY_SELECTOR}) .docx-deletion[data-revision-id="${id}"]`,
  ]);
  return [
    `${bodySelectors.join(',\n')} {`,
    '  outline: 1.5px solid var(--s-chk);',
    '  outline-offset: 1px;',
    '  border-radius: 2px;',
    '}',
    `${nonBodySelectors.join(',\n')} {`,
    '  outline: none;',
    '}',
  ].join('\n');
}

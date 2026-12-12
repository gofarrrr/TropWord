import { ForeignInvariantError } from '../core/foreign-invariant';
import type { ExternalChangeNotice } from '../core/types';

/** R4k: the download link of an export that a newer export or a change of the document has replaced (HTTP 410). */
export class ExportLinkGoneError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ExportLinkGoneError';
  }
}

export class RedlinePreviewNotFoundError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'RedlinePreviewNotFoundError';
  }
}

/** R-WC1: an external change to X.docx or X.asystent.docx refused a save, export, or reset. Extends ForeignInvariantError so commitSession / save_working_copy keep returning a structured refusal. */
export class ExternalChangeError extends ForeignInvariantError {
  readonly code = 'external_change' as const;
  readonly info: ExternalChangeNotice;
  constructor(info: ExternalChangeNotice) {
    super(info.message);
    this.name = 'ExternalChangeError';
    this.info = info;
  }
}

/** R-WC4: X.klient.docx or X.final.docx already exists and was not written unchanged by this hub session; requires overwrite: true. */
export class ExportOutputExistsError extends Error {
  readonly code = 'output_exists' as const;
  readonly outputFileName: string;
  constructor(outputFileName: string, message: string) {
    super(message);
    this.name = 'ExportOutputExistsError';
    this.outputFileName = outputFileName;
  }
}

/** R-WC1: reloadDocument would discard unsaved or diverged Assistant changes in memory; requires confirm: true. */
export class ReloadConfirmationRequiredError extends Error {
  readonly code = 'reload_confirmation_required' as const;
  readonly assistantChangesCount: number;
  readonly assistantCommentsCount: number;
  readonly dirtyParagraphsCount: number;
  constructor(
    message: string,
    counts: { assistantChangesCount: number; assistantCommentsCount: number; dirtyParagraphsCount: number },
  ) {
    super(message);
    this.name = 'ReloadConfirmationRequiredError';
    this.assistantChangesCount = counts.assistantChangesCount;
    this.assistantCommentsCount = counts.assistantCommentsCount;
    this.dirtyParagraphsCount = counts.dirtyParagraphsCount;
  }
}

/** R-WC1: reloadDocument called with an unknown docId (HTTP 404). */
export class DocumentNotFoundError extends Error {
  readonly code = 'document_not_found' as const;
  constructor(docId: string) {
    super(`Nie znaleziono dokumentu ${docId}`);
    this.name = 'DocumentNotFoundError';
  }
}

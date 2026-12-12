import type { DocumentSnapshot, VerificationCheck } from '../../core/types';

export function formatCheckBadge(check: VerificationCheck): string {
  if (check.check === 'register') return `${check.registry}: ${check.status}`;
  if (check.check === 'quotation') return `cytat: ${check.status}`;
  if (check.check === 'in_force') return `obowiązywanie: ${check.status}`;
  return 'Nierozpoznany rodzaj sprawdzenia.';
}

export interface ReviewHandoffExportInfo {
  ready: boolean;
  clientExportBlockers?: readonly string[];
  cleanExportBlockers?: readonly string[];
  openVerificationFlags: number;
  hiddenText?: DocumentSnapshot['hiddenText'];
  missingFonts?: DocumentSnapshot['missingFonts'];
}

/** Notices shown in the "Eksport" step of the calm review hand-off card. */
export function buildHandoffExportNotices(
  exportInfo: ReviewHandoffExportInfo | undefined,
  auditOpenVerificationFlags: number | undefined,
  cleanBlockedByChange: boolean,
): string[] {
  const notices: string[] = [];
  const clientBlockers = exportInfo?.clientExportBlockers ?? [];
  const cleanBlockers = exportInfo?.cleanExportBlockers ?? [];
  const openFlags = exportInfo?.openVerificationFlags ?? auditOpenVerificationFlags ?? 0;
  const hiddenMsg = exportInfo?.hiddenText?.message;
  const nonHiddenClientBlockers = hiddenMsg
    ? clientBlockers.filter((msg) => msg !== hiddenMsg)
    : clientBlockers;
  if (nonHiddenClientBlockers.length > 0) {
    notices.push('Eksport dla drugiej strony zablokowany');
  }
  if (cleanBlockedByChange) {
    notices.push('Eksport czysty zablokowany (zmiany innych autorów)');
  } else if (cleanBlockers.length > 0 && (!hiddenMsg || cleanBlockers.some((msg) => msg !== hiddenMsg))) {
    notices.push('Eksport czysty zablokowany');
  }
  if (openFlags > 0) {
    notices.push(`Wymaga potwierdzenia: do sprawdzenia (${openFlags})`);
  }
  if (exportInfo?.hiddenText) {
    notices.push(`Ukryty tekst w dokumencie (${exportInfo.hiddenText.places})`);
  }
  if ((exportInfo?.missingFonts?.length ?? 0) > 0) {
    notices.push(`Czcionki spoza zestawu PDF (${exportInfo!.missingFonts!.length})`);
  }
  return notices;
}

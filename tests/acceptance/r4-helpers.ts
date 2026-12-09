import JSZip from 'jszip';

export const FOLIO_TRACE = /folio:|urn:stella:folio/i;

/** Every part of the ZIP, as text (xml, rels and any other part alike). */
export async function zipTexts(bytes: Uint8Array): Promise<Map<string, string>> {
  const zip = await JSZip.loadAsync(bytes);
  const texts = new Map<string, string>();
  for (const entry of Object.values(zip.files)) if (!entry.dir) texts.set(entry.name, Buffer.from(await entry.async('uint8array')).toString('latin1'));
  return texts;
}

export function traceCount(texts: Map<string, string>): number {
  let count = 0;
  for (const text of texts.values()) count += text.match(new RegExp(FOLIO_TRACE, 'gi'))?.length ?? 0;
  return count;
}

/** The confirmation a lawyer gives on the export screen: the flagged changes of the assistant that the screen listed, in the revision it showed. */
export function confirmationOf(snapshot: { docRevision: number; trackedChanges: Array<{ changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }> }): {
  confirmFlaggedAcceptance: true;
  confirmedChangeIds: string[];
  confirmedDocRevision: number;
  confirmedFingerprints: Record<string, string>;
} {
  return {
    confirmFlaggedAcceptance: true,
    confirmedChangeIds: snapshot.trackedChanges.filter((change) => change.author === 'Asystent' && change.needsVerification).map((change) => change.changeId).sort(),
    confirmedDocRevision: snapshot.docRevision,
    confirmedFingerprints: Object.fromEntries(snapshot.trackedChanges
      .filter((change) => change.author === 'Asystent' && change.needsVerification)
      .map((change) => [change.changeId, change.fingerprint ?? ''])),
  };
}


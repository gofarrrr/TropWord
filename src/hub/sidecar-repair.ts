import type { SessionMetadata } from '../core/engine-session';
import type {
  DocumentModel,
  ExternalWorkingCopyWarning,
  ParagraphBlock,
  TrackedChangeSummary,
} from '../core/types';
import { getNormalizedParagraphText } from '../core/anchor-validator';
import { hasOpenVerificationFlag, normalizeCitationVerifications } from '../core/legal-audit';

export type ChangeReasonEntry = SessionMetadata['changeReasons'][string];

/**
 * R-WC2 (additive): content descriptor stored alongside `changeReasons` in `X.asystent.session.json`.
 * When `X.asystent.docx` was modified externally between hub sessions (detected via `workingSha256`),
 * metadata is re-paired strictly by content fingerprint (author, kind, text, and paragraph context),
 * never by bare `w:id`, failing closed whenever a match is ambiguous or missing.
 */
export interface ChangeContentFingerprint {
  author: string;
  kind: TrackedChangeSummary['kind'];
  oldText: string;
  newText: string;
  /** Normalized visible text of the paragraph containing the change, used to disambiguate identical edits. */
  paragraphContext?: string;
  /** Package part name when outside the main document body. */
  partName?: string;
  /** Additional `changeReasons` keys that belonged to this same logical change at save time. */
  relatedKeys?: string[];
}

export interface ModelChangeDescriptor {
  changeId: string;
  author: string;
  kind: TrackedChangeSummary['kind'];
  oldText: string;
  newText: string;
  paragraphContext: string;
  partName?: string;
  anchorId: string;
  ooxmlIds: string[];
  detectedCitations: string[];
}

const DURABLE_CHANGE_KEY = /^chg_\d+$/;

function paragraphsOfModel(model: DocumentModel): ParagraphBlock[] {
  const list: ParagraphBlock[] = [];
  for (const block of model.blocks) {
    if (block.kind === 'paragraph') {
      list.push(block);
    } else if (block.kind === 'table') {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          for (const para of cell.paragraphs) {
            list.push(para);
          }
        }
      }
    }
  }
  return list;
}

/**
 * Extracts logical tracked-change descriptors synchronously from a `DocumentModel`,
 * mirroring the grouping in `editor-adapter.ts` (`collectTrackedChangesFromParagraph`).
 */
export function collectModelChanges(model: DocumentModel): ModelChangeDescriptor[] {
  const byId = new Map<string, ModelChangeDescriptor>();

  for (const para of paragraphsOfModel(model)) {
    const paragraphContext = getNormalizedParagraphText(para);
    for (const seg of para.segments) {
      if (seg.type === 'text' || seg.moveRevision) continue;
      const changeId = seg.changeId || seg.id;
      const existing = byId.get(changeId);
      if (existing) {
        if (seg.type === 'del') {
          existing.oldText += seg.text;
        } else if (seg.type === 'ins') {
          existing.newText += seg.text;
        }
        if (existing.oldText && existing.newText) {
          existing.kind = 'edit';
        }
        if (seg.ooxmlId && !existing.ooxmlIds.includes(seg.ooxmlId)) {
          existing.ooxmlIds.push(seg.ooxmlId);
        }
        if (seg.detectedCitations?.length) {
          existing.detectedCitations = Array.from(
            new Set([...existing.detectedCitations, ...seg.detectedCitations]),
          );
        }
      } else {
        const kind: TrackedChangeSummary['kind'] = para.isNewTrackedParagraph
          ? 'insert_paragraph'
          : seg.type === 'del'
            ? 'delete'
            : 'edit';
        byId.set(changeId, {
          changeId,
          author: seg.author || para.trackedAuthor || 'Asystent',
          kind,
          oldText: seg.type === 'del' ? seg.text : '',
          newText: seg.type === 'ins' ? seg.text : '',
          paragraphContext,
          anchorId: para.anchorId,
          ooxmlIds: seg.ooxmlId ? [seg.ooxmlId] : [],
          detectedCitations: seg.detectedCitations ? [...seg.detectedCitations] : [],
        });
      }
    }
  }

  return [...byId.values()];
}

/**
 * Builds additive `changeFingerprints` for every logical change in `model` that has an entry
 * in `changeReasons`. Returns `undefined` when no change carries sidecar metadata.
 */
export function buildChangeFingerprints(
  model: DocumentModel,
  changeReasons: SessionMetadata['changeReasons'] | undefined,
): Record<string, ChangeContentFingerprint> | undefined {
  if (!changeReasons) return undefined;
  const fingerprints: Record<string, ChangeContentFingerprint> = {};
  const changes = collectModelChanges(model);

  for (const change of changes) {
    const ooxmlKeys = change.ooxmlIds.map((id) => `chg_${id}`);
    const preferredKeys = [...ooxmlKeys, change.changeId];
    const fallbackKeys = [`para:${change.anchorId}`, `${change.anchorId}:${change.author}`];

    const canonicalKey =
      preferredKeys.find((key) => Object.prototype.hasOwnProperty.call(changeReasons, key)) ??
      fallbackKeys.find((key) => Object.prototype.hasOwnProperty.call(changeReasons, key));

    if (!canonicalKey) continue;

    const meta = changeReasons[canonicalKey];
    const related = new Set<string>();
    for (const key of [...preferredKeys, ...(meta.proposalChangeIds ?? [])]) {
      if (key !== canonicalKey && Object.prototype.hasOwnProperty.call(changeReasons, key)) {
        related.add(key);
      }
    }

    fingerprints[canonicalKey] = {
      author: change.author,
      kind: change.kind,
      oldText: change.oldText,
      newText: change.newText,
      paragraphContext: change.paragraphContext,
      ...(change.partName ? { partName: change.partName } : {}),
      ...(related.size > 0 ? { relatedKeys: [...related] } : {}),
    };
  }

  return Object.keys(fingerprints).length > 0 ? fingerprints : undefined;
}

function coreFingerprintKey(fp: Pick<ChangeContentFingerprint, 'author' | 'kind' | 'oldText' | 'newText' | 'partName'>): string {
  return JSON.stringify([fp.author, fp.kind, fp.oldText, fp.newText, fp.partName ?? '']);
}

function contextFingerprintKey(
  fp: Pick<ChangeContentFingerprint, 'author' | 'kind' | 'oldText' | 'newText' | 'partName' | 'paragraphContext'>,
): string {
  return JSON.stringify([fp.author, fp.kind, fp.oldText, fp.newText, fp.partName ?? '', fp.paragraphContext ?? '']);
}

export const AMBIGUOUS_REPAIR_REASON =
  'Nie przypisano uzasadnienia ani weryfikacji z zapisu sesji: po zewnętrznej edycji kopii roboczej wykryto niejednoznaczne dopasowanie (więcej niż jedna zmiana o tej samej treści); wymaga ręcznego sprawdzenia („do sprawdzenia”).';

export const UNMATCHED_REPAIR_REASON =
  'Nie przypisano uzasadnienia ani weryfikacji z zapisu sesji: po zewnętrznej edycji kopii roboczej nie odnaleziono jednoznacznego odpowiednika tej zmiany w zapisie sesji; wymaga ręcznego sprawdzenia („do sprawdzenia”).';

export interface RepairSidecarInput {
  workingFileName: string;
  expectedSha256: string;
  actualSha256: string;
  model: DocumentModel;
  storedChangeReasons: SessionMetadata['changeReasons'] | undefined;
  storedFingerprints: Record<string, ChangeContentFingerprint> | undefined;
}

export interface RepairSidecarOutcome {
  changeReasons: SessionMetadata['changeReasons'];
  warning: ExternalWorkingCopyWarning;
}

/**
 * Re-pairs sidecar `changeReasons` and `verifications` onto the current tracked changes of an
 * externally modified `X.asystent.docx` using content fingerprints (never bare `w:id`).
 *
 * Guarantees (fail-closed):
 * 1. Exact 1-to-1 match by `(author, kind, oldText, newText, partName, paragraphContext)` is paired first.
 * 2. Remaining items with a unique 1-to-1 match by `(author, kind, oldText, newText, partName)` are paired
 *    only when that core key had no ambiguity in Pass 1.
 * 3. Any ambiguous match or unmatched Assistant change receives NO stored metadata (no `verifications`,
 *    no old `reason`, no old `legalBasis`) and is explicitly marked `needsVerification: true` ("do sprawdzenia").
 * 4. Stale `proposalChangeIds` and `proposalRevisions` (which reference pre-renumbering `w:id`s) are stripped
 *    from re-paired entries so accept/reject targets only the current change's revision(s).
 */
export function repairChangeReasonsOnExternalEdit(input: RepairSidecarInput): RepairSidecarOutcome {
  const {
    workingFileName,
    expectedSha256,
    actualSha256,
    model,
    storedChangeReasons,
    storedFingerprints,
  } = input;

  interface StoredItem {
    storedKey: string;
    meta: ChangeReasonEntry;
    fp: ChangeContentFingerprint;
  }

  const storedItems: StoredItem[] = [];
  const coveredStoredKeys = new Set<string>();

  if (storedFingerprints && storedChangeReasons) {
    for (const [storedKey, fp] of Object.entries(storedFingerprints)) {
      if (!fp || typeof fp !== 'object') continue;
      if (!Object.prototype.hasOwnProperty.call(storedChangeReasons, storedKey)) continue;
      const meta = storedChangeReasons[storedKey];
      if (!meta) continue;
      storedItems.push({ storedKey, meta, fp });
      coveredStoredKeys.add(storedKey);
      for (const rel of fp.relatedKeys ?? []) coveredStoredKeys.add(rel);
    }
  }

  let unfingerprintedStoredCount = 0;
  if (storedChangeReasons) {
    for (const key of Object.keys(storedChangeReasons)) {
      if (DURABLE_CHANGE_KEY.test(key) && !coveredStoredKeys.has(key)) {
        unfingerprintedStoredCount += 1;
      }
    }
  }

  const currentChanges = collectModelChanges(model);

  const matchedCurrentToStored = new Map<string, StoredItem>();
  const usedStored = new Set<string>();
  const ambiguousStored = new Set<string>();
  const ambiguousCurrentIds = new Set<string>();
  const ambiguousCoreKeys = new Set<string>();

  // Pass 1: Strict 1-to-1 match including paragraph context.
  const storedByContext = new Map<string, StoredItem[]>();
  for (const item of storedItems) {
    if (item.fp.paragraphContext === undefined) continue;
    const key = contextFingerprintKey(item.fp);
    const bucket = storedByContext.get(key) ?? [];
    bucket.push(item);
    storedByContext.set(key, bucket);
  }

  const currentByContext = new Map<string, ModelChangeDescriptor[]>();
  for (const change of currentChanges) {
    const key = contextFingerprintKey(change);
    const bucket = currentByContext.get(key) ?? [];
    bucket.push(change);
    currentByContext.set(key, bucket);
  }

  for (const [ctxKey, sList] of storedByContext) {
    const cList = currentByContext.get(ctxKey);
    if (!cList || cList.length === 0) continue;
    if (sList.length === 1 && cList.length === 1) {
      matchedCurrentToStored.set(cList[0].changeId, sList[0]);
      usedStored.add(sList[0].storedKey);
    } else {
      for (const s of sList) {
        ambiguousStored.add(s.storedKey);
        ambiguousCoreKeys.add(coreFingerprintKey(s.fp));
      }
      for (const c of cList) {
        ambiguousCurrentIds.add(c.changeId);
        ambiguousCoreKeys.add(coreFingerprintKey(c));
      }
    }
  }

  // Pass 2: Strict 1-to-1 match by core content fingerprint (author, kind, oldText, newText, partName)
  // for remaining items whose surrounding paragraph text may have been edited externally.
  const storedByCore = new Map<string, StoredItem[]>();
  for (const item of storedItems) {
    if (usedStored.has(item.storedKey) || ambiguousStored.has(item.storedKey)) continue;
    const key = coreFingerprintKey(item.fp);
    if (ambiguousCoreKeys.has(key)) {
      ambiguousStored.add(item.storedKey);
      continue;
    }
    const bucket = storedByCore.get(key) ?? [];
    bucket.push(item);
    storedByCore.set(key, bucket);
  }

  const currentByCore = new Map<string, ModelChangeDescriptor[]>();
  for (const change of currentChanges) {
    if (matchedCurrentToStored.has(change.changeId) || ambiguousCurrentIds.has(change.changeId)) continue;
    const key = coreFingerprintKey(change);
    if (ambiguousCoreKeys.has(key)) {
      ambiguousCurrentIds.add(change.changeId);
      continue;
    }
    const bucket = currentByCore.get(key) ?? [];
    bucket.push(change);
    currentByCore.set(key, bucket);
  }

  for (const [coreKey, sList] of storedByCore) {
    const cList = currentByCore.get(coreKey);
    if (!cList || cList.length === 0) continue;
    if (sList.length === 1 && cList.length === 1) {
      matchedCurrentToStored.set(cList[0].changeId, sList[0]);
      usedStored.add(sList[0].storedKey);
    } else {
      for (const s of sList) ambiguousStored.add(s.storedKey);
      for (const c of cList) ambiguousCurrentIds.add(c.changeId);
    }
  }

  // Build lookup maps for safe remapping of proposalChangeIds across paired revisions (e.g. non-adjacent del+ins).
  const storedKeyToCurrentId = new Map<string, string>();
  let anyRenumbered = false;
  for (const [currentId, stored] of matchedCurrentToStored) {
    storedKeyToCurrentId.set(stored.storedKey, currentId);
    if (stored.storedKey !== currentId) anyRenumbered = true;
  }
  const currentById = new Map(currentChanges.map((change) => [change.changeId, change]));
  const storedByKey = new Map(storedItems.map((item) => [item.storedKey, item]));

  // Build fail-closed changeReasons keyed strictly by current changeIds.
  const repairedChangeReasons: SessionMetadata['changeReasons'] = {};
  let repairedCount = 0;
  const ambiguousIds: string[] = [];
  const unmatchedIds: string[] = [];
  const flaggedChangeIds: string[] = [];

  for (const change of currentChanges) {
    // Rebuild proposalChangeIds strictly from THIS current change's paired XML w:ids (e.g. adjacent del+ins),
    // never carrying stale pre-renumbering IDs from the old sidecar.
    const currentGroupIds =
      change.ooxmlIds.length > 1 ? change.ooxmlIds.map((id) => `chg_${id}`) : undefined;
    const matched = matchedCurrentToStored.get(change.changeId);
    if (matched) {
      // Remap proposalChangeIds safely: include content-matched partner IDs, plus current paired ooxmlIds.
      // Only retain an unmatched same-ID partner when zero renumbering occurred and author+kind still match
      // (e.g. Word inserted a nested deletion inside one half of a replacement without renumbering w:ids).
      const remappedGroup = new Set<string>(currentGroupIds ?? [change.changeId]);
      for (const oldPartnerId of matched.meta.proposalChangeIds ?? []) {
        const mapped = storedKeyToCurrentId.get(oldPartnerId);
        if (mapped) {
          remappedGroup.add(mapped);
        } else if (!anyRenumbered && oldPartnerId !== change.changeId && !matchedCurrentToStored.has(oldPartnerId)) {
          const livePartner = currentById.get(oldPartnerId);
          const storedPartner = storedByKey.get(oldPartnerId);
          if (
            livePartner &&
            storedPartner &&
            livePartner.author === storedPartner.fp.author &&
            livePartner.kind === storedPartner.fp.kind
          ) {
            remappedGroup.add(oldPartnerId);
          }
        }
      }
      const nextProposalChangeIds = remappedGroup.size > 1 ? [...remappedGroup] : undefined;

      // Strip stale pre-renumbering proposalRevisions so accept/reject never mismatches after external edits.
      const { proposalChangeIds: _ids, proposalRevisions: _revs, ...rest } = matched.meta;
      const verifications = rest.verifications
        ? normalizeCitationVerifications(rest.verifications)
        : undefined;
      const needsVerification =
        verifications !== undefined && verifications.length > 0
          ? hasOpenVerificationFlag(verifications)
          : Boolean(rest.needsVerification);

      repairedChangeReasons[change.changeId] = {
        ...rest,
        needsVerification,
        ...(verifications !== undefined ? { verifications } : {}),
        ...(nextProposalChangeIds ? { proposalChangeIds: nextProposalChangeIds } : {}),
      };
      repairedCount += 1;
    } else if (ambiguousCurrentIds.has(change.changeId)) {
      // Fail closed: never guess which metadata/verification belongs to which change.
      repairedChangeReasons[change.changeId] = {
        reason: AMBIGUOUS_REPAIR_REASON,
        legalBasis: [],
        needsVerification: true,
        detectedCitations: [...change.detectedCitations],
        ...(currentGroupIds ? { proposalChangeIds: currentGroupIds } : {}),
      };
      ambiguousIds.push(change.changeId);
      flaggedChangeIds.push(change.changeId);
    } else if (change.author === 'Asystent') {
      // Fail closed: unmatched Assistant change must not inherit stale metadata and must stay "do sprawdzenia".
      repairedChangeReasons[change.changeId] = {
        reason: UNMATCHED_REPAIR_REASON,
        legalBasis: [],
        needsVerification: true,
        detectedCitations: [...change.detectedCitations],
        ...(currentGroupIds ? { proposalChangeIds: currentGroupIds } : {}),
      };
      unmatchedIds.push(change.changeId);
      flaggedChangeIds.push(change.changeId);
    }
  }

  const unmatchedStoredCount = storedItems.length - usedStored.size + unfingerprintedStoredCount;

  const baseSentence =
    `Wykryto zewnętrzną edycję kopii roboczej „${workingFileName}” między sesjami TropWord ` +
    `(porównano sumę sha256 pliku na dysku z polem workingSha256 w zapisie sesji).`;

  let detailSentence: string;
  if (storedItems.length === 0 && unfingerprintedStoredCount === 0 && flaggedChangeIds.length === 0) {
    detailSentence = ' W zapisie sesji nie było metadanych zmian do ponownego powiązania.';
  } else {
    const stats: string[] = [`jednoznacznie dopasowano ${repairedCount}`];
    if (ambiguousIds.length > 0) stats.push(`niejednoznaczne: ${ambiguousIds.length}`);
    if (unmatchedIds.length > 0) stats.push(`bez dopasowania: ${unmatchedIds.length}`);
    if (unmatchedStoredCount > 0) stats.push(`niepowiązane wpisy z zapisu sesji: ${unmatchedStoredCount}`);
    detailSentence =
      ` Aby uniknąć przeskoczenia uzasadnień i weryfikacji po przenumerowaniu w:id, dopasowano metadane po treści zmian ` +
      `(autor, rodzaj, tekst i kontekst akapitu): ${stats.join('; ')}.`;
    if (flaggedChangeIds.length > 0) {
      detailSentence +=
        ` Dla niejednoznacznych lub niedopasowanych zmian (liczba: ${flaggedChangeIds.length}) ` +
        `nie przypisano metadanych z zapisu sesji i oznaczono je jako „do sprawdzenia”.`;
    }
  }

  return {
    changeReasons: repairedChangeReasons,
    warning: {
      fileName: workingFileName,
      expectedSha256,
      actualSha256,
      repairedCount,
      ambiguousCount: ambiguousIds.length,
      unmatchedCount: unmatchedIds.length,
      flaggedChangeIds,
      message: `${baseSentence}${detailSentence}`,
    },
  };
}

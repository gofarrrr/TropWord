import test from 'node:test';
import assert from 'node:assert/strict';
import type { CitationVerification, DocumentModel, ParagraphBlock } from '../core/types';
import {
  AMBIGUOUS_REPAIR_REASON,
  UNMATCHED_REPAIR_REASON,
  buildChangeFingerprints,
  repairChangeReasonsOnExternalEdit,
  type ChangeContentFingerprint,
} from './sidecar-repair';

const VERIFIED: CitationVerification = {
  citation: { kind: 'act', text: 'art. 471 k.c.' },
  checks: [
    { check: 'register', registry: 'ELI', status: 'found' },
    { check: 'in_force', status: 'in_force' },
  ],
  words: 'art. 471 k.c. obowiązuje (ELI).',
};

const OPEN_CHECK: CitationVerification = {
  citation: { kind: 'act', text: 'art. 483 k.c.' },
  checks: [],
  words: '',
};

function makeModel(blocks: ParagraphBlock[]): DocumentModel {
  return {
    docId: 'doc_test',
    fileName: 'Umowa.docx',
    originalPath: '/tmp/Umowa.docx',
    workingPath: '/tmp/Umowa.asystent.docx',
    sessionPath: '/tmp/Umowa.asystent.session.json',
    originalSha256: 'orig_sha',
    docRevision: 2,
    mode: 'review',
    metadata: { title: '', headerText: '', footerText: '', creator: '', lastModifiedBy: '' },
    blocks,
    comments: [],
    lastCheckpointAt: null,
  };
}

function para(anchorId: string, segments: ParagraphBlock['segments'], extra?: Partial<ParagraphBlock>): ParagraphBlock {
  return {
    kind: 'paragraph',
    anchorId,
    style: 'Normal',
    segments,
    ...extra,
  };
}

test('R-WC2 unit: re-pairs changeReasons and verifications after w:id swap and strips stale proposalChangeIds', () => {
  const beforeModel = makeModel([
    para('p_001', [
      { id: 's1', type: 'text', text: 'Termin ' },
      { id: 's2', type: 'del', text: '14', author: 'Asystent', changeId: 'chg_3', ooxmlId: '3' },
      { id: 's3', type: 'ins', text: '30', author: 'Asystent', changeId: 'chg_3', ooxmlId: '4' },
      { id: 's4', type: 'text', text: ' dni.' },
    ]),
    para(
      'p_002',
      [{ id: 's5', type: 'ins', text: 'Nowa klauzula.', author: 'Asystent', changeId: 'chg_5', ooxmlId: '5' }],
      { isNewTrackedParagraph: true, trackedAuthor: 'Asystent', trackedChangeId: 'chg_5' },
    ),
  ]);

  const storedChangeReasons = {
    chg_3: {
      reason: 'Wydłużenie terminu na podstawie art. 471 k.c.',
      legalBasis: ['art. 471 k.c.'],
      needsVerification: false,
      detectedCitations: ['art. 471 k.c.'],
      verifications: [VERIFIED],
      proposalChangeIds: ['chg_3', 'chg_4'],
      proposalRevisions: [{ kind: 'deletion', text: '14' }, { kind: 'insertion', text: '30' }],
    },
    chg_5: {
      reason: 'Klauzula porządkowa.',
      legalBasis: [],
      needsVerification: false,
      detectedCitations: [],
      proposalChangeIds: ['chg_5', 'chg_4'],
      proposalRevisions: [{ kind: 'insertion', text: 'Nowa klauzula.' }],
    },
  };

  const storedFingerprints = buildChangeFingerprints(beforeModel, storedChangeReasons);
  assert.ok(storedFingerprints);
  assert.deepEqual(Object.keys(storedFingerprints).sort(), ['chg_3', 'chg_5']);

  // WordCraft renumbers: old chg_3 -> chg_1, old chg_5 -> chg_3 (direct collision!)
  const afterModel = makeModel([
    para('p_001', [
      { id: 's1', type: 'text', text: 'Termin ' },
      { id: 's2', type: 'del', text: '14', author: 'Asystent', changeId: 'chg_1', ooxmlId: '1' },
      { id: 's3', type: 'ins', text: '30', author: 'Asystent', changeId: 'chg_1', ooxmlId: '2' },
      { id: 's4', type: 'text', text: ' dni.' },
    ]),
    para(
      'p_002',
      [{ id: 's5', type: 'ins', text: 'Nowa klauzula.', author: 'Asystent', changeId: 'chg_3', ooxmlId: '3' }],
      { isNewTrackedParagraph: true, trackedAuthor: 'Asystent', trackedChangeId: 'chg_3' },
    ),
  ]);

  const outcome = repairChangeReasonsOnExternalEdit({
    workingFileName: 'Umowa.asystent.docx',
    expectedSha256: 'sha_old',
    actualSha256: 'sha_new',
    model: afterModel,
    storedChangeReasons,
    storedFingerprints,
  });

  assert.equal(outcome.warning.repairedCount, 2);
  assert.equal(outcome.warning.ambiguousCount, 0);
  assert.equal(outcome.warning.unmatchedCount, 0);
  assert.deepEqual(outcome.warning.flaggedChangeIds, []);

  assert.equal(outcome.changeReasons.chg_1.reason, storedChangeReasons.chg_3.reason);
  assert.deepEqual(outcome.changeReasons.chg_1.verifications, [VERIFIED]);
  assert.deepEqual(
    outcome.changeReasons.chg_1.proposalChangeIds,
    ['chg_1', 'chg_2'],
    'proposalChangeIds must be rebuilt from current paired ooxmlIds, never keeping stale chg_3/chg_4',
  );
  assert.equal(outcome.changeReasons.chg_1.proposalRevisions, undefined, 'stale proposalRevisions must be stripped');

  assert.equal(outcome.changeReasons.chg_3.reason, storedChangeReasons.chg_5.reason);
  assert.equal(outcome.changeReasons.chg_3.proposalChangeIds, undefined, 'single-revision change must not inherit stale proposalChangeIds');
  assert.equal(outcome.changeReasons.chg_3.verifications, undefined);
  assert.equal(outcome.changeReasons.chg_3.needsVerification, false);
});

test('R-WC2 unit: disambiguates identical edits in different paragraphs using paragraphContext', () => {
  const beforeModel = makeModel([
    para('p_001', [
      { id: 's1', type: 'text', text: 'Płatność w ' },
      { id: 's2', type: 'del', text: '14', author: 'Asystent', changeId: 'chg_1', ooxmlId: '1' },
      { id: 's3', type: 'ins', text: '30', author: 'Asystent', changeId: 'chg_1', ooxmlId: '2' },
      { id: 's4', type: 'text', text: ' dni.' },
    ]),
    para('p_002', [
      { id: 's5', type: 'text', text: 'Reklamacja w ' },
      { id: 's6', type: 'del', text: '14', author: 'Asystent', changeId: 'chg_3', ooxmlId: '3' },
      { id: 's7', type: 'ins', text: '30', author: 'Asystent', changeId: 'chg_3', ooxmlId: '4' },
      { id: 's8', type: 'text', text: ' dni.' },
    ]),
  ]);

  const storedChangeReasons = {
    chg_1: {
      reason: 'Termin płatności (art. 471 k.c.).',
      legalBasis: ['art. 471 k.c.'],
      needsVerification: false,
      detectedCitations: ['art. 471 k.c.'],
      verifications: [VERIFIED],
    },
    chg_3: {
      reason: 'Termin reklamacji.',
      legalBasis: [],
      needsVerification: false,
      detectedCitations: [],
    },
  };
  const storedFingerprints = buildChangeFingerprints(beforeModel, storedChangeReasons);

  // Swap w:ids completely: p_001 gets chg_3, p_002 gets chg_1
  const afterModel = makeModel([
    para('p_001', [
      { id: 's1', type: 'text', text: 'Płatność w ' },
      { id: 's2', type: 'del', text: '14', author: 'Asystent', changeId: 'chg_3', ooxmlId: '3' },
      { id: 's3', type: 'ins', text: '30', author: 'Asystent', changeId: 'chg_3', ooxmlId: '4' },
      { id: 's4', type: 'text', text: ' dni.' },
    ]),
    para('p_002', [
      { id: 's5', type: 'text', text: 'Reklamacja w ' },
      { id: 's6', type: 'del', text: '14', author: 'Asystent', changeId: 'chg_1', ooxmlId: '1' },
      { id: 's7', type: 'ins', text: '30', author: 'Asystent', changeId: 'chg_1', ooxmlId: '2' },
      { id: 's8', type: 'text', text: ' dni.' },
    ]),
  ]);

  const outcome = repairChangeReasonsOnExternalEdit({
    workingFileName: 'Umowa.asystent.docx',
    expectedSha256: 'a',
    actualSha256: 'b',
    model: afterModel,
    storedChangeReasons,
    storedFingerprints,
  });

  assert.equal(outcome.warning.repairedCount, 2);
  assert.equal(outcome.changeReasons.chg_3.reason, 'Termin płatności (art. 471 k.c.).');
  assert.deepEqual(outcome.changeReasons.chg_3.verifications, [VERIFIED]);
  assert.equal(outcome.changeReasons.chg_1.reason, 'Termin reklamacji.');
  assert.equal(outcome.changeReasons.chg_1.verifications, undefined);
});

test('R-WC2 unit: falls back to core content fingerprint when surrounding text of a unique change was edited externally', () => {
  const beforeModel = makeModel([
    para('p_001', [
      { id: 's1', type: 'text', text: 'Strony ustalają ' },
      { id: 's2', type: 'ins', text: 'karę umowną zgodnie z art. 483 k.c.', author: 'Asystent', changeId: 'chg_3', ooxmlId: '3' },
      { id: 's3', type: 'text', text: '.' },
    ]),
  ]);
  const storedChangeReasons = {
    chg_3: {
      reason: 'Podstawa kary umownej.',
      legalBasis: ['art. 483 k.c.'],
      needsVerification: true,
      detectedCitations: ['art. 483 k.c.'],
      verifications: [OPEN_CHECK],
    },
  };
  const storedFingerprints = buildChangeFingerprints(beforeModel, storedChangeReasons);

  // External editor renumbered chg_3 -> chg_1 AND edited plain text at the end of the paragraph.
  const afterModel = makeModel([
    para('p_001', [
      { id: 's1', type: 'text', text: 'Strony ustalają ' },
      { id: 's2', type: 'ins', text: 'karę umowną zgodnie z art. 483 k.c.', author: 'Asystent', changeId: 'chg_1', ooxmlId: '1' },
      { id: 's3', type: 'text', text: ' w złotych polskich.' },
    ]),
  ]);

  const outcome = repairChangeReasonsOnExternalEdit({
    workingFileName: 'Umowa.asystent.docx',
    expectedSha256: 'a',
    actualSha256: 'b',
    model: afterModel,
    storedChangeReasons,
    storedFingerprints,
  });

  assert.equal(outcome.warning.repairedCount, 1);
  assert.equal(outcome.changeReasons.chg_1.reason, 'Podstawa kary umownej.');
  assert.deepEqual(outcome.changeReasons.chg_1.verifications, [OPEN_CHECK]);
  assert.equal(outcome.changeReasons.chg_1.needsVerification, true);
});

test('R-WC2 unit: fails closed on ambiguous match — attaches NO metadata and marks both changes do sprawdzenia', () => {
  // Two identical Assistant insertions in identical paragraphs (one verified, one open).
  const beforeModel = makeModel([
    para('p_001', [{ id: 's1', type: 'ins', text: 'art. 471 k.c.', author: 'Asystent', changeId: 'chg_1', ooxmlId: '1', detectedCitations: ['art. 471 k.c.'] }]),
    para('p_002', [{ id: 's2', type: 'ins', text: 'art. 471 k.c.', author: 'Asystent', changeId: 'chg_2', ooxmlId: '2', detectedCitations: ['art. 471 k.c.'] }]),
  ]);
  const storedChangeReasons = {
    chg_1: {
      reason: 'Pierwsze użycie.',
      legalBasis: ['art. 471 k.c.'],
      needsVerification: false,
      detectedCitations: ['art. 471 k.c.'],
      verifications: [VERIFIED],
    },
    chg_2: {
      reason: 'Drugie użycie.',
      legalBasis: ['art. 471 k.c.'],
      needsVerification: true,
      detectedCitations: ['art. 471 k.c.'],
      verifications: [OPEN_CHECK],
    },
  };
  const storedFingerprints = buildChangeFingerprints(beforeModel, storedChangeReasons);

  const afterModel = makeModel([
    para('p_001', [{ id: 's1', type: 'ins', text: 'art. 471 k.c.', author: 'Asystent', changeId: 'chg_10', ooxmlId: '10', detectedCitations: ['art. 471 k.c.'] }]),
    para('p_002', [{ id: 's2', type: 'ins', text: 'art. 471 k.c.', author: 'Asystent', changeId: 'chg_11', ooxmlId: '11', detectedCitations: ['art. 471 k.c.'] }]),
  ]);

  const outcome = repairChangeReasonsOnExternalEdit({
    workingFileName: 'Umowa.asystent.docx',
    expectedSha256: 'a',
    actualSha256: 'b',
    model: afterModel,
    storedChangeReasons,
    storedFingerprints,
  });

  assert.equal(outcome.warning.repairedCount, 0);
  assert.equal(outcome.warning.ambiguousCount, 2);
  assert.deepEqual(outcome.warning.flaggedChangeIds.sort(), ['chg_10', 'chg_11']);
  assert.match(outcome.warning.message, /niejednoznaczne: 2/);
  assert.match(outcome.warning.message, /do sprawdzenia/);

  for (const id of ['chg_10', 'chg_11']) {
    assert.equal(outcome.changeReasons[id].reason, AMBIGUOUS_REPAIR_REASON);
    assert.equal(outcome.changeReasons[id].needsVerification, true);
    assert.equal(outcome.changeReasons[id].verifications, undefined, 'must NOT attach stored verified status');
    assert.deepEqual(outcome.changeReasons[id].legalBasis, []);
  }
});

test('R-WC2 unit: fails closed when Assistant change text was modified externally or sidecar lacks changeFingerprints', () => {
  const afterModel = makeModel([
    para('p_001', [
      { id: 's1', type: 'ins', text: 'Zmieniony tekst bez odpowiednika.', author: 'Asystent', changeId: 'chg_1', ooxmlId: '1' },
    ]),
    para('p_002', [
      { id: 's2', type: 'ins', text: 'Poprawka kontrahenta.', author: 'Jan Kowalski', changeId: 'chg_2', ooxmlId: '2' },
    ]),
  ]);

  // Stored entry had different text (and collides on chg_1!)
  const storedChangeReasons = {
    chg_1: {
      reason: 'Stare uzasadnienie.',
      legalBasis: ['art. 471 k.c.'],
      needsVerification: false,
      detectedCitations: ['art. 471 k.c.'],
      verifications: [VERIFIED],
    },
  };
  const storedFingerprints: Record<string, ChangeContentFingerprint> = {
    chg_1: {
      author: 'Asystent',
      kind: 'edit',
      oldText: '',
      newText: 'Oryginalny tekst Asystenta.',
      paragraphContext: 'Oryginalny tekst Asystenta.',
    },
  };

  const outcome = repairChangeReasonsOnExternalEdit({
    workingFileName: 'Umowa.asystent.docx',
    expectedSha256: 'a',
    actualSha256: 'b',
    model: afterModel,
    storedChangeReasons,
    storedFingerprints,
  });

  assert.equal(outcome.warning.repairedCount, 0);
  assert.equal(outcome.warning.unmatchedCount, 1);
  assert.deepEqual(outcome.warning.flaggedChangeIds, ['chg_1']);
  assert.equal(outcome.changeReasons.chg_1.reason, UNMATCHED_REPAIR_REASON);
  assert.equal(outcome.changeReasons.chg_1.needsVerification, true);
  assert.equal(outcome.changeReasons.chg_1.verifications, undefined, 'must NOT attach old verifications by bare chg_1');
  assert.equal(outcome.changeReasons.chg_2, undefined, 'foreign author change must not be falsely flagged');

  // Also test missing changeFingerprints altogether (must still fail closed, never match by bare w:id).
  const noFpOutcome = repairChangeReasonsOnExternalEdit({
    workingFileName: 'Umowa.asystent.docx',
    expectedSha256: 'a',
    actualSha256: 'b',
    model: afterModel,
    storedChangeReasons,
    storedFingerprints: undefined,
  });

  assert.equal(noFpOutcome.warning.repairedCount, 0);
  assert.equal(noFpOutcome.warning.unmatchedCount, 1);
  assert.equal(noFpOutcome.changeReasons.chg_1.needsVerification, true);
  assert.equal(noFpOutcome.changeReasons.chg_1.verifications, undefined);
});

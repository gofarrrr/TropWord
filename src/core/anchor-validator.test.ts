import test from 'node:test';
import assert from 'node:assert/strict';
import {
  validateInsertParagraph,
  validateProposeComment,
  validateProposeEdit,
} from './anchor-validator';
import { editorAdapter } from './editor-adapter';
import { formatVerificationDisplay } from './legal-audit';
import { buildSampleItContractModel } from './sample-contracts';

test('validates and applies tracked edit inside a table cell anchor', async () => {
  const model = buildSampleItContractModel();
  const validation = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'tbl_0.r_1.c_3.p_0',
    oldText: '65 000 zł',
    newText: '60 000 zł',
    reason: 'Obniżenie zaliczki Etapu I',
  });

  assert.equal(validation.ok, true);
  if (!validation.ok) return;

  const result = await editorAdapter.applyTrackedEdit(model, validation.command);
  assert.equal(result.status, 'applied');

  const snap = await editorAdapter.getStructuredSnapshot(model);
  const cell = snap.anchors.find((a) => a.anchorId === 'tbl_0.r_1.c_3.p_0');
  assert.ok(cell);
  assert.ok(cell.visibleText.includes('60'));
  assert.equal(cell.hasTrackedChanges, true);
});

test('rejects ambiguous oldText without occurrence or prefix/suffix, then accepts when disambiguated', () => {
  const model = buildSampleItContractModel();
  // p_002 contains "zwaną dalej" twice
  const ambiguous = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_002',
    oldText: 'zwaną dalej',
    newText: 'określaną dalej jako',
    reason: 'Test wielokrotnego dopasowania',
  });
  assert.equal(ambiguous.ok, false);
  if (!ambiguous.ok) {
    assert.match(ambiguous.reason, /niejednoznaczne dopasowanie \(znaleziono 2 wystąpienia\)/);
  }

  const byOccurrence = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_002',
    oldText: 'zwaną dalej',
    newText: 'określaną dalej jako',
    occurrence: 2,
    reason: 'Zmiana wyłącznie drugiego wystąpienia',
  });
  assert.equal(byOccurrence.ok, true);

  const bySuffix = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_002',
    oldText: 'zwaną dalej',
    newText: 'określaną dalej jako',
    suffix: ' „Wykonawcą”',
    reason: 'Rozróżnienie przez suffix',
  });
  assert.equal(bySuffix.ok, true);
});

test('supports full deletion with newText="" and blocks newline paragraph splitting', async () => {
  const model = buildSampleItContractModel();

  const newlineBlocked = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: 'Kodeksu cywilnego.',
    newText: 'Kodeksu cywilnego.\n2. Nowy akapit nielegalny.',
    reason: 'Próba podziału akapitu',
  });
  assert.equal(newlineBlocked.ok, false);
  if (!newlineBlocked.ok) {
    assert.match(newlineBlocked.reason, /podział akapitu/);
  }

  const delValidation = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: ' Spory rozstrzyga sąd właściwy dla siedziby Zamawiającego.',
    newText: '',
    reason: 'Usunięcie jednostronnej właściwości sądu',
  });
  assert.equal(delValidation.ok, true);
  if (!delValidation.ok) return;

  const res = await editorAdapter.applyTrackedEdit(model, delValidation.command);
  assert.equal(res.status, 'applied');
});

test('rejects stale AI anchor after lawyer manually edits paragraph', () => {
  const model = buildSampleItContractModel();
  editorAdapter.applyManualParagraphEdit(
    model,
    'p_014',
    '1. W sprawach nieuregulowanych stosuje się prawo polskie. Spory rozstrzyga Sąd Arbitrażowy przy KIG.',
    'r.pr. Jan Kowalski'
  );

  const staleAttempt = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: 'sąd właściwy dla siedziby Zamawiającego',
    newText: 'sąd właściwy według przepisów k.p.c.',
    reason: 'Spóźniona propozycja AI',
  });
  assert.equal(staleAttempt.ok, false);
  if (!staleAttempt.ok) {
    assert.match(staleAttempt.reason, /nie zastosowano:/);
  }
});

test('validates and inserts tracked paragraph and threaded comment reply', async () => {
  const model = buildSampleItContractModel();
  const insVal = validateInsertParagraph(model, {
    docId: model.docId,
    afterAnchorId: 'p_012',
    text: '3. Odpowiedzialność Stron z tytułu utraconych korzyści jest wyłączona na podstawie art. 361 § 2 k.c.',
    style: 'ListParagraph',
    reason: 'Wyłączenie lucrum cessans',
    legalBasis: ['art. 361 § 2 k.c.'],
  });
  assert.equal(insVal.ok, true);
  if (!insVal.ok) return;
  assert.equal(insVal.command.needsVerification, true);

  const insRes = await editorAdapter.insertTrackedParagraph(model, insVal.command);
  assert.equal(insRes.status, 'applied');
  assert.ok(insRes.anchorId);

  const replyVal = validateProposeComment(model, {
    docId: model.docId,
    anchorId: 'p_007',
    quote: '265 000 zł netto',
    body: 'Potwierdzono z działem zakupów — akceptujemy.',
    replyToCommentId: 'c_1',
  });
  assert.equal(replyVal.ok, true);
  if (!replyVal.ok) return;
  const replyRes = await editorAdapter.addComment(model, replyVal.command);
  assert.equal(replyRes.status, 'applied');
});

test('hard-rejects edit overlapping another author open Track Change', () => {
  const model = buildSampleItContractModel();
  // p_007 contains an open Track Change by "mec. Anna Nowak (Strona przeciwna)" for "265 000 zł netto"
  const blocked = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_007',
    oldText: '265 000 zł netto',
    newText: '250 000 zł netto',
    reason: 'Próba nadpisania cudzej otwartej zmiany',
  });

  assert.equal(blocked.ok, false);
  if (!blocked.ok) {
    assert.match(blocked.reason, /kotwica wewnątrz zmiany innego autora/i);
    assert.match(blocked.reason, /mec\. Anna Nowak/);
  }
});

test('merges Trop CitationVerification objects and clears needsVerification only when all checks pass', () => {
  const model = buildSampleItContractModel();

  // Case 1: citation without checks stays flagged needsVerification=true
  const unchecked = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: 'Kodeksu cywilnego.',
    newText: 'Kodeksu cywilnego (art. 471 k.c.).',
    reason: 'Doprecyzowanie podstawy',
    legalBasis: ['art. 471 k.c.'],
  });
  assert.equal(unchecked.ok, true);
  if (!unchecked.ok) return;
  assert.equal(unchecked.command.needsVerification, true);
  assert.equal(unchecked.command.verifications[0].checks.length, 0);
  assert.equal(unchecked.command.verifications[0].words, '');
  assert.equal(
    formatVerificationDisplay(unchecked.command.verifications[0]),
    'do sprawdzenia: nic nie sprawdzono'
  );

  // Case 2: citation with found + checked_found clears needsVerification=false automatically
  const verified = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: 'Kodeksu cywilnego.',
    newText: 'Kodeksu cywilnego (art. 471 k.c.).',
    reason: 'Doprecyzowanie podstawy zweryfikowanej w ELI',
    legalBasis: ['art. 471 k.c.'],
    verifications: [
      {
        citation: { kind: 'act', text: 'art. 471 k.c.' },
        checks: [
          { check: 'register', registry: 'ELI', status: 'found' },
          { check: 'quotation', status: 'checked_found' },
        ],
        words: 'przepis potwierdzony w ELI; treść zgodna z aktem obowiązującym',
      },
    ],
  });
  assert.equal(verified.ok, true);
  if (!verified.ok) return;
  assert.equal(verified.command.needsVerification, false);
});

test('L6 a verified citation matches the same citation written with a non-breaking space', () => {
  const model = buildSampleItContractModel();
  const result = validateProposeEdit(model, {
    docId: model.docId,
    anchorId: 'p_014',
    oldText: 'Kodeksu cywilnego.',
    newText: 'Kodeksu cywilnego (art.\u00A0471 k.c.).',
    reason: 'Doprecyzowanie',
    legalBasis: ['art.\u00A0471 k.c.'],
    verifications: [{
      citation: { kind: 'act', text: 'art. 471 k.c.' },
      checks: [{ check: 'in_force', status: 'in_force' }],
      words: 'Sprawdzono.',
    }],
  });
  assert.equal(result.ok, true);
  if (!result.ok) return;
  assert.equal(result.command.verifications.length, 1);
  assert.equal(result.command.needsVerification, false);
});


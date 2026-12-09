/**
 * R-WC2 (G3, docs/review/sonda-wordcraft.md):
 * Sidecar `X.asystent.session.json` previously attached `changeReasons` and `verifications`
 * by bare `w:id` (`chg_<w:id>`) without checking `workingSha256`. When another editor
 * (such as WordCraft) saves `X.asystent.docx`, it renumbers every `w:id` sequentially from 1
 * in document order (e.g. `3 → 1`, `5 → 3`). Reopening in a fresh hub silently moves the
 * Assistant's justification and `verifications` ("do sprawdzenia") onto the WRONG change.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import type { CitationVerification, DocumentSnapshot, TrackedChangeSummary } from '../../src/core/types';
import { ENGINES, call, inspect, openCase, reopenCase } from './helpers';

const sha256 = (bytes: Buffer | Uint8Array) => crypto.createHash('sha256').update(bytes).digest('hex');

const VERIFIED_CITATION: CitationVerification = {
  citation: { kind: 'act', text: 'art. 471 k.c.' },
  checks: [
    { check: 'register', registry: 'ELI', status: 'found' },
    { check: 'in_force', status: 'in_force' },
  ],
  words: 'art. 471 k.c. — przepis obowiązuje (ELI).',
};

const OPEN_VERIFICATION: CitationVerification = {
  citation: { kind: 'act', text: 'art. 483 k.c.' },
  checks: [],
  words: '',
};

/**
 * Simulates WordCraft's exact `w:id` renumbering on save: every tracked-change element
 * (`w:ins`, `w:del`, `w:moveFrom`, `w:moveTo`) in `word/document.xml` gets a fresh
 * sequential `w:id` starting from 1 in document order, leaving text, authors, and dates intact.
 */
async function renumberRevisionIdsLikeWordCraft(docxBytes: Buffer): Promise<{
  bytes: Buffer;
  mapping: Array<{ oldId: string; newId: string }>;
}> {
  const zip = await JSZip.loadAsync(docxBytes);
  const entry = zip.file('word/document.xml');
  assert.ok(entry, 'word/document.xml missing in working copy');
  const xml = await entry.async('string');

  let seq = 0;
  const mapping: Array<{ oldId: string; newId: string }> = [];
  const nextXml = xml.replace(
    /(<w:(?:ins|del|moveFrom|moveTo)\b[^>]*?\bw:id=")([^"]+)(")/g,
    (_full, prefix: string, oldId: string, suffix: string) => {
      seq += 1;
      const newId = String(seq);
      mapping.push({ oldId, newId });
      return `${prefix}${newId}${suffix}`;
    },
  );
  assert.ok(seq >= 3, `expected at least 3 revision tags to renumber, got ${seq}`);
  zip.file('word/document.xml', nextXml);
  const bytes = await zip.generateAsync({ type: 'nodebuffer' });
  return { bytes, mapping };
}

for (const engine of ENGINES) {
  test(`[${engine}] R-WC2 WordCraft w:id renumbering does not jump changeReasons or verifications to the wrong change`, async (t) => {
    // recenzja-lo has 3 existing foreign revisions (w:id 0, 1, 2) in later paragraphs.
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);

    const before = await inspect(c);
    const firstPlainAnchor = before.anchors.find((a) => !a.hasTrackedChanges && a.visibleText.trim().length > 10);
    assert.ok(firstPlainAnchor, 'expected a clean paragraph before foreign revisions');

    // Assistant change #1 (gets w:id=3): carries explicit verifications (both verified and open "do sprawdzenia").
    const editReason = 'Propozycja odpowiedzialności na podstawie art. 471 k.c. i art. 483 k.c.';
    const editedToken = `${firstPlainAnchor.visibleText.trim().split(/\s+/)[0]} zmodyfikowane`;
    const firstWord = firstPlainAnchor.visibleText.trim().split(/\s+/)[0];
    const chg1 = await call(c, 'propose_edit', {
      anchorId: firstPlainAnchor.anchorId,
      oldText: firstWord,
      occurrence: 1,
      newText: editedToken,
      reason: editReason,
      legalBasis: ['art. 471 k.c.', 'art. 483 k.c.'],
      verifications: [VERIFIED_CITATION, OPEN_VERIFICATION],
    });
    assert.equal(chg1.status, 'applied', chg1.reason);

    // Assistant change #2 (plain paragraph, no citations, no verifications).
    const clause2Text = 'Klauzula porządkowa numer jeden bez cytowań.';
    const clause2Reason = 'Uporządkowanie postanowień końcowych (1).';
    const chg2 = await call(c, 'propose_insert_paragraph', {
      afterAnchorId: firstPlainAnchor.anchorId,
      text: clause2Text,
      reason: clause2Reason,
    });
    assert.equal(chg2.status, 'applied', chg2.reason);

    // Assistant change #3 (plain paragraph, no citations, no verifications; guarantees a collision with old w:id=3 on both engines).
    const clause3Text = 'Klauzula porządkowa numer dwa bez cytowań.';
    const clause3Reason = 'Uporządkowanie postanowień końcowych (2).';
    const chg3 = await call(c, 'propose_insert_paragraph', {
      afterAnchorId: chg2.anchorId ?? firstPlainAnchor.anchorId,
      text: clause3Text,
      reason: clause3Reason,
    });
    assert.equal(chg3.status, 'applied', chg3.reason);

    // Simulate WordCraft saving X.asystent.docx: sequential w:id renumbering 1..N in document order.
    const originalWorkingBytes = fs.readFileSync(c.workingPath);
    const { bytes: renumberedBytes, mapping } = await renumberRevisionIdsLikeWordCraft(originalWorkingBytes);
    assert.ok(
      mapping.some((m) => m.oldId !== m.newId),
      `expected w:id renumbering to change ids, got ${JSON.stringify(mapping)}`,
    );
    fs.writeFileSync(c.workingPath, renumberedBytes);

    // Reopen in a fresh hub (simulating restart after external WordCraft edit).
    const reopened = await reopenCase(c);
    const inspected = await inspect(reopened) as unknown as DocumentSnapshot;
    const changes = inspected.trackedChanges as TrackedChangeSummary[];

    const reloadedEdit = changes.find(
      (ch) => ch.author === 'Asystent' && ch.newText.includes('zmodyfikowane'),
    );
    const reloadedClause2 = changes.find(
      (ch) => ch.author === 'Asystent' && ch.newText.includes('numer jeden'),
    );
    const reloadedClause3 = changes.find(
      (ch) => ch.author === 'Asystent' && ch.newText.includes('numer dwa'),
    );

    assert.ok(reloadedEdit, 'Assistant edit #1 must still be present after renumbering');
    assert.ok(reloadedClause2, 'Assistant paragraph #2 must still be present after renumbering');
    assert.ok(reloadedClause3, 'Assistant paragraph #3 must still be present after renumbering');

    // Plain changes #2 and #3 MUST NEVER receive edit #1's verifications or reason!
    assert.deepEqual(
      reloadedClause2.verifications,
      [],
      'clause #2 must NEVER receive edit #1 verifications after w:id renumbering',
    );
    assert.equal(reloadedClause2.reason, clause2Reason, 'clause #2 must keep its own reason, not inherit edit #1');
    assert.equal(reloadedClause2.needsVerification, false, 'clause #2 must not wrongly get edit #1 verification flag');

    assert.deepEqual(
      reloadedClause3.verifications,
      [],
      'clause #3 must NEVER receive edit #1 verifications after w:id renumbering',
    );
    assert.equal(reloadedClause3.reason, clause3Reason, 'clause #3 must keep its own reason, not inherit edit #1');
    assert.equal(reloadedClause3.needsVerification, false, 'clause #3 must not wrongly get edit #1 verification flag');

    // Change #1 MUST keep its justification, verifications, and open "do sprawdzenia" flag.
    assert.equal(reloadedEdit.reason, editReason, 'edit #1 must keep its own reason after w:id renumbering');
    assert.equal(reloadedEdit.needsVerification, true, 'edit #1 must keep its open verification flag');
    assert.deepEqual(
      reloadedEdit.verifications.map((v) => v.citation.text),
      ['art. 471 k.c.', 'art. 483 k.c.'],
      'edit #1 must keep its exact verifications after w:id renumbering',
    );

    // External edit between hub sessions must be detected and surfaced as a Polish warning in snapshot.
    const snapshot = inspected as DocumentSnapshot & {
      externalWorkingCopyWarning?: { fileName: string; message: string; repairedCount: number; flaggedChangeIds: string[] };
    };
    assert.ok(
      snapshot.externalWorkingCopyWarning,
      'snapshot must surface externalWorkingCopyWarning when X.asystent.docx sha differs from workingSha256',
    );
    assert.match(snapshot.externalWorkingCopyWarning.message, /recenzja-lo\.asystent\.docx/);
    assert.match(snapshot.externalWorkingCopyWarning.message, /sha256/i);
    assert.equal(snapshot.externalWorkingCopyWarning.repairedCount, 3);
    assert.deepEqual(snapshot.externalWorkingCopyWarning.flaggedChangeIds, []);

    // Re-paired changes must still be decidable cleanly (stale proposalChangeIds were stripped).
    const acceptClause2 = await reopened.hub.resolveChange(reopened.docId, reloadedClause2.changeId, 'accept');
    assert.equal(acceptClause2.result.status, 'applied', acceptClause2.decisionMessage);
  });

  test(`[${engine}] R-WC2 writes workingSha256 on every hub save, keeps happy path silent, and loads legacy sidecars without workingSha256`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);

    const before = await inspect(c);
    const target = before.anchors.find((a) => a.visibleText.includes('dwóch'));
    assert.ok(target);

    const prop = await call(c, 'propose_edit', {
      anchorId: target.anchorId,
      oldText: 'dwóch',
      occurrence: 1,
      newText: 'trzech',
      reason: 'Zmiana liczby egzemplarzy (art. 471 k.c.).',
      legalBasis: ['art. 471 k.c.'],
      verifications: [VERIFIED_CITATION],
    });
    assert.equal(prop.status, 'applied', prop.reason);

    const sessionPath = path.join(c.dir, 'umowa-lo.asystent.session.json');
    const sidecarAfterEdit = JSON.parse(fs.readFileSync(sessionPath, 'utf8'));
    assert.equal(
      sidecarAfterEdit.workingSha256,
      sha256(fs.readFileSync(c.workingPath)),
      'sidecar workingSha256 must match actual X.asystent.docx sha256 after hub write',
    );
    assert.ok(sidecarAfterEdit.changeFingerprints, 'sidecar must record additive changeFingerprints');

    // Happy path reopen (no external edit): identical metadata, NO externalWorkingCopyWarning.
    const happyReopen = await reopenCase(c);
    const happySnap = await inspect(happyReopen) as unknown as DocumentSnapshot;
    assert.equal(happySnap.externalWorkingCopyWarning, undefined, 'happy path must not emit externalWorkingCopyWarning');
    const happyChange = happySnap.trackedChanges.find((ch) => ch.newText.includes('trzech'));
    assert.ok(happyChange);
    assert.equal(happyChange.reason, 'Zmiana liczby egzemplarzy (art. 471 k.c.).');
    assert.equal(happyChange.needsVerification, false);

    // Legacy sidecar (strip workingSha256 and changeFingerprints): must still load cleanly with NO warning.
    const legacySidecar = { ...sidecarAfterEdit };
    delete legacySidecar.workingSha256;
    delete legacySidecar.changeFingerprints;
    fs.writeFileSync(sessionPath, JSON.stringify(legacySidecar, null, 2));

    const legacyReopen = await reopenCase(c);
    const legacySnap = await inspect(legacyReopen) as unknown as DocumentSnapshot;
    assert.equal(legacySnap.externalWorkingCopyWarning, undefined, 'legacy sidecar without workingSha256 must load without false warning');
    const legacyChange = legacySnap.trackedChanges.find((ch) => ch.newText.includes('trzech'));
    assert.ok(legacyChange);
    assert.equal(legacyChange.reason, 'Zmiana liczby egzemplarzy (art. 471 k.c.).');
    assert.equal(legacyChange.needsVerification, false);

    // Next hub write upgrades legacy sidecar with workingSha256.
    await legacyReopen.hub.saveWorkingCopy(legacyReopen.docId);
    const upgraded = JSON.parse(fs.readFileSync(sessionPath, 'utf8'));
    assert.equal(upgraded.workingSha256, sha256(fs.readFileSync(c.workingPath)));
  });

  test(`[${engine}] R-WC2 fails closed on ambiguous identical changes after external renumbering — never attaches verifications and marks both do sprawdzenia`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);

    // Two identical Assistant paragraphs with identical text & paragraph context, but DIFFERENT verification status!
    const identicalText = 'Zobowiązanie stosuje się zgodnie z art. 471 k.c.';
    const first = await call(c, 'propose_insert_paragraph', {
      afterAnchorId: 'p_002',
      text: identicalText,
      reason: 'Pierwsza klauzula — zweryfikowana.',
      legalBasis: ['art. 471 k.c.'],
      verifications: [VERIFIED_CITATION],
    });
    assert.equal(first.status, 'applied', first.reason);

    const second = await call(c, 'propose_insert_paragraph', {
      afterAnchorId: 'p_004',
      text: identicalText,
      reason: 'Druga klauzula — niezweryfikowana.',
      legalBasis: ['art. 471 k.c.'],
      verifications: [{ citation: { kind: 'act', text: 'art. 471 k.c.' }, checks: [], words: '' }],
    });
    assert.equal(second.status, 'applied', second.reason);

    // Simulate external save renumbering all w:ids (and modifying working copy sha256).
    const zip = await JSZip.loadAsync(fs.readFileSync(c.workingPath));
    const xml = await zip.file('word/document.xml')!.async('string');
    let nextId = 50;
    zip.file(
      'word/document.xml',
      xml.replace(/(<w:(?:ins|del)\b[^>]*?\bw:id=")([^"]+)(")/g, (_m, p, _id, s) => `${p}${++nextId}${s}`),
    );
    fs.writeFileSync(c.workingPath, await zip.generateAsync({ type: 'nodebuffer' }));

    const reopened = await reopenCase(c);
    const snap = await inspect(reopened) as unknown as DocumentSnapshot;
    const matches = snap.trackedChanges.filter((ch) => ch.author === 'Asystent' && /art\.\s*471\s*k\.c\./.test(ch.newText));
    assert.equal(matches.length, 2);

    // Fail closed: NEITHER change may inherit the verified status; BOTH stay "do sprawdzenia"!
    for (const ch of matches) {
      assert.equal(ch.needsVerification, true, 'ambiguous change must stay needsVerification=true');
      assert.doesNotMatch(ch.reason, /Pierwsza klauzula|Druga klauzula/, 'must not attach either old reason');
      assert.match(ch.reason, /niejednoznaczne|do sprawdzenia/i);
      for (const v of ch.verifications) {
        assert.equal(v.checks.length, 0, 'must NEVER attach verified checks onto an ambiguous change');
      }
    }

    assert.ok(snap.externalWorkingCopyWarning);
    assert.equal(snap.externalWorkingCopyWarning.ambiguousCount, 2);
    assert.equal(snap.externalWorkingCopyWarning.flaggedChangeIds.length, 2);
    assert.match(snap.externalWorkingCopyWarning.message, /do sprawdzenia/);

    // Bulk acceptance of Assistant changes must refuse while ambiguous changes remain flagged.
    const bulk = await reopened.hub.acceptAllChanges(reopened.docId, 'Asystent');
    assert.equal(bulk.acceptedCount, 0, 'bulk accept must refuse while fail-closed ambiguous changes are flagged');
    assert.match(bulk.decisionMessage, /do sprawdzenia/);
  });

  test(`[${engine}] R-WC2 fails closed when external editor alters Assistant change text — drops stale verification and persists do sprawdzenia`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);

    const before = await inspect(c);
    const target = before.anchors.find((a) => !a.hasTrackedChanges && a.visibleText.trim().length > 10);
    assert.ok(target);
    const word = target.visibleText.trim().split(/\s+/)[0];

    // Change #1 carries a verified citation.
    const chg1 = await call(c, 'propose_edit', {
      anchorId: target.anchorId,
      oldText: word,
      occurrence: 1,
      newText: `${word} bezspornie`,
      reason: 'Sprawdzona podstawa z art. 471 k.c.',
      legalBasis: ['art. 471 k.c.'],
      verifications: [VERIFIED_CITATION],
    });
    assert.equal(chg1.status, 'applied', chg1.reason);

    // Change #2 is an unrelated plain paragraph.
    const chg2 = await call(c, 'propose_insert_paragraph', {
      afterAnchorId: target.anchorId,
      text: 'Klauzula czysta bez cytowań.',
      reason: 'Dodatek redakcyjny.',
    });
    assert.equal(chg2.status, 'applied', chg2.reason);

    // External editor alters Change #1's text AND renumbers all w:ids so Change #2 collides with Change #1's old w:id.
    const { bytes: renumbered } = await renumberRevisionIdsLikeWordCraft(fs.readFileSync(c.workingPath));
    const zip = await JSZip.loadAsync(renumbered);
    const xml = await zip.file('word/document.xml')!.async('string');
    assert.ok(xml.includes('bezspornie'), 'expected inserted token in working copy XML');
    zip.file('word/document.xml', xml.replace('bezspornie', 'zmienione-zewnetrznie'));
    fs.writeFileSync(c.workingPath, await zip.generateAsync({ type: 'nodebuffer' }));

    const reopened = await reopenCase(c);
    const snap = await inspect(reopened) as unknown as DocumentSnapshot;

    const altered = snap.trackedChanges.find((ch) => ch.newText.includes('zmienione-zewnetrznie'));
    const plain = snap.trackedChanges.find((ch) => ch.newText.includes('Klauzula czysta'));
    assert.ok(altered, 'altered Assistant change must be listed');
    assert.ok(plain, 'plain Assistant change must be listed');

    // Altered change must NOT inherit verified status; it must be marked "do sprawdzenia".
    assert.equal(altered.needsVerification, true, 'unmatched altered Assistant change must be marked do sprawdzenia');
    assert.deepEqual(altered.verifications, [], 'stale verification must NOT attach to altered change');
    assert.doesNotMatch(altered.reason, /Sprawdzona podstawa/);
    assert.match(altered.reason, /do sprawdzenia/i);

    // Plain change must keep its own reason and NEVER inherit Change #1's verification!
    assert.equal(plain.reason, 'Dodatek redakcyjny.');
    assert.deepEqual(plain.verifications, []);
    assert.equal(plain.needsVerification, false);

    assert.ok(snap.externalWorkingCopyWarning);
    assert.equal(snap.externalWorkingCopyWarning.repairedCount, 1);
    assert.equal(snap.externalWorkingCopyWarning.unmatchedCount, 1);
    assert.deepEqual(snap.externalWorkingCopyWarning.flaggedChangeIds, [altered.changeId]);

    // Saving reconciled copy updates workingSha256 (clearing external warning on next open) while KEEPING do sprawdzenia on altered change.
    await reopened.hub.saveWorkingCopy(reopened.docId);
    const reopenedAgain = await reopenCase(reopened);
    const snapAgain = await inspect(reopenedAgain) as unknown as DocumentSnapshot;
    assert.equal(snapAgain.externalWorkingCopyWarning, undefined, 'after hub save, workingSha256 matches on next open');
    const alteredAgain = snapAgain.trackedChanges.find((ch) => ch.newText.includes('zmienione-zewnetrznie'));
    assert.ok(alteredAgain);
    assert.equal(alteredAgain.needsVerification, true, 'unresolved fail-closed flag must persist across save and reopen');
  });
}

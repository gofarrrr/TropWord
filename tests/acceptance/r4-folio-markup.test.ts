/**
 * R4 (docs/PLAN-folio.md, wiersz "Atrybuty folio: w pliku"): kopia robocza zapisana przez folio trzyma atrybuty
 * `folio:*` (potrzebne folio do odrzucania zmian formatu), ale oba eksporty, `.klient.docx` i `.final.docx`, nie
 * moga ich zawierac: 0 wystapien `folio:` i przestrzeni nazw `urn:stella:folio` w calym ZIP, a LibreOffice otwiera wynik.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { ENGINES, call, inspect, occurrenceOf, openCase, type Case } from './helpers';
import { FOLIO_TRACE, traceCount, zipTexts } from './r4-helpers';
import { convertToPdf } from './soffice';

async function editedCase(engine: (typeof ENGINES)[number]): Promise<Case> {
  const c = await openCase(engine, 'umowa-lo');
  const { anchors } = await inspect(c);
  const target = anchors.find((anchor) => /Strony/.test(anchor.visibleText))!;
  const at = target.visibleText.indexOf('Strony');
  const answer = await call(c, 'propose_edit', {
    anchorId: target.anchorId, ...occurrenceOf(target.visibleText, at, 6), newText: 'Umawiające się strony', reason: 'Zmiana testowa.',
  });
  assert.equal(answer.status, 'applied', answer.reason);
  return c;
}

function opensInLibreOffice(file: string): void {
  const out = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-lo-out-'));
  try {
    const converted = convertToPdf(file, out);
    assert.equal(converted.status, 0, converted.stderr);
    assert.ok(fs.readdirSync(out).some((name) => name.endsWith('.pdf')), 'LibreOffice produced a PDF');
  } finally {
    fs.rmSync(out, { recursive: true, force: true });
  }
}

for (const engine of ENGINES) {
  test(`[${engine}] R4 both exports hold no folio: attribute and no folio namespace anywhere in the ZIP; the working copy keeps them`, async (t) => {
    const c = await editedCase(engine);
    t.after(c.cleanup);
    const working = await zipTexts(new Uint8Array(fs.readFileSync(c.workingPath)));
    if (engine === 'folio') assert.ok(traceCount(working) > 0, 'the working copy written by folio carries its markup (A1: folio needs it)');

    for (const mode of ['redline', 'clean'] as const) {
      const result = await c.hub.exportForClient(c.docId, mode, 'r.pr. Jan Kowalski');
      const exported = await zipTexts(new Uint8Array(fs.readFileSync(result.outputPath)));
      const traces = [...exported].filter(([, text]) => FOLIO_TRACE.test(text)).map(([name]) => name);
      assert.deepEqual(traces, [], `${mode}: parts with folio traces`);
      assert.equal(traceCount(exported), 0);
      assert.equal(result.leakAudit.passed, true);
      opensInLibreOffice(result.outputPath);
    }
    const afterwards = await zipTexts(new Uint8Array(fs.readFileSync(c.workingPath)));
    assert.equal(traceCount(afterwards), traceCount(working), 'exporting does not touch the working copy');
  });
}

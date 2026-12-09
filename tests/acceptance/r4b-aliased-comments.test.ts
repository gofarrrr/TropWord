/**
 * (R4c: od tej rundy hub odmawia takiego pakietu zdaniem o prefiksie, wiec test sprawdza odmowe. Czytanie po URI zostaje
 * w bibliotece i ma testy jednostkowe w src/core/assistant-comments-prefix.test.ts.)
 * R4b-2 (Sol, BLOKER): komentarze Asystenta wylaczone z wersji dla drugiej strony nie moga zostac w pliku tylko dlatego,
 * ze plik uzywa innego prefiksu dla przestrzeni WordprocessingML (zwiazanej z tym samym URI). Przestrzenie sa rozpoznawane
 * po URI. Test bierze pakiet, ktory silnik zapisal z komentarzami Asystenta, zmienia w nim prefiks `w` na `x`, otwiera
 * go w hubie i eksportuje bez komentarzy Asystenta (wybor domyslny).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, inspect, openCase } from './helpers';

const NAME = 'mec. Anna Nowak';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/**
 * The same package with the comment markup bound to the prefix `x` instead of `w`: the comments part as a whole, and in
 * the body the markers and the references, each with its own declaration of `x` (the body itself keeps `w`).
 */
async function withPrefixX(bytes: Uint8Array): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  const comments = await zip.file('word/comments.xml')!.async('string');
  zip.file('word/comments.xml', comments.replace(/<[^<>]+>/g, (tag) => tag.replace(/xmlns:w=/g, 'xmlns:x=').replace(/(?<![\w:.-])w:(?=[A-Za-z])/g, 'x:')));
  const body = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', body.replace(/<w:(commentRangeStart|commentRangeEnd|commentReference)\b([^<>]*?)w:id=("[^"]*")([^<>]*)>/g,
    (_tag, name: string, before: string, id: string, after: string) => `<x:${name} xmlns:x="${W}"${before}x:id=${id}${after}>`));
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

for (const engine of ENGINES) {
  test(`[${engine}] R4b the assistant comments are left out of the redline also when the package binds WordprocessingML to another prefix`, async (t) => {
    const source = await openCase(engine, 'umowa-lo');
    t.after(source.cleanup);
    const { anchors } = await inspect(source);
    for (const [index, anchor] of anchors.slice(0, 2).entries()) {
      const answer = await call(source, 'propose_comment', {
        anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body: `Strategia: ustąpić przy 15% (${index + 1}).`, category: 'risk',
      });
      assert.equal(answer.status, 'applied', answer.reason);
    }
    const aliased = await withPrefixX(fs.readFileSync(source.workingPath));
    const aliasedZip = await JSZip.loadAsync(aliased);
    assert.match(await aliasedZip.file('word/comments.xml')!.async('string'), /<x:comment\b/, 'the test package really uses the other prefix');
    assert.match(await aliasedZip.file('word/document.xml')!.async('string'), /<x:commentRangeStart xmlns:x=/);
    assert.doesNotMatch(await aliasedZip.file('word/document.xml')!.async('string'), /<w:comment(?:RangeStart|RangeEnd|Reference)\b/);

    const c = await openCase(engine, 'umowa-lo', LAWYER, aliased);
    t.after(c.cleanup);
    // R4c: the export no longer reads such a package by its URIs; it refuses it, in both modes, before it writes anything.
    for (const mode of ['redline', 'clean'] as const) {
      await assert.rejects(() => c.hub.exportForClient(c.docId, mode, NAME), /Eksport zablokowany\. W części pakietu word\/(?:comments|document)\.xml przestrzeń nazw „http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main” jest przypisana do prefiksu „x” zamiast „w”/, mode);
    }
    assert.equal(fs.existsSync(`${c.dir}/umowa-lo.klient.docx`), false);
  });
}

/**
 * R4c (Sol): nazwy czytane po prefiksie to przyczyna czterech obejsc eksportu: autor w x:author zwiazanym z w15,
 * x:ins albo znaczniki komentarzy z innym prefiksem przy w:body, rekord osoby w people.xml i x:creator z Dublin Core.
 * Zamiast czytac wszystko po URI, eksport (oba tryby, takze probny do list blokad) odmawia, gdy znana przestrzen nazw ma
 * nietypowy prefiks, i mowi, ktora czesc i jaki prefiks. Pliki z typowymi prefiksami (fikstury) nic nie traca.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, fixtureBytes, inspect, openCase, type Case } from './helpers';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const DC = 'http://purl.org/dc/elements/1.1/';
const NAME = 'mec. Anna Nowak';

type Mutation = (zip: JSZip) => Promise<void>;

const rewrite = async (zip: JSZip, name: string, change: (xml: string) => string): Promise<void> => {
  const xml = await zip.file(name)!.async('string');
  const next = change(xml);
  assert.notEqual(next, xml, `${name} was changed by the mutation`);
  zip.file(name, next);
};

const mutations: Record<string, { mutate: Mutation; prefixSentence: RegExp; withComment?: boolean; folioRefusesOnOpen?: boolean; plainSentence?: boolean }> = {
  'x:creator bound to Dublin Core': {
    mutate: (zip) => rewrite(zip, 'docProps/core.xml', (xml) => xml.replace(/<dc:creator>[^<]*<\/dc:creator>/, `<x:creator xmlns:x="${DC}">Asystent</x:creator>`)),
    prefixSentence: /docProps\/core\.xml przestrzeń nazw „http:\/\/purl\.org\/dc\/elements\/1\.1\/” jest przypisana do prefiksu „x” zamiast „dc”/,
  },
  'a person record whose presenceInfo, userId and providerId use a prefix bound to w15': {
    mutate: async (zip) => {
      zip.file('word/people.xml', `<p:people xmlns:p="${W15}"><p:person p:author="Asystent"><p:presenceInfo p:providerId="AD" p:userId="S::asystent@kancelaria.example::0001"/></p:person></p:people>`);
      await rewrite(zip, '[Content_Types].xml', (xml) => xml.replace('</Types>', '<Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/></Types>'));
      await rewrite(zip, 'word/_rels/document.xml.rels', (xml) => xml.replace('</Relationships>', '<Relationship Id="rIdPeople1" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/></Relationships>'));
    },
    prefixSentence: /word\/people\.xml przestrzeń nazw „http:\/\/schemas\.microsoft\.com\/office\/word\/2012\/wordml” jest przypisana do prefiksu „p” zamiast „w15”/,
  },
  'a foreign w:ins written with another prefix while w:body stays w:': {
    mutate: (zip) => rewrite(zip, 'word/document.xml', (xml) => xml.replace(/(<w:p\b[^>]*>)/, `$1<x:ins xmlns:x="${W}" x:id="900" x:author="Anna Kowalska" x:date="2026-01-01T00:00:00Z"><w:r><w:t>Obca wstawka</w:t></w:r></x:ins>`)),
    prefixSentence: /word\/document\.xml przestrzeń nazw „http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main” jest przypisana do prefiksu „x” zamiast „w”/,
  },
  'comment range and reference tags with another prefix': {
    withComment: true,
    mutate: (zip) => rewrite(zip, 'word/document.xml', (xml) => xml.replace(/<w:(commentRangeStart|commentRangeEnd|commentReference)\b([^<>]*?)w:id=("[^"]*")([^<>]*)>/g,
      (_tag, name: string, before: string, id: string, after: string) => `<x:${name} xmlns:x="${W}"${before}x:id=${id}${after}>`)),
    prefixSentence: /word\/document\.xml przestrzeń nazw „http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main” jest przypisana do prefiksu „x” zamiast „w”/,
  },
  'R4d dc:creator under a prefix with a non-ASCII letter (xmlns:ż)': {
    mutate: (zip) => rewrite(zip, 'docProps/core.xml', (xml) => xml.replace(/<dc:creator>[^<]*<\/dc:creator>/, `<ż:creator xmlns:ż="${DC}">Asystent</ż:creator>`)),
    prefixSentence: /docProps\/core\.xml przestrzeń nazw „http:\/\/purl\.org\/dc\/elements\/1\.1\/” jest przypisana do prefiksu „ż” zamiast „dc”/,
  },
  'R4d a foreign tracked insertion under a prefix with a non-ASCII letter (xmlns:ω)': {
    mutate: (zip) => rewrite(zip, 'word/document.xml', (xml) => xml.replace(/(<w:p\b[^>]*>)/, `$1<ω:ins xmlns:ω="${W}" ω:id="902" ω:author="Anna Kowalska" ω:date="2026-01-01T00:00:00Z"><w:r><w:t>Obca wstawka</w:t></w:r></ω:ins>`)),
    prefixSentence: /word\/document\.xml przestrzeń nazw „http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main” jest przypisana do prefiksu „ω” zamiast „w”/,
  },
  'R4d a foreign tracked insertion under the default namespace declared on an inner element': {
    mutate: (zip) => rewrite(zip, 'word/document.xml', (xml) => xml.replace(/(<w:p\b[^>]*>)/, `$1<ins xmlns="${W}" xmlns:w="${W}" w:id="903" w:author="Anna Kowalska" w:date="2026-01-01T00:00:00Z"><r><t>Obca wstawka</t></r></ins>`)),
    prefixSentence: /word\/document\.xml przestrzeń nazw „http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main” jest zadeklarowana jako przestrzeń domyślna \(bez prefiksu\) zamiast prefiksu „w”/,
  },
  'R4d a part of the package that is not well-formed XML': {
    mutate: async (zip) => { zip.file('word/broken.xml', '<a><b></a>'); },
    prefixSentence: /^Część word\/broken\.xml zawiera niepoprawny składniowo XML\.$/,
    plainSentence: true,
    // The folio engine will not open a package with malformed markup at all (a refusal before any export).
    folioRefusesOnOpen: true,
  },
  'x:author bound to w15 next to w:author="Asystent" on a comment': {
    withComment: true,
    mutate: (zip) => rewrite(zip, 'word/comments.xml', (xml) => xml.replace(/<w:comment\b/, `<w:comment xmlns:x="${W15}" x:author="Foreign Author"`)),
    prefixSentence: /word\/comments\.xml przestrzeń nazw „http:\/\/schemas\.microsoft\.com\/office\/word\/2012\/wordml” jest przypisana do prefiksu „x” zamiast „w15”/,
  },
};

async function caseWith(engine: (typeof ENGINES)[number], mutation: (typeof mutations)[string]): Promise<Case & { cleanups: Array<() => void> }> {
  let bytes = fixtureBytes('umowa-lo');
  const cleanups: Array<() => void> = [];
  if (mutation.withComment) {
    const source = await openCase(engine, 'umowa-lo');
    cleanups.push(source.cleanup);
    const { anchors } = await inspect(source);
    const answer = await call(source, 'propose_comment', {
      anchorId: anchors[1].anchorId, quote: anchors[1].visibleText.slice(0, 6), body: 'Strategia: ustąpić przy 15%.', category: 'risk',
    });
    assert.equal(answer.status, 'applied', answer.reason);
    bytes = fs.readFileSync(source.workingPath);
  }
  const zip = await JSZip.loadAsync(bytes);
  await mutation.mutate(zip);
  const c = await openCase(engine, 'umowa-lo', LAWYER, Buffer.from(await zip.generateAsync({ type: 'uint8array' })));
  return { ...c, cleanups, cleanup: () => { c.cleanup(); cleanups.forEach((fn) => fn()); } };
}

for (const engine of ENGINES) {
  for (const [label, mutation] of Object.entries(mutations)) {
    test(`[${engine}] R4c both exports refuse: ${label}`, async (t) => {
      if (engine === 'folio' && mutation.folioRefusesOnOpen) {
        await assert.rejects(() => caseWith(engine, mutation), /nie udało się odczytać i nie został nadpisany/);
        return;
      }
      const c = await caseWith(engine, mutation);
      t.after(c.cleanup);
      for (const mode of ['redline', 'clean'] as const) {
        await assert.rejects(() => c.hub.exportForClient(c.docId, mode, NAME), (error: unknown) => {
          const message = error instanceof Error ? error.message : String(error);
          if (!mutation.plainSentence) assert.match(message, /^Eksport zablokowany\. W części pakietu /);
          assert.match(message, mutation.prefixSentence);
          return true;
        }, mode);
        const suffix = mode === 'redline' ? 'klient' : 'final';
        assert.equal(fs.existsSync(`${c.dir}/umowa-lo.${suffix}.docx`), false, `${mode}: a refusal writes no file`);
      }
    });
  }

  test(`[${engine}] R4c the trial export that builds the lists of blockers gives the same sentence, so the button is off`, async (t) => {
    const mutation = mutations['x:creator bound to Dublin Core'];
    const c = await caseWith(engine, mutation);
    t.after(c.cleanup);
    const lists = await c.hub.getExportInfo(c.docId);
    for (const list of [lists.clientExportBlockers, lists.cleanExportBlockers]) {
      assert.ok((list ?? []).some((sentence) => mutation.prefixSentence.test(sentence)), JSON.stringify(list));
    }
  });

  test(`[${engine}] R4c the fixtures and the files the engines write use the usual prefixes: nothing is refused`, async (t) => {
    for (const fixture of ['umowa-lo', 'recenzja-lo']) {
      const c = await openCase(engine, fixture);
      t.after(c.cleanup);
      const { anchors } = await inspect(c);
      const answer = await call(c, 'propose_comment', { anchorId: anchors[1].anchorId, quote: anchors[1].visibleText.slice(0, 6), body: 'Uwaga.', category: 'risk' });
      assert.equal(answer.status, 'applied', answer.reason);
      const out = await c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' });
      assert.ok(fs.existsSync(out.outputPath), fixture);
    }
  });
}

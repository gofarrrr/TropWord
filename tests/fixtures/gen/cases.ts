/**
 * FX-6 [GEN] (docs/SPECYFIKACJA.md section 4): rare structures that an editor does not write, as a generator. R5 freezes the
 * output of this generator as files (`tests/fixtures/gen/*.docx`, listed with their SHA-256 in `OPIS.md`), so the tests read
 * the same bytes on every machine and every run; `r5-fx6-frozen.test.ts` also checks that the generator still gives the same
 * bytes, so the definitions and the frozen files cannot drift apart. Regenerate with `npx tsx tests/fixtures/gen/build.ts`.
 * The cases are drawn from the structures of `src/hub/foreign-*.test.ts`. Synthetic data only.
 */
import JSZip from 'jszip';
import { withPackageSkeleton } from '../../helpers/valid-package';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const NS = `${W} xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex"`;
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const anna = 'Anna Nowak';
const piotr = 'Piotr Zieliński';
const own = 'Asystent';
const date = 'w:date="2026-01-02T10:00:00Z"';

const plain = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const document = (body: string) => `${HEAD}<w:document ${NS}><w:body>${body}</w:body></w:document>`;
const header = (inner: string) => `${HEAD}<w:hdr ${NS}>${inner}</w:hdr>`;

export interface Fx6Case {
  /** File name without extension; also the case id in the tests. */
  name: string;
  /** What structure it holds and which rule it exercises (one sentence). */
  description: string;
  parts: Record<string, string>;
}

export const FX6_CASES: readonly Fx6Case[] = [
  {
    name: 'fx6-authorless-revisions',
    description: 'Revisions with no w:author: insertion, deletion, format change, paragraph property change (a revision with no author is another author).',
    parts: {
      'word/document.xml': document(
        plain('Akapit wstępny umowy.') +
          `<w:p><w:r><w:t xml:space="preserve">Początek </w:t></w:r><w:ins w:id="40"><w:r><w:t>BezAutoraWstawka</w:t></w:r></w:ins><w:del w:id="41"><w:r><w:delText>BezAutoraUsuniecie</w:delText></w:r></w:del></w:p>` +
          `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="42"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>BezAutoraFormat</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pPrChange w:id="43"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Akapit z własnością bez autora</w:t></w:r></w:p>` +
          plain('Akapit końcowy z kwotą 1000 PLN i terminem 14 dni.'),
      ),
    },
  },
  {
    name: 'fx6-conflicting-authors',
    description: 'One revision and one comment that carry two different author attributes (w:author and w15:author): no single author.',
    parts: {
      'word/document.xml': document(
        plain('Akapit wstępny umowy.') +
          `<w:p><w:r><w:t xml:space="preserve">Tekst </w:t></w:r><w:ins w:id="50" w:author="${anna}" w15:author="${piotr}" ${date}><w:r><w:t>Sprzeczni autorzy</w:t></w:r></w:ins></w:p>` +
          `<w:p><w:commentRangeStart w:id="7"/><w:r><w:t>Zakres komentarza</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:p>` +
          plain('Akapit końcowy.'),
      ),
      'word/comments.xml': `${HEAD}<w:comments ${NS}><w:comment w:id="7" w:author="${anna}" w15:author="${piotr}" w:initials="AN" ${date}><w:p><w:r><w:t>Uwaga</w:t></w:r></w:p></w:comment></w:comments>`,
    },
  },
  {
    name: 'fx6-nested-revisions',
    description: 'Nested revisions of two and three levels: a foreign deletion in an assistant insertion; assistant, Piotr and Anna one inside the other; a foreign insertion in an assistant paragraph property change.',
    parts: {
      'word/document.xml': document(
        plain('Akapit wstępny umowy.') +
          `<w:p><w:r><w:t xml:space="preserve">Wstęp </w:t></w:r><w:ins w:id="60" w:author="${own}" ${date}><w:r><w:t xml:space="preserve">Osłona </w:t></w:r><w:del w:id="61" w:author="${anna}" ${date}><w:r><w:delText>CudzeSkreslenie</w:delText></w:r></w:del></w:ins></w:p>` +
          `<w:p><w:ins w:id="62" w:author="${own}" ${date}><w:ins w:id="63" w:author="${piotr}" ${date}><w:del w:id="64" w:author="${anna}" ${date}><w:r><w:delText>TrzyPoziomy</w:delText></w:r></w:del></w:ins></w:ins></w:p>` +
          `<w:p><w:pPr><w:pPrChange w:id="65" w:author="${own}" ${date}><w:pPr><w:rPr><w:ins w:id="66" w:author="${anna}" ${date}/></w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Akapit ze zmianą własności</w:t></w:r></w:p>` +
          plain('Akapit końcowy.'),
      ),
    },
  },
  {
    name: 'fx6-unpaired-move',
    description: 'A foreign w:moveFrom without its w:moveTo, and a w:moveTo without its source (Word writes them as a pair).',
    parts: {
      'word/document.xml': document(
        plain('Akapit wstępny umowy.') +
          `<w:p><w:moveFrom w:id="70" w:author="${anna}" ${date}><w:r><w:delText>Przeniesione</w:delText></w:r></w:moveFrom></w:p>` +
          `<w:p><w:moveTo w:id="71" w:author="${piotr}" ${date}><w:r><w:t>Przyniesione</w:t></w:r></w:moveTo></w:p>` +
          plain('Akapit końcowy.'),
      ),
    },
  },
  {
    name: 'fx6-revisions-without-id',
    description: 'Nested revisions that have no w:id (the attribute is required in OOXML and Word always writes it): two foreign deletions in two assistant insertions, one authorless insertion with no id.',
    parts: {
      'word/document.xml': document(
        plain('Akapit wstępny umowy.') +
          `<w:p><w:ins w:id="1" w:author="${own}" ${date}><w:del w:author="${anna}" ${date}><w:r><w:delText>Pierwsze</w:delText></w:r></w:del></w:ins><w:r><w:t xml:space="preserve"> i </w:t></w:r><w:ins w:id="2" w:author="${own}" ${date}><w:del w:author="${anna}" ${date}><w:r><w:delText>Drugie</w:delText></w:r></w:del></w:ins></w:p>` +
          `<w:p><w:ins><w:r><w:t>BezAutoraBezId</w:t></w:r></w:ins></w:p>` +
          plain('Akapit końcowy.'),
      ),
    },
  },
  {
    name: 'fx6-namespaced-author',
    description: 'A foreign format change whose author is written only as w15:author, next to text that the assistant edits (Word writes w:author; the guard must still see the author).',
    parts: {
      'word/document.xml': document(
        `<w:p><w:r><w:t xml:space="preserve">To jest </w:t></w:r><w:r><w:rPr><w:b/><w:rPrChange w:id="19" w15:author="${anna}" ${date}><w:rPr/></w:rPrChange></w:rPr><w:t>ważne</w:t></w:r><w:r><w:t xml:space="preserve"> postanowienie.</w:t></w:r></w:p>` +
          plain('Akapit końcowy z kwotą 1000 PLN.'),
      ),
    },
  },
  {
    name: 'fx6-repeated-ids',
    description: 'The same w:id on revisions of different authors in the body, in a header and in a nested position.',
    parts: {
      'word/document.xml': document(
        plain('Akapit wstępny umowy.') +
          `<w:p><w:ins w:id="5" w:author="${anna}" ${date}><w:r><w:t>Anna id 5</w:t></w:r></w:ins><w:r><w:t xml:space="preserve"> środek </w:t></w:r><w:ins w:id="5" w:author="${piotr}" ${date}><w:r><w:t>Piotr id 5</w:t></w:r></w:ins></w:p>` +
          plain('Akapit końcowy.'),
      ),
      'word/header1.xml': header(`<w:p><w:ins w:id="5" w:author="${anna}" ${date}><w:r><w:t>Nagłówek id 5</w:t></w:r></w:ins></w:p>`),
    },
  },
  {
    name: 'fx6-assistant-identity-parts',
    description: 'The assistant identity (Asystent) in people.xml (a userId equal to it), docProps/app.xml and customXml, with the same words in the body text.',
    parts: {
      'word/document.xml': document(plain('Akapit wstępny umowy.') + plain('Asystent Zarządu podpisał umowę, a model gpt-4 jej nie widział.')),
      'word/people.xml': `${HEAD}<w15:people ${NS}><w15:person w15:author="${anna}"><w15:presenceInfo w15:providerId="None" w15:userId="${anna}"/></w15:person><w15:person w15:author="Inna"><w15:presenceInfo w15:providerId="None" w15:userId="Asystent"/></w15:person></w15:people>`,
      'docProps/app.xml': `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Test</Application><Manager>Asystent</Manager></Properties>`,
      'customXml/item1.xml': `${HEAD}<doc><author>Asystent</author></doc>`,
    },
  },
  {
    name: 'fx6-header-footer-changes',
    description: 'Foreign revisions in a header and a footer, one nested in an assistant insertion.',
    parts: {
      'word/document.xml': document(plain('Akapit wstępny umowy.') + plain('Akapit końcowy.')),
      'word/header1.xml': header(`<w:p><w:ins w:id="12" w:author="${anna}" ${date}><w:r><w:t>Nagłówek Anny</w:t></w:r></w:ins></w:p><w:p><w:ins w:id="13" w:author="${own}" ${date}><w:r><w:t>Osłona </w:t></w:r><w:del w:id="14" w:author="${piotr}" ${date}><w:r><w:delText>Piotra</w:delText></w:r></w:del></w:ins></w:p>`),
      'word/footer1.xml': `${HEAD}<w:ftr ${NS}><w:p><w:del w:id="15" w:author="${anna}" ${date}><w:r><w:delText>Stopka Anny</w:delText></w:r></w:del></w:p></w:ftr>`,
    },
  },
  {
    name: 'fx6-table-structure',
    description: 'Structural revisions of a table: authorless table, row and cell property changes, a foreign cell insertion and a foreign grid change.',
    parts: {
      'word/document.xml': document(
        plain('Akapit wstępny umowy.') +
          `<w:tbl><w:tblPr><w:tblPrChange w:id="80"><w:tblPr/></w:tblPrChange></w:tblPr>` +
          `<w:tblGrid><w:gridCol w:w="4000"/><w:tblGridChange w:id="81" w:author="${anna}" ${date}><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid></w:tblGridChange></w:tblGrid>` +
          `<w:tr><w:trPr><w:trPrChange w:id="82"><w:trPr/></w:trPrChange></w:trPr><w:tc><w:tcPr><w:tcPrChange w:id="83" w:author="${anna}" ${date}><w:tcPr/></w:tcPrChange><w:cellIns w:id="84" w:author="${anna}" ${date}/></w:tcPr>` +
          `<w:p><w:r><w:t>Komórka tabeli</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
          plain('Akapit końcowy.'),
      ),
    },
  },
  {
    name: 'fx6-foreign-comments',
    description: 'Foreign comments: one with an author and a range, one with initials only (no author), one inside an assistant insertion.',
    parts: {
      'word/document.xml': document(
        plain('Akapit wstępny umowy.') +
          `<w:p><w:commentRangeStart w:id="7"/><w:r><w:t>Zakres Anny</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:p>` +
          `<w:p><w:commentRangeStart w:id="8"/><w:r><w:t>Zakres bez autora</w:t></w:r><w:commentRangeEnd w:id="8"/><w:r><w:commentReference w:id="8"/></w:r></w:p>` +
          `<w:p><w:ins w:id="90" w:author="${own}" ${date}><w:commentRangeStart w:id="9"/><w:r><w:t>Zakres w osłonie</w:t></w:r><w:commentRangeEnd w:id="9"/><w:r><w:commentReference w:id="9"/></w:r></w:ins></w:p>` +
          plain('Akapit końcowy.'),
      ),
      'word/comments.xml': `${HEAD}<w:comments ${NS}>` +
        `<w:comment w:id="7" w:author="${anna}" w:initials="AN" ${date}><w:p><w:r><w:t>Uwaga Anny</w:t></w:r></w:p></w:comment>` +
        `<w:comment w:id="8" w:initials="XX" ${date}><w:p><w:r><w:t>Uwaga bez autora</w:t></w:r></w:p></w:comment>` +
        `<w:comment w:id="9" w:author="${piotr}" w:initials="PZ" ${date}><w:p><w:r><w:t>Uwaga Piotra</w:t></w:r></w:p></w:comment></w:comments>`,
    },
  },
  {
    name: 'fx6-content-controls',
    description: 'A content control with an unpaired w:customXmlInsRangeStart and a foreign insertion inside a content control.',
    parts: {
      'word/document.xml': document(
        plain('Akapit wstępny umowy.') +
          `<w:p><w:customXmlInsRangeStart w:id="5"/><w:r><w:t>Treść z niesparowanym początkiem</w:t></w:r></w:p>` +
          `<w:p><w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent><w:ins w:id="95" w:author="${anna}" ${date}><w:r><w:t>Kontrolka Anny</w:t></w:r></w:ins></w:sdtContent></w:sdt></w:p>` +
          plain('Akapit końcowy.'),
      ),
    },
  },
  {
    name: 'fx6-format-change-beside-edit',
    description: 'A foreign format change and a foreign deletion beside plain text that the assistant edits: the edit must leave both foreign elements as they are.',
    parts: {
      'word/document.xml': document(
        `<w:p><w:r><w:t xml:space="preserve">Zapłata nastąpi w terminie 14 dni. </w:t></w:r><w:r><w:rPr><w:b/><w:rPrChange w:id="30" w:author="${anna}" ${date}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t xml:space="preserve">Pogrubienie Anny. </w:t></w:r><w:del w:id="31" w:author="${anna}" ${date}><w:r><w:delText>Usunięte przez Annę.</w:delText></w:r></w:del></w:p>` +
          plain('Akapit końcowy z kwotą 1000 PLN.'),
      ),
    },
  },
  {
    name: 'fx6-mixed-own-and-foreign',
    description: 'Own (assistant, lawyer) and foreign insertions and deletions interleaved in one paragraph, with a bookmark, a field and a hyperlink.',
    parts: {
      'word/document.xml': document(
        plain('Akapit wstępny umowy.') +
          `<w:p><w:bookmarkStart w:id="8" w:name="zakladka"/><w:r><w:t xml:space="preserve">Zakładka </w:t></w:r><w:bookmarkEnd w:id="8"/>` +
          `<w:ins w:id="20" w:author="r.pr. Jan Kowalski" ${date}><w:r><w:t xml:space="preserve">Własne </w:t></w:r></w:ins>` +
          `<w:ins w:id="21" w:author="${anna}" ${date}><w:r><w:t xml:space="preserve">Cudze </w:t></w:r></w:ins>` +
          `<w:del w:id="22" w:author="${own}" ${date}><w:r><w:delText>Skreślone</w:delText></w:r></w:del>` +
          `<w:fldSimple w:instr=" DATE "><w:r><w:t>Data</w:t></w:r></w:fldSimple><w:hyperlink w:anchor="zakladka"><w:r><w:t>Łącze</w:t></w:r></w:hyperlink></w:p>` +
          plain('Zwykły akapit umowy z kwotą 1000 PLN i terminem 14 dni.'),
      ),
    },
  },
];

/** The bytes of a case; the same input gives the same bytes (fixed entry dates, fixed compression). */
export async function buildFx6(fx6: Fx6Case): Promise<Buffer> {
  const zip = new JSZip();
  const fixed = new Date(Date.UTC(2026, 0, 1, 0, 0, 0));
  for (const [name, content] of Object.entries(fx6.parts)) zip.file(name, content, { date: fixed, createFolders: false });
  await withPackageSkeleton(zip);
  for (const entry of Object.values(zip.files)) entry.date = fixed;
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 6 } });
}

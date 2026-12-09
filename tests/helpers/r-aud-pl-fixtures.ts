import JSZip from 'jszip';

const W_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

function buildMinimalPackage(opts: {
  bodyXml: string;
  stylesXml?: string;
  numberingXml?: string;
  relsExtra?: string;
}): Promise<Uint8Array> {
  const zip = new JSZip();

  const overrides: string[] = [
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
  ];
  const rels: string[] = [];

  if (opts.stylesXml) {
    overrides.push(
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    );
    rels.push(
      '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    );
    zip.file('word/styles.xml', opts.stylesXml);
  }

  if (opts.numberingXml) {
    overrides.push(
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
    );
    rels.push(
      '<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
    );
    zip.file('word/numbering.xml', opts.numberingXml);
  }

  if (opts.relsExtra) {
    rels.push(opts.relsExtra);
  }

  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      overrides.join('') +
      '</Types>'
  );

  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>'
  );

  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      rels.join('') +
      '</Relationships>'
  );

  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W_NS}><w:body>${opts.bodyXml}<w:sectPr/></w:body></w:document>`
  );

  return zip.generateAsync({ type: 'uint8array' });
}

/**
 * TC-08 synthetic `.docx` fixture (wywiad-wordcraft.md:129, 232, 372):
 * Paragraphs `§ 1`, `§ 2`, `§ 3` have NO direct `<w:numPr>` in `word/document.xml`.
 * Instead they reference `<w:pStyle w:val="ParagrafUmowy"/>`, which inherits
 * `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>` through `<w:basedOn w:val="BazowyParagraf"/>`
 * in `word/styles.xml`.
 *
 * Also includes:
 * - a paragraph cancelling inherited numbering with `<w:numPr><w:numId w:val="0"/></w:numPr>`,
 * - a valid cross-reference to `§ 2` (must be recognized as auto-numbered, NOT a false error),
 * - a broken cross-reference to `§ 9` (must be flagged as an error).
 */
export function buildStyleNumberedContractDocx(): Promise<Uint8Array> {
  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles ${W_NS}>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal">` +
    `<w:name w:val="Normal"/>` +
    `</w:style>` +
    `<w:style w:type="paragraph" w:styleId="BazowyParagraf">` +
    `<w:name w:val="Bazowy Paragraf"/>` +
    `<w:basedOn w:val="Normal"/>` +
    `<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>` +
    `</w:style>` +
    `<w:style w:type="paragraph" w:styleId="ParagrafUmowy">` +
    `<w:name w:val="Paragraf Umowy"/>` +
    `<w:basedOn w:val="BazowyParagraf"/>` +
    `</w:style>` +
    `</w:styles>`;

  const numberingXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:numbering ${W_NS}>` +
    `<w:abstractNum w:abstractNumId="0">` +
    `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="§ %1."/></w:lvl>` +
    `<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/></w:lvl>` +
    `</w:abstractNum>` +
    `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>` +
    `</w:numbering>`;

  const bodyXml =
    `<w:p><w:r><w:t>UMOWA SYNTETYCZNA TC-08</w:t></w:r></w:p>` +
    `<w:p><w:pPr><w:pStyle w:val="ParagrafUmowy"/></w:pPr><w:r><w:t>Przedmiot umowy</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>Wykonawca wykona dzieło zgodnie ze specyfikacją.</w:t></w:r></w:p>` +
    `<w:p><w:pPr><w:pStyle w:val="ParagrafUmowy"/></w:pPr><w:r><w:t>Wynagrodzenie</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>Wynagrodzenie płatne jest przelewem w terminie 14 dni.</w:t></w:r></w:p>` +
    `<w:p><w:pPr><w:pStyle w:val="ParagrafUmowy"/></w:pPr><w:r><w:t>Postanowienia końcowe</w:t></w:r></w:p>` +
    `<w:p><w:pPr><w:pStyle w:val="ParagrafUmowy"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>Rozliczenie następuje zgodnie z § 2 oraz z zastrzeżeniem § 9.</w:t></w:r></w:p>`;

  return buildMinimalPackage({ bodyXml, stylesXml, numberingXml });
}

/**
 * Synthetic Polish contract `.docx` containing all R-AUD-PL pre-send check scenarios
 * alongside realistic false-positive guards (postal code, NIP, ISO date, Roman numeral XX w.,
 * valid art. 484 § 1 k.c. supplementary damages, active external & bookmark hyperlinks).
 */
export function buildPreSendAuditDocx(): Promise<Uint8Array> {
  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles ${W_NS}>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
    `</w:styles>`;

  const relsExtra =
    '<Relationship Id="rIdValidLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://isap.sejm.gov.pl/" TargetMode="External"/>' +
    '<Relationship Id="rIdEmptyLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="" TargetMode="External"/>' +
    '<Relationship Id="rIdLocalLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="file:///C:/Users/prawnik/umowa.pdf" TargetMode="External"/>';

  const bodyXml =
    // p_001: Title + bookmark target for valid internal link
    `<w:p><w:bookmarkStart w:id="0" w:name="PunktZalaczniki"/><w:r><w:t>UMOWA SYNTETYCZNA PRZED WYSŁANIEM</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>` +
    // p_002: Preamble with defined roles + placeholders ([data], [imię i nazwisko], ___, XX) + false-positive guards (00-001, NIP, 2026-12-09)
    `<w:p><w:r><w:t>Zawarta w dniu [data] w Warszawie (00-001, NIP 525-234-56-78, ref. 2026-12-09) pomiędzy Alfa Sp. z o.o., reprezentowaną przez [imię i nazwisko], zwaną dalej „Zamawiającym”, a Beta Sp. z o.o., ul. ___, KRS XX, zwaną dalej „Wykonawcą”.</w:t></w:r></w:p>` +
    // p_003: More placeholders ([…], [...], ….)
    `<w:p><w:r><w:t>§ 1. Zakres prac obejmuje […] oraz [...] w miejscowości …. bez zbędnej zwłoki.</w:t></w:r></w:p>` +
    // p_004: Confusable role pair (Zleceniodawca used while Zamawiający was defined)
    `<w:p><w:r><w:t>§ 2. Zleceniodawca przekaże materiały w terminie 7-14 dni roboczych.</w:t></w:r></w:p>` +
    // p_005: Confusable pair odstąpienie / wypowiedzenie in same clause
    `<w:p><w:r><w:t>§ 3. Każda ze Stron może odstąpić od umowy z zachowaniem 30-dniowego okresu wypowiedzenia.</w:t></w:r></w:p>` +
    // p_006: Confusable pair kara umowna / odszkodowanie mixed without supplementary-damages phrasing
    `<w:p><w:r><w:t>§ 4. Wykonawca zapłaci karę umowną w wysokości 1000 zł. Odszkodowanie to płatne jest w terminie 7 dni od wezwania.</w:t></w:r></w:p>` +
    // p_007: Typography issues: straight quotes, space-hyphen-space, double space, and single-letter orphans
    `<w:p><w:r><w:t>§ 5. Niniejszy "Projekt" - wersja robocza  w dniu i w zakresie ustalonym z siedzibą w godz. 8:00-16:00.</w:t></w:r></w:p>` +
    // p_008: Broken & inactive hyperlinks
    `<w:p>` +
    `<w:r><w:t xml:space="preserve">§ 6. Dokumenty: </w:t></w:r>` +
    `<w:hyperlink r:id="rIdMissingLink"><w:r><w:t>Link bez relacji</w:t></w:r></w:hyperlink>` +
    `<w:r><w:t xml:space="preserve">, </w:t></w:r>` +
    `<w:hyperlink r:id="rIdLocalLink"><w:r><w:t>Plik lokalny</w:t></w:r></w:hyperlink>` +
    `<w:r><w:t xml:space="preserve">, </w:t></w:r>` +
    `<w:hyperlink r:id="rIdEmptyLink"><w:r><w:t>Pusty link</w:t></w:r></w:hyperlink>` +
    `<w:r><w:t xml:space="preserve">, </w:t></w:r>` +
    `<w:hyperlink w:anchor="BrakZakladki"><w:r><w:t>Brak zakładki</w:t></w:r></w:hyperlink>` +
    `<w:r><w:t xml:space="preserve">, </w:t></w:r>` +
    `<w:hyperlink><w:r><w:t>Gołe hiperłącze</w:t></w:r></w:hyperlink>` +
    `<w:r><w:t>.</w:t></w:r>` +
    `</w:p>` +
    // p_009: Valid active hyperlinks (external + internal bookmark) — must NOT be flagged
    `<w:p>` +
    `<w:r><w:t xml:space="preserve">§ 7. Aktywne źródła: </w:t></w:r>` +
    `<w:hyperlink r:id="rIdValidLink"><w:r><w:t>https://isap.sejm.gov.pl/</w:t></w:r></w:hyperlink>` +
    `<w:r><w:t xml:space="preserve"> oraz </w:t></w:r>` +
    `<w:hyperlink w:anchor="PunktZalaczniki"><w:r><w:t>tytuł umowy</w:t></w:r></w:hyperlink>` +
    `<w:r><w:t>.</w:t></w:r>` +
    `</w:p>` +
    // p_010: Plain-text URLs (not hyperlinks)
    `<w:p><w:r><w:t>§ 8. Wzór opublikowano pod adresem https://orzeczenia.ms.gov.pl/content/123 oraz www.sejm.gov.pl w ramach archiwum XX wieku (Rozdział XX, [w:] Komentarz, wezwanie do uzupełnienia braków).</w:t></w:r></w:p>`;

  return buildMinimalPackage({ bodyXml, stylesXml, relsExtra });
}

/**
 * Synthetic Polish lease `.docx` testing inverted `najemca/wynajmujący` role confusion
 * alongside a clean supplementary-damages clause (`odszkodowanie uzupełniające`, art. 484 § 1 k.c.).
 */
export function buildLeaseAndValidDamagesDocx(): Promise<Uint8Array> {
  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles ${W_NS}>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
    `</w:styles>`;

  const bodyXml =
    `<w:p><w:r><w:t>UMOWA NAJMU LOKALU</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>Zawarta pomiędzy Alfa Sp. z o.o., zwaną dalej „Wynajmującym”, a Beta Sp. z o.o., zwaną dalej „Najemcą”.</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>§ 1. Wynajmujący zapłaci Najemcy czynsz najmu w wysokości 5000 zł miesięcznie.</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>§ 2. Za zwłokę w wydaniu lokalu Najemca zapłaci karę umowną 200 zł za dzień. Wynajmujący może dochodzić odszkodowania uzupełniającego przewyższającego wysokość kary umownej na zasadach ogólnych.</w:t></w:r></w:p>`;

  return buildMinimalPackage({ bodyXml, stylesXml });
}

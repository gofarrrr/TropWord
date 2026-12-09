import JSZip from 'jszip';

const W_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/**
 * Builds a synthetic `.docx` matching TC-11 (`docs/review/wywiad-wordcraft.md:235`):
 * - custom font `KancelariaCustomSans` with `<w:altName w:val="Calibri"/>` in `word/fontTable.xml`
 * - all Polish diacritics (ąćęłńóśźż / ĄĆĘŁŃÓŚŹŻ) and `§`
 * - optionally a nested OOXML `IF`/`PAGE` field (`{ IF { PAGE } = 1 "Strona pierwsza" "Kolejna strona" }`)
 */
export async function buildTc11SyntheticDocx(options: { includeNestedIfPage?: boolean } = {}): Promise<Uint8Array> {
  const includeNestedIfPage = options.includeNestedIfPage ?? true;
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>' +
      '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
      '</Types>',
  );

  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
  );

  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rIdFonts" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>' +
      '<Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
      '</Relationships>',
  );

  zip.file(
    'word/fontTable.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:fonts ${W_NS}>` +
      `<w:font w:name="KancelariaCustomSans">` +
      `<w:altName w:val="Calibri"/>` +
      `<w:charset w:val="EE"/>` +
      `<w:family w:val="swiss"/>` +
      `<w:pitch w:val="variable"/>` +
      `</w:font>` +
      `<w:font w:name="Calibri">` +
      `<w:charset w:val="EE"/>` +
      `<w:family w:val="swiss"/>` +
      `<w:pitch w:val="variable"/>` +
      `</w:font>` +
      `</w:fonts>`,
  );

  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:styles ${W_NS}>` +
      `<w:docDefaults><w:rPrDefault><w:rPr>` +
      `<w:rFonts w:ascii="KancelariaCustomSans" w:hAnsi="KancelariaCustomSans" w:cs="KancelariaCustomSans"/>` +
      `<w:sz w:val="22"/><w:szCs w:val="22"/>` +
      `</w:rPr></w:rPrDefault></w:docDefaults>` +
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal">` +
      `<w:name w:val="Normal"/>` +
      `<w:rPr><w:rFonts w:ascii="KancelariaCustomSans" w:hAnsi="KancelariaCustomSans" w:cs="KancelariaCustomSans"/></w:rPr>` +
      `</w:style>` +
      `</w:styles>`,
  );

  const nestedIfPageFieldXml =
    '<w:p><w:r><w:t xml:space="preserve">Egzemplarz syntetyczny — </w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:r><w:t>1</w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> = 1 "Strona pierwsza" "Kolejna strona" </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:r><w:t>Strona pierwsza</w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
    '</w:p>';

  const footerInner = includeNestedIfPage
    ? nestedIfPageFieldXml
    : '<w:p><w:r><w:t>Egzemplarz syntetyczny — stopka próbna</w:t></w:r></w:p>';

  zip.file(
    'word/footer1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${W_NS}>${footerInner}</w:ftr>`,
  );

  const rPrCustom =
    '<w:rPr><w:rFonts w:ascii="KancelariaCustomSans" w:hAnsi="KancelariaCustomSans" w:cs="KancelariaCustomSans"/></w:rPr>';

  const bodyXml =
    `<w:p><w:r>${rPrCustom}<w:t>UMOWA SYNTETYCZNA TC-11</w:t></w:r></w:p>` +
    `<w:p><w:r>${rPrCustom}<w:t>§ 1. Zażółć gęślą jaźń — ZAŻÓŁĆ GĘŚLĄ JAŹŃ oraz ąćęłńóśźż ĄĆĘŁŃÓŚŹŻ.</w:t></w:r></w:p>` +
    `<w:p><w:r>${rPrCustom}<w:t>§ 2. Strony potwierdzają odbiór egzemplarza w kancelarii oraz zgodność brzmienia § 1 i § 2.</w:t></w:r></w:p>` +
    (includeNestedIfPage ? nestedIfPageFieldXml : '') +
    `<w:sectPr>` +
    `<w:footerReference w:type="default" r:id="rIdFooter1"/>` +
    `<w:pgSz w:w="11906" w:h="16838"/>` +
    `<w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>` +
    `</w:sectPr>`;

  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W_NS}><w:body>${bodyXml}</w:body></w:document>`,
  );

  return new Uint8Array(await zip.generateAsync({ type: 'nodebuffer' }));
}

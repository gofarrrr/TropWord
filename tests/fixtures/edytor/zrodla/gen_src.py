# Generator ZRODEL fikstur (dane wylacznie syntetyczne). Wynik to "surowy" .docx,
# ktory nastepnie jest otwierany i zapisywany przez LibreOffice (patrz build_fixtures.sh),
# tak aby testy dzialaly na XML-u napisanym przez prawdziwy edytor.
#   python3 gen_src.py umowa   out.docx   -> umowa bez zmian sledzonych
#   python3 gen_src.py recenzja out.docx  -> ta sama umowa + zmiany Jana Kowalskiego + watek komentarzy
#   python3 gen_src.py p3000   out.docx   -> 3000 akapitow, 300 cudzych zmian
import sys, zipfile
kind, out = sys.argv[1], sys.argv[2]
NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
      'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15"')
def esc(s): return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
def t(s): return '<w:t xml:space="preserve">%s</w:t>' % esc(s)
def r(s, rpr=''): return '<w:r>%s%s</w:r>' % ('<w:rPr>%s</w:rPr>' % rpr if rpr else '', t(s))
def p(inner, ppr=''): return '<w:p>%s%s</w:p>' % ('<w:pPr>%s</w:pPr>' % ppr if ppr else '', inner)
NUM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
JAN = 'w:author="Jan Kowalski" w:date="2026-11-20T10:00:00Z"'
rec = kind == 'recenzja'

def cell(txt, w=3000):
    return '<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/></w:tcPr>%s</w:tc>' % (w, p(r(txt)))
def row(*cells): return '<w:tr>%s</w:tr>' % ''.join(cell(c) for c in cells)
table = ('<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>'
         + ''.join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="000000"/>' % s for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
         + '</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
         + row('Etap', 'Termin', 'Wynagrodzenie')
         + row('Etap I – projekt', '30 dni od zawarcia umowy', '40% wynagrodzenia')
         + row('Etap II – wdrożenie', '90 dni od odbioru Etapu I', '60% wynagrodzenia')
         + '</w:tbl>')

def body_umowa():
    b = []
    b.append(p(r('UMOWA O ŚWIADCZENIE USŁUG', '<w:b/>'), '<w:jc w:val="center"/>'))
    # akapit A1: pogrubienie w srodku, przypis, tabulator
    a1 = (r('Strony ustalają, że ') + r('Wykonawca', '<w:b/>') + r(' zapłaci karę')
          + '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>'
          + '<w:r><w:tab/></w:r>')
    if rec:
        a1 += '<w:commentRangeStart w:id="0"/>' + r('w wysokości 10% wynagrodzenia') + '<w:commentRangeEnd w:id="0"/>' \
              + '<w:r><w:commentReference w:id="0"/></w:r><w:r><w:commentReference w:id="1"/></w:r>' + r('.')
    else:
        a1 += r('w wysokości 10% wynagrodzenia.')
    b.append(p(a1))
    b.append(p(r('Wykonawca zobowiązuje się do:')))
    b.append(p(r('wykonania dzieła w terminie 14 dni roboczych;'), NUM))
    b.append(p(r('przekazania dokumentacji ') + r('powykonawczej', '<w:i/>') + r(' Zamawiającemu;'), NUM))
    b.append(p(r('usunięcia wad w terminie 7 dni od zgłoszenia.'), NUM))
    b.append(table)
    b.append(p(r('§ 5. Zażółć gęślą jaźń — „Zamawiający” płaci kwotę 1 000 zł netto.')))
    kara = r('Kara umowna wynosi 5% za każdy dzień zwłoki, nie więcej niż ')
    if rec:
        kara += '<w:ins w:id="12" %s>%s</w:ins>' % (JAN, r('łącznie '))
    kara += r('20% wynagrodzenia', '<w:u w:val="single"/>') + r('.')
    b.append(p(kara))
    term = r('Termin płatności: ')
    if rec:
        term += ('<w:del w:id="10" %s><w:r><w:delText xml:space="preserve">14</w:delText></w:r></w:del>' % JAN
                 + '<w:ins w:id="11" %s>%s</w:ins>' % (JAN, r('30')))
    else:
        term += r('14')
    term += r(' dni od dnia doręczenia faktury.')
    b.append(p(term))
    b.append(p(r('Umowę sporządzono w dwóch jednobrzmiących egzemplarzach.')))
    return ''.join(b)

def body_p3000():
    b = []
    for i in range(1, 3001):
        if i == 1:
            b.append(p(r('Strony ustalają, że ') + r('Wykonawca', '<w:b/>') + r(' zapłaci karę')
                       + '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>'
                       + '<w:r><w:tab/></w:r>' + r('w wysokości 10% wynagrodzenia.')))
        elif i % 10 == 0:
            b.append(p(r('Ustęp %d. Termin wynosi ' % i)
                       + '<w:ins w:id="%d" %s>%s</w:ins>' % (1000 + i, JAN, r('łącznie '))
                       + r('%d dni od dnia doręczenia wezwania, z zastrzeżeniem postanowień ustępów poprzedzających.' % (i % 90 + 1))))
        else:
            b.append(p(r('Ustęp %d. Strona zobowiązana wykona świadczenie w sposób należyty, zgodnie z treścią zobowiązania i zasadami współżycia społecznego.' % i)))
    return ''.join(b)

body = body_p3000() if kind == 'p3000' else body_umowa()
sect = ('<w:sectPr><w:headerReference w:type="default" r:id="rId7"/><w:footerReference w:type="default" r:id="rId8"/>'
        '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>')
doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document %s><w:body>%s%s</w:body></w:document>' % (NS, body, sect)
header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr %s>%s</w:hdr>' % (NS, p(r('Umowa syntetyczna nr 7/2026 — egzemplarz próbny'), '<w:pStyle w:val="Header"/>'))
footer = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr %s>' % NS
          + p(r('Strona ') + '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
              '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
              + r(' — poufne'), '<w:pStyle w:val="Footer"/><w:jc w:val="center"/>')
          + '</w:ftr>')
footnotes = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes %s>' % NS
             + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
             + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
             + '<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>'
             + r(' Przypis syntetyczny: kara liczona od wynagrodzenia netto.') + '</w:p></w:footnote></w:footnotes>')
comments = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments %s>' % NS
            + '<w:comment w:id="0" w:author="Recenzent Testowy" w:date="2026-11-21T09:00:00Z" w:initials="RT"><w:p w14:paraId="1A000001"><w:r><w:annotationRef/></w:r>' + r('Czy 10% to właściwa wysokość kary?') + '</w:p></w:comment>'
            + '<w:comment w:id="1" w:author="Jan Kowalski" w:date="2026-11-21T11:00:00Z" w:initials="JK"><w:p w14:paraId="1A000002"><w:r><w:annotationRef/></w:r>' + r('Odpowiedź: tak, uzgodniono z Zamawiającym.') + '</w:p></w:comment>'
            + '</w:comments>')
commentsExt = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
               'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15">'
               '<w15:commentEx w15:paraId="1A000001" w15:done="0"/><w15:commentEx w15:paraId="1A000002" w15:paraIdParent="1A000001" w15:done="0"/></w15:commentsEx>')
numbering = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering %s><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>' % NS
             + '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>'
             + '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>'
             + '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>')
styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles %s><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif" w:cs="Liberation Serif"/><w:sz w:val="24"/><w:lang w:val="pl-PL"/></w:rPr></w:rPrDefault></w:docDefaults>' % NS
          + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
          + '<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/></w:style>'
          + '<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/></w:style>'
          + '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
          + '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>'
          + '</w:styles>')
ovr = ''.join('<Override PartName="/%s" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.%s+xml"/>' % x for x in [
    ('word/document.xml', 'document.main'), ('word/styles.xml', 'styles'), ('word/numbering.xml', 'numbering'),
    ('word/footnotes.xml', 'footnotes'), ('word/header1.xml', 'header'), ('word/footer1.xml', 'footer')]
    + ([('word/comments.xml', 'comments'), ('word/commentsExtended.xml', 'commentsExtended')] if rec else []))
ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + ovr + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>')
rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>')
RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
dr = [('rId1', RT + 'styles', 'styles.xml'), ('rId2', RT + 'numbering', 'numbering.xml'), ('rId3', RT + 'footnotes', 'footnotes.xml'),
      ('rId7', RT + 'header', 'header1.xml'), ('rId8', RT + 'footer', 'footer1.xml')]
if rec:
    dr += [('rId4', RT + 'comments', 'comments.xml'), ('rId5', 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'commentsExtended.xml')]
docrels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
           + ''.join('<Relationship Id="%s" Type="%s" Target="%s"/>' % x for x in dr) + '</Relationships>')
core = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<dc:title>Umowa syntetyczna</dc:title><dc:creator>Syntetyczny Autor</dc:creator><cp:lastModifiedBy>Syntetyczny Autor</cp:lastModifiedBy>'
        '<dcterms:created xsi:type="dcterms:W3CDTF">2026-11-20T09:00:00Z</dcterms:created></cp:coreProperties>')
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', ct); z.writestr('_rels/.rels', rels)
    z.writestr('word/_rels/document.xml.rels', docrels); z.writestr('word/document.xml', doc)
    z.writestr('word/styles.xml', styles); z.writestr('word/numbering.xml', numbering)
    z.writestr('word/footnotes.xml', footnotes); z.writestr('word/header1.xml', header); z.writestr('word/footer1.xml', footer)
    if rec:
        z.writestr('word/comments.xml', comments); z.writestr('word/commentsExtended.xml', commentsExt)
    z.writestr('docProps/core.xml', core)
print('ok', out)

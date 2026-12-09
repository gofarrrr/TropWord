# Generator ZRODLA fikstury FX-5 (elementy rzadkie w akapicie). Dane wylacznie syntetyczne.
# Surowy .docx jest nastepnie otwierany i zapisywany przez LibreOffice (build_fx5.sh) -> fx5-lo.docx.
#   python3 gen_fx5.py out.docx
import sys, zipfile, struct, zlib
out = sys.argv[1]
NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
      'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"')
def t(s): return '<w:t xml:space="preserve">%s</w:t>' % s
def r(s, rpr=''): return '<w:r>%s%s</w:r>' % ('<w:rPr>%s</w:rPr>' % rpr if rpr else '', t(s))
def p(inner, ppr=''): return '<w:p>%s%s</w:p>' % ('<w:pPr>%s</w:pPr>' % ppr if ppr else '', inner)

def png():
    def chunk(k, d): return struct.pack('>I', len(d)) + k + d + struct.pack('>I', zlib.crc32(k + d) & 0xffffffff)
    raw = (b'\x00' + b'\xff\x00\x00' * 4) * 4
    return b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', 4, 4, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(raw)) + chunk(b'IEND', b'')

drawing = ('<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="360000" cy="360000"/>'
           '<wp:docPr id="1" name="Rysunek 1" descr="Czerwony kwadrat (syntetyczny)"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
           '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="kwadrat.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId20"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
           '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="360000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
           '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')
BORD = '<w:tblBorders>' + ''.join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="000000"/>' % s for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'
inner = ('<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/>%s</w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>' % BORD
         + '<w:tr><w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>%s</w:tc><w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>%s</w:tc></w:tr></w:tbl>' % (p(r('Wewnętrzna A')), p(r('Wewnętrzna B'))))
outer = ('<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/>%s</w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>' % BORD
         + '<w:tr><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>%s</w:tc>' % p(r('Komórka zewnętrzna z tabelą zagnieżdżoną'))
         + '<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>%s%s</w:tc></w:tr></w:tbl>' % (inner, p('')))
sdt_inline = ('<w:sdt><w:sdtPr><w:alias w:val="Termin"/><w:tag w:val="termin"/><w:text/></w:sdtPr><w:sdtContent>%s</w:sdtContent></w:sdt>' % r('14 dni'))
body = ''.join([
    p(r('Łącznik nierozdzielający: pół') + '<w:r><w:noBreakHyphen/></w:r>' + r('roczny termin, symbol: ') + '<w:r><w:sym w:font="Symbol" w:char="F0B7"/></w:r>' + r(' koniec.')),
    p(r('Rysunek w akapicie: ') + drawing + r(' oraz tekst po rysunku.')),
    p(r('Hiperłącze: ') + '<w:hyperlink r:id="rId21" w:history="1"><w:r><w:rPr><w:u w:val="single"/></w:rPr>' + t('strona przykładowa') + '</w:r></w:hyperlink>'
      + '<w:bookmarkStart w:id="5" w:name="zakladka_syntetyczna"/>' + r(' tekst w zakładce') + '<w:bookmarkEnd w:id="5"/>' + r('.')),
    p(r('Kontrolka treści: ') + sdt_inline + r(' od dnia doręczenia.')),
    p('<m:oMath><m:r><m:t>x+y=z</m:t></m:r></m:oMath>' + r(' — wzór w akapicie.')),
    p(r('Przypis pierwszy') + '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>' + r(' i drugi') + '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r>' + r('.')),
    outer,
    p(r('Akapit końcowy z liczbą 10% do edycji.')),
])
sect = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'
doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document %s><w:body>%s%s</w:body></w:document>' % (NS, body, sect)
fn = lambda i, s: '<w:footnote w:id="%d"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>%s</w:p></w:footnote>' % (i, r(s))
footnotes = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes %s>' % NS
             + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
             + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
             + fn(1, ' Przypis syntetyczny numer jeden.') + fn(2, ' Przypis syntetyczny numer dwa.') + '</w:footnotes>')
styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles %s><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/><w:lang w:val="pl-PL"/></w:rPr></w:rPrDefault></w:docDefaults>' % NS
          + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
          + '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
          + '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style></w:styles>')
ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
      '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>')
rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
docrels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
           '<Relationship Id="rId1" Type="%sstyles" Target="styles.xml"/><Relationship Id="rId3" Type="%sfootnotes" Target="footnotes.xml"/>'
           '<Relationship Id="rId20" Type="%simage" Target="media/kwadrat.png"/>'
           '<Relationship Id="rId21" Type="%shyperlink" Target="https://example.invalid/przyklad" TargetMode="External"/></Relationships>' % (RT, RT, RT, RT))
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', ct); z.writestr('_rels/.rels', rels); z.writestr('word/_rels/document.xml.rels', docrels)
    z.writestr('word/document.xml', doc); z.writestr('word/styles.xml', styles); z.writestr('word/footnotes.xml', footnotes); z.writestr('word/media/kwadrat.png', png())
print('ok', out)

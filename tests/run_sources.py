"""Word's own citations (References > Insert Citation) and Citavi citations -> Zotero and -> EndNote.
The documents are generated here: Word's format is published (ECMA-376, Bibliography); the Citavi data follow
published descriptions of Citavi's placeholder format (made up references, not real Citavi output)."""
import os, re, sys, json, html, shutil, zipfile, base64, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import NS
from simulate import endnote_export

B = os.path.join(WORK, 'sources')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)


def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL] + list(a), capture_output=True, text=True,
                       encoding='utf-8', errors='replace')
    return r.returncode, hide_work(r.stdout + r.stderr)


CT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      '<Default Extension="xml" ContentType="application/xml"/>'
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>'
      '</Types>')
RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>')
DOC_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>'
            '</Relationships>')
ITEM_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/>'
             '</Relationships>')
ITEM_PROPS = ('<?xml version="1.0" encoding="UTF-8" standalone="no"?>'
              '<ds:datastoreItem ds:itemID="{11111111-2222-3333-4444-555555555555}" '
              'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs>'
              '<ds:schemaRef ds:uri="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"/>'
              '</ds:schemaRefs></ds:datastoreItem>')


def write_docx(path, body, sources=None):
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document %s><w:body>%s<w:sectPr/></w:body>'
           '</w:document>') % (NS, body)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CT)
        z.writestr('_rels/.rels', RELS)
        z.writestr('word/document.xml', doc)
        if sources is not None:
            z.writestr('word/_rels/document.xml.rels', DOC_RELS)
            z.writestr('customXml/item1.xml', sources)
            z.writestr('customXml/_rels/item1.xml.rels', ITEM_RELS)
            z.writestr('customXml/itemProps1.xml', ITEM_PROPS)


def field(instr, shown, split=0):
    """A field; split > 0 cuts the field code into that many instrText runs, as Word does with long codes."""
    instr = html.escape(instr, quote=False)
    pieces = [instr] if not split else [instr[i:i + len(instr) // split + 1] for i in range(0, len(instr), len(instr) // split + 1)]
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
            ''.join('<w:r><w:instrText xml:space="preserve">%s</w:instrText></w:r>' % p for p in pieces) +
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t xml:space="preserve">%s</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>') % html.escape(shown, quote=False)


def para(*runs, style=None):
    ppr = '<w:pPr><w:pStyle w:val="%s"/></w:pPr>' % style if style else ''
    return '<w:p>%s%s</w:p>' % (ppr, ''.join(runs))


def text(t):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % html.escape(t, quote=False)


def sdt(pr, content):
    return '<w:sdt><w:sdtPr>%s</w:sdtPr><w:sdtContent>%s</w:sdtContent></w:sdt>' % (pr, content)


def zotero_items(path):
    x = zipfile.ZipFile(path).read('word/document.xml').decode('utf-8')
    instr = ''.join(html.unescape(m) for m in re.findall(r'<w:instrText[^>]*>(.*?)</w:instrText>', x, re.S))
    out = []
    dec = json.JSONDecoder()
    for m in re.finditer(r'ADDIN ZOTERO_ITEM CSL_CITATION ', instr):
        obj = dec.raw_decode(instr[m.end():])[0]
        for ci in obj['citationItems']:
            d = dict(ci['itemData'])
            d.pop('id', None)
            extra = {k: ci[k] for k in ('locator', 'label', 'prefix', 'suffix', 'suppress-author') if k in ci}
            out.append((d, extra))
    return x, out


def show_zotero(path):
    x, items = zotero_items(path)
    for d, extra in items:
        print('  ', json.dumps(d, ensure_ascii=False, sort_keys=True), json.dumps(extra, sort_keys=True))
    vis = re.sub(r'<w:instrText\b.*?</w:instrText>', '', x, flags=re.S)
    print('   text:', ' | '.join(t for t in re.findall(r'<w:t\b[^>]*>([^<]*)</w:t>', vis)))
    print('   content controls left:', x.count('<w:sdt>'), '| Word fields left:',
          len(re.findall(r'<w:instrText[^>]*>\s*(?:CITATION|BIBLIOGRAPHY)\b', x)),
          '| Citavi fields left:', x.count('CitaviPlaceholder') + x.count('CITAVI BIBLIOGRAPHY'))


# ------------------------------------------------------------------------------------------------ Word's own
def person(last, first='', middle=''):
    return ('<b:Person><b:Last>%s</b:Last>%s%s</b:Person>'
            % (last, '<b:First>%s</b:First>' % first if first else '', '<b:Middle>%s</b:Middle>' % middle if middle else ''))


def role(name, *people, corporate=None):
    inner = '<b:Corporate>%s</b:Corporate>' % corporate if corporate else '<b:NameList>%s</b:NameList>' % ''.join(people)
    return '<b:%s>%s</b:%s>' % (name, inner, name)


def source(tag, typ, authors='', **f):
    return ('<b:Source><b:Tag>%s</b:Tag><b:SourceType>%s</b:SourceType>%s%s</b:Source>'
            % (tag, typ, '<b:Author>%s</b:Author>' % authors if authors else '',
               ''.join('<b:%s>%s</b:%s>' % (k, html.escape(v), k) for k, v in f.items())))


SOURCES = ('<?xml version="1.0" standalone="yes"?><b:Sources SelectedStyle="\\APASixthEditionOfficeOnline.xsl" '
           'StyleName="APA" Version="6" xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" '
           'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography">' + ''.join([
    source('Smi20', 'Book', role('Author', person('Smith', 'John', 'A.')), Title='Coloured Pencils', Year='2020',
           City='Exampletown', StateProvince='EX', Publisher='Example Press', Edition='2',
           StandardNumber='978-0-00-000000-0'),
    source('Lee19', 'JournalArticle', role('Author', person('Lee', 'Kim'), person('van den Burg', 'Anna')),
           Title='Buttons in boxes', JournalName='Paper and Ink', Year='2019', Month='May', Day='3', Volume='12',
           Issue='3', Pages='45-67', DOI='10.5555/test.2019.1', Comments='checked in the library'),
    source('Kim18', 'BookSection', role('Author', person('Kim', 'Young')) + role('Editor', person('Novik', 'Ivan')),
           Title='Pencil boxes', BookTitle='Handbook of Pencils', Pages='1-20', Year='2018', City='Sampleton',
           Publisher='Example Press', Department='Example Department'),
    source('Oko20', 'Report', role('Author', person('Okonkwo', 'Ann')), Title='Pencil boxes in two sizes',
           ThesisType='PhD thesis', Institution='Example University', City='Exampletown', Year='2020'),
    source('ONS26', 'DocumentFromInternetSite', role('Author', corporate='ONSI'), Title='Online Sticker Index',
           InternetSiteTitle='Example Stationers, Exampletown', Year='2026', YearAccessed='2026', MonthAccessed='December',
           DayAccessed='1', URL='https://example.org/index'),
    source('Bro90', 'Case', '', Title='Brown v. Example Board', Court='Example Court', Reporter='Ex.R.',
           Volume='12', Pages='345', Year='1990', CaseNumber='1'),
    source('Unc00', 'Book', role('Author', person('Nobody', 'Not')), Title='An uncited book', Year='2000'),
]) + '</b:Sources>')

CIT = '<w:id w:val="%d"/><w:citation/>'
word_body = ''.join([
    para(text('Pencils travel far '), sdt(CIT % 1, field(' CITATION Smi20 \\l 1033 ', '(Smith, 2020)')), text('.')),
    para(text('Buttons too '), sdt(CIT % 2, field(' CITATION Lee19 \\p 45 \\l 1033  \\m Kim18', '(Lee & van den Burg, 2019, p. 45; Kim, 2018)')), text('.')),
    para(text('A thesis '), sdt(CIT % 3, field(' CITATION \\l 1033 Oko20 \\f "see" \\s "for details" ', '(see Okonkwo, 2020, for details)')), text('.')),
    para(text('Online '), sdt(CIT % 4, field(' CITATION ONS26 \\n  \\l 1033 ', '(2026)')), text(' and a case '),
         sdt(CIT % 5, field(' CITATION Bro90 \\v3 \\l 1033 ', '(Brown v. Example Board, 1990, vol. 3)')), text('.')),
    sdt('<w:id w:val="20"/><w:docPartObj><w:docPartGallery w:val="Bibliographies"/><w:docPartUnique/></w:docPartObj>',
        para(text('References'), style='Heading1') +
        sdt('<w:id w:val="21"/><w:bibliography/>',
            '<w:p><w:pPr><w:pStyle w:val="Bibliography"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve"> BIBLIOGRAPHY </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Smith, J. A. (2020). Coloured Pencils.</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Bibliography"/></w:pPr><w:r><w:t>Lee, K. (2019). Buttons in boxes.</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')),
    para(text('After the bibliography.')),
])
W = B + '/word.docx'
write_docx(W, word_body, SOURCES)

print('=' * 20, "Word's own citations: inspect")
code, out = run('inspect', W)
print('exit', code)
print(out)
print('=' * 20, "Word's own citations -> Zotero")
code, out = run('to-zotero', W)
print('exit', code)
print('\n'.join(l for l in out.splitlines() if 'Note' in l or 'Written' in l or 'Stopped' in l or 'Document' in l or 'citations (' in l))
show_zotero(B + '/word_Zotero.docx')
imp = json.load(open(B + '/word_Zotero_import.json', encoding='utf-8'))
print('   import file types:', [d['type'] for d in imp])
print("=" * 20, "Word's own citations -> EndNote")
code, out = run('to-endnote', W)
print('exit', code, '|', next((l for l in out.splitlines() if '3. Run again' in l), out))
xml = open(B + '/word_EndNote_import.xml', encoding='utf-8').read()
print('   import record types:', re.findall(r'<ref-type name="([^"]+)"', xml))
endnote_export(B + '/word_EndNote_import.xml', B + '/word_lib.xml')
code, out = run('to-endnote', W, B + '/word_lib.xml')
print('exit', code)
x = zipfile.ZipFile(B + '/word_EndNote.docx').read('word/document.xml').decode('utf-8')
vis = re.sub(r'<w:instrText\b.*?</w:instrText>', '', x, flags=re.S)
print('   text:', ' | '.join(re.findall(r'<w:t\b[^>]*>([^<]*)</w:t>', vis)))
print('   content controls left:', x.count('<w:sdt>'))

print("=" * 20, "Word's own citations -> Mendeley Cite")
code, out = run('to-mendeley', W)
print('exit', code)
print('\n'.join(l for l in out.splitlines() if 'Note' in l or 'Stopped' in l))


def show_mendeley(path):
    x = zipfile.ZipFile(path).read('word/document.xml').decode('utf-8')
    for tag in re.findall(r'<w:tag w:val="MENDELEY_CITATION_v3_([^"]+)"', x):
        obj = json.loads(base64.b64decode(tag + '=' * (-len(tag) % 4)).decode('utf-8'))
        print('   ', obj['manualOverride']['citeprocText'], [
            (ci['itemData'].get('title'), {k: ci[k] for k in ('locator', 'label', 'prefix', 'suffix', 'suppress-author')
                                           if k in ci}) for ci in obj['citationItems']])
    vis = re.sub(r'<w:tag\b[^>]*>', '', x)
    print('   text:', ' | '.join(t for t in re.findall(r'<w:t\b[^>]*>([^<]*)</w:t>', vis)))
    print('   Mendeley bibliographies:', x.count('w:val="MENDELEY_BIBLIOGRAPHY"'), '| Word fields left:',
          len(re.findall(r'<w:instrText[^>]*>\s*(?:CITATION|BIBLIOGRAPHY)\b', x)), '| Word content controls left:',
          x.count('<w:citation/>') + x.count('<w:bibliography/>') + x.count('w:val="Bibliographies"'))


show_mendeley(B + '/word_Mendeley.docx')

# Word: volume and page together, "Suppress Title" and "Suppress Year", the source's language (Word's
# Language list: LCID), a simple field (written by some tools instead of Word's own field), a source list in UTF-16,
# a month given as a number and a person with only a first name
SOURCES2 = ('<?xml version="1.0" encoding="UTF-16" standalone="yes"?><b:Sources SelectedStyle="\\APA.XSL" '
            'StyleName="APA" Version="6" xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" '
            'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography">' + ''.join([
    source('Vol21', 'Book', role('Author', corporate='Probe Society'), Title='Handbook of Probes', Year='2021',
           Volume='3', NumberVolumes='4', Publisher='Probe Press', LCID='1033'),
    source('Wan20', 'JournalArticle', role('Author', person('王', '小明'), person('李', '华')), Title='画笔与彩色贴纸',
           JournalName='示例研究', Year='2020', Volume='12', Issue='3', Pages='45-67', LCID='2052'),
    source('Penc19', 'Report', '', Title='Pencil report without author', Year='2019', Publisher='Probe Agency',
           LCID='9999'),
    source('Def18', 'Book', role('Author', person('Dale', 'Ruth')), Title='Default language', Year='2018', LCID='0'),
    source('Mon17', 'JournalArticle', role('Author', person('Mott', 'Ivo')), Title='A month as a number',
           JournalName='Probe Letters', Year='2017', Month='3', Day='5'),
    source('Pia16', 'Misc', role('Author', person('', 'Pia')), Title='One name only', Year='2016'),
]) + '</b:Sources>')
word2_body = ''.join([
    para(text('Volume and page '), sdt(CIT % 31, field(' CITATION Vol21 \\v 3 \\p 120-125 \\l 1033 ', '(Probe Society, 2021, Vol. 3, pp. 120-125)'))),
    para(text('No year '), sdt(CIT % 32, field(' CITATION Wan20 \\y \\l 2052 ', '(王 & 李)'))),
    para(text('No title '), sdt(CIT % 33, field(' CITATION Penc19 \\t \\l 1033 ', '(2019)'))),
    para(text('A simple field '), '<w:fldSimple w:instr=" CITATION Def18 \\p 7 \\l 1033 "><w:r><w:t>(Dale, 2018, p. 7)</w:t></w:r></w:fldSimple>'),
    para(text('Two sources '), sdt(CIT % 35, field(' CITATION Mon17 \\l 1033 \\m Pia16 \\n ', '(Mott, 2017; 2016)'))),
])
W2 = B + '/word2.docx'
write_docx(W2, word2_body, SOURCES2.encode('utf-16'))
print('=' * 20, "Word's own citations, harder cases: inspect")
code, out = run('inspect', W2)
print('exit', code)
print(out)
print('=' * 20, "... -> Zotero")
code, out = run('to-zotero', W2)
print('exit', code)
print('\n'.join(l for l in out.splitlines() if 'Note: citation' in l or 'Written' in l or 'Stopped' in l))
show_zotero(B + '/word2_Zotero.docx')
imp = json.load(open(B + '/word2_Zotero_import.json', encoding='utf-8'))
print('   import file languages:', [(d['title'], d.get('language')) for d in imp])
print('   import file notes:', [d.get('note') for d in imp if d.get('note')])
print('=' * 20, "... -> Mendeley Cite")
code, out = run('to-mendeley', W2)
print('exit', code)
print('\n'.join(l for l in out.splitlines() if 'Note: citation' in l or 'Stopped' in l))
print('=' * 20, "... -> EndNote")
code, out = run('to-endnote', W2)
print('exit', code, '|', '; '.join(l for l in out.splitlines() if 'no author' in l or 'Stopped' in l) or 'no notes')
xml = open(B + '/word2_EndNote_import.xml', encoding='utf-8').read()
print('   import languages:', re.findall(r'<language><style[^>]*>([^<]*)</style></language>', xml))
endnote_export(B + '/word2_EndNote_import.xml', B + '/word2_lib.xml', first=700)
code, out = run('to-endnote', W2, B + '/word2_lib.xml')
print('exit', code)
print('\n'.join(l for l in out.splitlines() if 'no author' in l or 'Note: citation' in l or 'match' in l))
x = zipfile.ZipFile(B + '/word2_EndNote.docx').read('word/document.xml').decode('utf-8')
print('   temporary citations:', re.findall(r'\{[^{}<]*#\d+[^{}<]*\}', html.unescape(x)))

# A document problem inside a citation stops the first EndNote run before it writes the import file
bad = para(text('Tracked '), sdt(CIT % 41, field(' CITATION Def18 \\l 1033 ', '(Dale, 2018)').replace(
    '<w:r><w:t xml:space="preserve">(Dale, 2018)</w:t></w:r>',
    '<w:ins w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>(Dale, 2018)</w:t></w:r></w:ins>')))
W3 = B + '/word3.docx'
write_docx(W3, bad, SOURCES2.encode('utf-16'))
code, out = run('to-endnote', W3)
print('=' * 20, 'tracked change in a citation, first EndNote run: exit', code)
print(out.split('\n', 3)[-1].strip())
print('   import file written:', os.path.exists(B + '/word3_EndNote_import.xml'))

# Word's own citations side by side, as Convert to Word's own citations writes a citation of many references (Word
# reads 10 switches in a field): joined into one citation on the way back, unless --no-join. Only spaces (and Word's
# proofing marks) may stand between them; text between them keeps them apart.
SPACE = text(' ')
side_body = ''.join([
    para(text('Two '), sdt(CIT % 51, field(' CITATION Smi20 \\l 1033 ', '(Smith, 2020)')), SPACE,
         sdt(CIT % 52, field(' CITATION Lee19 \\p 45 \\l 1033 ', '(Lee & van den Burg, 2019, p. 45)')), text('.')),
    para(text('Three '), sdt(CIT % 53, field(' CITATION Kim18 \\f "see" \\l 1033 ', '(see Kim, 2018)')),
         '<w:proofErr w:type="spellStart"/>', SPACE, '<w:proofErr w:type="spellEnd"/>',
         sdt(CIT % 54, field(' CITATION Oko20 \\l 1033 ', '(Okonkwo, 2020)')),
         sdt(CIT % 55, field(' CITATION ONS26 \\n \\l 1033 ', '(2026)')), text('.')),
    para(text('Text between '), sdt(CIT % 56, field(' CITATION Bro90 \\l 1033 ', '(Brown v. Example Board, 1990)')),
         text(' and '), sdt(CIT % 57, field(' CITATION Smi20 \\l 1033 ', '(Smith, 2020)')), text('.')),
    para(text('Already two '), sdt(CIT % 58, field(' CITATION Smi20 \\l 1033 \\m Lee19', '(Smith, 2020; Lee & van den Burg, 2019)')),
         SPACE, sdt(CIT % 59, field(' CITATION Kim18 \\s "ch. 2" \\l 1033 ', '(Kim, 2018, ch. 2)')), text('.')),
])
WS = B + '/word_side.docx'
write_docx(WS, side_body, SOURCES)


def zotero_citations(path):
    x = zipfile.ZipFile(path).read('word/document.xml').decode('utf-8')
    instr = ''.join(html.unescape(m) for m in re.findall(r'<w:instrText[^>]*>(.*?)</w:instrText>', x, re.S))
    dec = json.JSONDecoder()
    out = []
    for m in re.finditer(r'ADDIN ZOTERO_ITEM CSL_CITATION ', instr):
        obj = dec.raw_decode(instr[m.end():])[0]
        out.append(' + '.join(ci['itemData']['title'] + ''.join(' [%s %s]' % (k, ci[k]) for k in (
            'locator', 'prefix', 'suffix', 'suppress-author') if k in ci) for ci in obj['citationItems']))
    vis = re.sub(r'<w:instrText\b.*?</w:instrText>', '', x, flags=re.S)
    return out, ' | '.join(re.findall(r'<w:t\b[^>]*>([^<]*)</w:t>', vis))


print('=' * 20, "Word's own citations side by side: inspect (not joined)")
code, out = run('inspect', WS)
print('exit', code, '|', next((l.strip() for l in out.splitlines() if 'citations (' in l), out))
print('=' * 20, '... -> Zotero')
code, out = run('to-zotero', WS)
print('exit', code)
print('\n'.join(l for l in out.splitlines() if 'side by side' in l or 'citations (' in l))
cits, shown = zotero_citations(B + '/word_side_Zotero.docx')
for c in cits:
    print('   citation:', c)
print('   text:', shown)
code, out = run('to-zotero', WS, '--no-join', '--out', B + '/word_side_apart.docx')
print('=' * 20, '... -> Zotero with --no-join: exit', code, '| side-by-side note:', 'side by side' in out)
cits, shown = zotero_citations(B + '/word_side_apart.docx')
print('   citations:', len(cits), '| references in each:', [c.count(' + ') + 1 for c in cits])
print('=' * 20, '... -> EndNote')
code, out = run('to-endnote', WS)
print('exit', code, '|', next((l.strip() for l in out.splitlines() if 'side by side' in l), 'NO NOTE')[:60])
endnote_export(B + '/word_side_EndNote_import.xml', B + '/word_side_lib.xml', first=800)
code, out = run('to-endnote', WS, B + '/word_side_lib.xml')
print('exit', code)
x = zipfile.ZipFile(B + '/word_side_EndNote.docx').read('word/document.xml').decode('utf-8')
print('   temporary citations:', re.findall(r'\{[^{}<]*#\d+[^{}<]*\}', html.unescape(x)))
print('=' * 20, '... -> Mendeley Cite')
code, out = run('to-mendeley', WS)
print('exit', code, '|', next((l.strip() for l in out.splitlines() if 'side by side' in l), 'NO NOTE')[:60])
x = zipfile.ZipFile(B + '/word_side_Mendeley.docx').read('word/document.xml').decode('utf-8')
for tag in re.findall(r'<w:tag w:val="MENDELEY_CITATION_v3_([^"]+)"', x):
    obj = json.loads(base64.b64decode(tag + '=' * (-len(tag) % 4)).decode('utf-8'))
    print('   citation:', ' + '.join(ci['itemData'].get('title') for ci in obj['citationItems']))

# ------------------------------------------------------------------------------------------------ Citavi
def ref(rid, rtype, **f):
    d = {'$id': rid, '$type': 'SwissAcademic.Citavi.Reference, SwissAcademic.Citavi', 'Id': 'ref-' + rid,
         'ReferenceType': rtype, 'CreatedBy': '_Tester', 'CreatedOn': '2025-01-01T10:00:00'}
    d.update(f)
    return d


def pers(i, last, first='', middle='', prefix=''):
    p = {'$id': i, '$type': 'SwissAcademic.Citavi.Person, SwissAcademic.Citavi', 'LastName': last}
    if first:
        p['FirstName'] = first
    if middle:
        p['MiddleName'] = middle
    if prefix:
        p['Prefix'] = prefix
    return p


def entry(i, reference=None, ref_id=None, pages=None, numbering=0, prefix=None, bibonly=False):
    e = {'$id': i, '$type': 'SwissAcademic.Citavi.Citations.WordPlaceholderEntry, SwissAcademic.Citavi',
         'Id': 'entry-' + i, 'ReferenceId': ref_id or ('ref-' + reference['$id'] if reference else ''),
         'RangeLength': 10, 'UseNumberingTypeOfParentDocument': False}
    if reference is not None:
        e['Reference'] = reference
    if pages:
        a, _, b = pages.partition('-')
        e['PageRange'] = {'$id': i + 'p', '$type': 'SwissAcademic.PageRange, SwissAcademic', 'OriginalString': pages,
                          'NumberingType': numbering, 'NumeralSystem': 0,
                          'StartPage': {'$id': i + 's', 'OriginalString': a, 'Number': int(a) if a.isdigit() else 0},
                          'EndPage': {'$id': i + 'e', 'OriginalString': b} if b else {'$id': i + 'e'}}
    if prefix:
        e['Prefix'] = prefix
    if bibonly:
        e['BibliographyEntry'] = '/bibonly'
    return e


def placeholder(n, entries, shown):
    obj = {'$id': 'ph%d' % n, '$type': 'SwissAcademic.Citavi.Citations.WordPlaceholder, SwissAcademic.Citavi',
           'Entries': entries, 'Tag': 'CitaviPlaceholder#0000000%d-aaaa-bbbb-cccc-dddddddddddd' % n,
           'Text': shown, 'WAIVersion': '6.14.0.0'}
    b64 = base64.b64encode(json.dumps(obj, ensure_ascii=False).encode('utf-8')).decode('ascii')
    pr = ('<w:alias w:val="To edit, see citavi.com/edit"/><w:tag w:val="CitaviPlaceholder#0000000%d-aaaa-bbbb-cccc-'
          'dddddddddddd"/><w:id w:val="%d"/>' % (n, 100 + n))
    return sdt(pr, field('ADDIN CitaviPlaceholder{%s}' % b64, shown, split=3))


proj = {'$id': 'proj', '$type': 'SwissAcademic.Citavi.Project, SwissAcademic.Citavi'}
journal = {'$id': 'per1', '$type': 'SwissAcademic.Citavi.Periodical, SwissAcademic.Citavi', 'Name': 'Paper and Ink',
           'StandardAbbreviation': 'Paper Ink', 'Issn': '1234-5678'}
publisher = {'$id': 'pub1', '$type': 'SwissAcademic.Citavi.Publisher, SwissAcademic.Citavi', 'Name': 'Example Press'}
art = ref('r1', 'JournalArticle', Authors=[pers('a1', 'Smith', 'Jane', 'B.'), pers('a2', 'Berg', 'Anna', prefix='van den')],
          Title='Ribbon tying by hand', Subtitle='a sample study', Periodical=journal, Year='2020', Volume='12',
          Number='3', PageRange='<sp>\r\n  <n>45</n>\r\n  <in>true</in>\r\n  <os>45</os>\r\n  <ps>45</ps>\r\n</sp>\r\n'
          '<ep>\r\n  <n>67</n>\r\n  <in>true</in>\r\n  <os>67</os>\r\n  <ps>67</ps>\r\n</ep>\r\n<os>45-67</os>',
          Doi='10.5555/test.2020.7', Keywords=[{'$id': 'k1', 'Name': 'pencils'}, {'$id': 'k2', 'Name': 'stickers'}],
          Project=proj, LanguageCode='en', SpecificField1='Web of Science')
book = ref('r2', 'Book', Authors=[pers('a3', 'Kim', 'Young')], Title='Coloured Pencils', Publishers=[publisher],
           PlaceOfPublication='Exampletown', Year='2019', Edition='2', Isbn='978-0-00-000000-0',
           SeriesTitle={'$id': 'ser1', 'Name': 'Pencil Letters'}, Number='7', Project={'$ref': 'proj'})
parent = ref('r3', 'BookEdited', Editors=[pers('a4', 'Novik', 'Ivan')], Title='Handbook of Pencils',
             Publishers=[{'$ref': 'pub1'}], PlaceOfPublication='Sampleton', Year='2018', Isbn='978-1-11-111111-1')
chapter = ref('r4', 'Contribution', Authors=[pers('a5', 'Lee', 'Kim')], Title='Pencil boxes', ParentReference=parent,
              PageRange={'$id': 'pr4', 'OriginalString': '1-20'})
thesis = ref('r5', 'Thesis', Authors=[pers('a6', 'Okonkwo', 'Ann')], Title='Pencil boxes in two sizes',
             TitleSupplement='Dissertation', Organizations=[pers('o1', 'Example University')], Year='2020',
             PlaceOfPublication='Exampletown')
web = ref('r6', 'InternetDocument', Organizations=[pers('o2', 'ONSI')], Title='Online Sticker Index',
          OnlineAddress='https://example.org/index', AccessDate='01.12.2026', Year='2026', Date='15.03.2026')
court = ref('r7', 'CourtDecision', Organizations=[pers('o3', 'Example Court')], Title='Brown v. Example Board',
            Year='1990', Date='03.04.1990', Number='1', SpecificField2='a filed note', Price='0')
citavi_body = ''.join([
    para(text('Colours '), placeholder(1, [entry('e1', art, pages='50', prefix='Vgl. ')], '(Vgl. Smith et al. 2020, S. 50)'), text('.')),
    para(text('Books '), placeholder(2, [entry('e2', book), entry('e3', chapter, pages='5-6', numbering=1)],
                                     '(Kim 2019; Lee 2018, Sp. 5-6)'), text('.')),
    para(text('Thesis and web '), placeholder(3, [entry('e4', thesis), entry('e5', web)], '(Okonkwo 2020; ONSI 2026)'), text('.')),
    para(text('Again, without the data repeated '), placeholder(4, [entry('e6', ref_id='ref-r1', pages='60')], '(Smith et al. 2020, S. 60)'),
         text(' and a case '), placeholder(5, [entry('e7', court, bibonly=True)], ''), text('.')),
    sdt('<w:alias w:val="To edit, see citavi.com/edit"/><w:tag w:val="CitaviBibliography"/><w:id w:val="300"/>',
        para(field('ADDIN CITAVI BIBLIOGRAPHY', 'Kim, Young (2019): Coloured Pencils.')) +
        para(text('Smith, Jane (2020): Ribbon tying by hand.'))),
    para(text('The end.')),
])
C = B + '/citavi.docx'
write_docx(C, citavi_body)

print('=' * 20, 'Citavi: inspect')
code, out = run('inspect', C)
print('exit', code)
print(out)
print('=' * 20, 'Citavi -> Zotero')
code, out = run('to-zotero', C)
print('exit', code)
print('\n'.join(l for l in out.splitlines() if 'Note' in l or 'Written' in l or 'Stopped' in l or 'citations (' in l))
show_zotero(B + '/citavi_Zotero.docx')
print('=' * 20, 'Citavi -> EndNote')
code, out = run('to-endnote', C)
print('exit', code)
xml = open(B + '/citavi_EndNote_import.xml', encoding='utf-8').read()
print('   import record types:', re.findall(r'<ref-type name="([^"]+)"', xml))
endnote_export(B + '/citavi_EndNote_import.xml', B + '/citavi_lib.xml')
code, out = run('to-endnote', C, B + '/citavi_lib.xml')
print('exit', code)
x = zipfile.ZipFile(B + '/citavi_EndNote.docx').read('word/document.xml').decode('utf-8')
vis = re.sub(r'<w:instrText\b.*?</w:instrText>', '', x, flags=re.S)
print('   text:', ' | '.join(re.findall(r'<w:t\b[^>]*>([^<]*)</w:t>', vis)))
print('   content controls left:', x.count('<w:sdt>'), '| Citavi left:', x.count('CitaviPlaceholder') + x.count('CITAVI BIBLIOGRAPHY'))

# ------------------------------------------------------------------------------------------------ diagnoses
print('=' * 20, 'diagnoses')
gd = B + '/gdocs.docx'
write_docx(gd, para(text('As shown '), '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> '
                    'HYPERLINK "https://www.zotero.org/google-docs/?a1b2c3" \\h </w:instrText></w:r><w:r><w:fldChar '
                    'w:fldCharType="separate"/></w:r><w:r><w:t>(Smith, 2020)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'))
code, out = run('to-zotero', gd)
print('Google Docs download, to-zotero: exit', code)
print(out.splitlines()[-1] if out.count('\n') < 4 else '\n'.join(out.splitlines()[-3:]))
pt = B + '/plain.docx'
write_docx(pt, para(text('As shown (Smith, 2020).')) + para(text('Smith, J. (2020). Coloured Pencils.'), style='Bibliography') +
           para(text('Lee, K. (2019). Buttons in boxes.'), style='Bibliography'))
code, out = run('to-endnote', pt)
print('plain-text bibliography, to-endnote: exit', code)
print('\n'.join(out.splitlines()[-2:]))
st = B + '/static.docx'
write_docx(st, para(text('As shown (Smith, 2020).')), SOURCES)
code, out = run('inspect', st)
print('Word sources, no citations, inspect: exit', code)
print('\n'.join(l for l in out.splitlines() if 'Note' in l))

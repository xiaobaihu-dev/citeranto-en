"""to-mendeley: Zotero, EndNote, Mendeley Desktop, Citavi and Word citations become Mendeley Cite citations
(content controls tagged MENDELEY_CITATION_v3_ + base64 JSON), the bibliography a MENDELEY_BIBLIOGRAPHY content
control that still shows its entries, and Mendeley Cite's add-in settings (a web extension part listing every
citation) are written the way Mendeley Cite writes them. Citations are linked to Mendeley ids found in a Word file
with Mendeley Cite citations, in Mendeley Cite citations already in the document, or in Mendeley Desktop links.
Also: citations that fill a whole paragraph (a content control around the paragraph) convert in every direction."""
import os, re, sys, json, html, base64, shutil, subprocess, zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, zfield, CT, RELS, NS
import citeranto as cs

B = os.path.join(WORK, 'mendeley')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)


def run(*args):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL] + list(args), capture_output=True, text=True,
                       encoding='utf-8', errors='replace', cwd=B)
    return r.returncode, hide_work(r.stdout + r.stderr)


def show(title, code, out, keep=('Linked', 'Written', 'Note', 'Stopped', 'Mendeley Cite citations in', 'Several',
                                 'differ', 'agree', 'Check only', '  #', 'Next', '      ')):
    print('---', title, '| exit', code)
    for line in out.splitlines():
        if line.strip().startswith(keep) or line.startswith(keep):
            print('  ' + line.strip()[:170])


def text(t):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % html.escape(t, quote=False)


def mc_tag(obj):
    return 'MENDELEY_CITATION_v3_' + base64.b64encode(json.dumps(obj, separators=(',', ':')).encode()).decode()


def mc_cite(cid, items, shown, block=False):
    """A Mendeley Cite citation as Mendeley Cite writes it; block: alone in its paragraph."""
    obj = {'citationID': 'MENDELEY_CITATION_%s' % cid, 'properties': {'noteIndex': 0}, 'isEdited': False,
           'manualOverride': {'isManuallyOverridden': False, 'citeprocText': html.escape(shown, quote=False),
                              'manualOverrideText': ''},
           'citationItems': [{'id': i, 'itemData': dict(d, id=i), 'isTemporary': False} for i, d in items]}
    pr = '<w:sdtPr><w:tag w:val="%s"/><w:id w:val="%d"/></w:sdtPr>' % (mc_tag(obj), 7000 + len(cid))
    if block:
        return '<w:sdt>%s<w:sdtContent><w:p><w:pPr><w:jc w:val="left"/></w:pPr>%s<w:proofErr w:type="spellStart"/>' \
               '</w:p></w:sdtContent></w:sdt>' % (pr, text(shown))
    return '<w:sdt>%s<w:sdtContent>%s</w:sdtContent></w:sdt>' % (pr, text(shown))


def docx(path, body, webext=None):
    """A Word file with this body XML; webext: Mendeley Cite settings (name -> JSON text) in a web extension."""
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document %s><w:body>%s<w:sectPr/></w:body>'
           '</w:document>') % (NS, body)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        ct, rels = CT, RELS
        if webext is not None:
            ct = ct.replace('</Types>', '<Override PartName="/word/webextensions/taskpanes.xml" ContentType="%s"/>'
                            '<Override PartName="/word/webextensions/webextension1.xml" ContentType="%s"/></Types>'
                            % (cs.WE_TASKPANES_CT, cs.WE_CT))
            rels = rels.replace('</Relationships>', '<Relationship Id="rId2" Type="%s" Target="word/webextensions/'
                                'taskpanes.xml"/></Relationships>' % cs.WE_TASKPANES_REL)
            props = ''.join('<we:property name="%s" value="%s"/>' % (k, html.escape(v)) for k, v in webext.items())
            z.writestr('word/webextensions/webextension1.xml', cs.XML_HEAD + (
                '<we:webextension xmlns:we="%s" id="{00000000-0000-0000-0000-000000000001}"><we:reference '
                'id="wa104382081" version="1.55.1.0" store="en-US" storeType="OMEX"/><we:alternateReferences/>'
                '<we:properties>%s</we:properties><we:bindings/><we:snapshot xmlns:r="%s"/></we:webextension>')
                % (cs.WE_NS, props, cs.OFFICE_R_NS))
            z.writestr('word/webextensions/taskpanes.xml', cs.XML_HEAD + (
                '<wetp:taskpanes xmlns:wetp="%s"><wetp:taskpane dockstate="right" visibility="0" width="438" row="2">'
                '<wetp:webextensionref xmlns:r="%s" r:id="rId1"/></wetp:taskpane></wetp:taskpanes>')
                % (cs.WETP_NS, cs.OFFICE_R_NS))
            z.writestr('word/webextensions/_rels/taskpanes.xml.rels', cs.XML_HEAD + (
                '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s" Target="webextension1.xml"/>'
                '</Relationships>') % (cs.PKG_REL_NS, cs.WE_REL))
        z.writestr('[Content_Types].xml', ct)
        z.writestr('_rels/.rels', rels)
        z.writestr('word/document.xml', doc)


def mendeley_view(path, ids=None):
    """What a converted file holds: its citations (read back by this program), the add-in settings, the parts."""
    ids = ids or {}
    d = cs.Docx(path)
    rd = cs.Reader(d)
    name = lambda i: ids.get(i, 'new' if len(i) == 36 else i)
    for c in rd.cites:
        if c.source != 'mendeley-cite':
            print('   %s citation (not Mendeley Cite)' % c.source)
            continue
        obj = cs.mendeley_tag_obj(c.sdt[2])
        items = ['%s=%s%s' % (short(ci['itemData'].get('title')), name(ci['id']),
                              ''.join(' %s:%s' % (k, ci[k]) for k in ('locator', 'label', 'prefix', 'suffix',
                                                                      'suppress-author', 'author-only') if k in ci))
                 for ci in obj['citationItems']]
        mo = obj['manualOverride']
        print('   "%s" | %s | citeproc %s%s' % (cs.visible_text(d.read(c.part)[c.sdt[3]:c.sdt[4]]), '; '.join(items),
                                                  mo['citeprocText'], ' | MANUAL "%s"' % mo['manualOverrideText']
                                                  if mo['isManuallyOverridden'] else ''))
    x = d.read(d.main)
    bib = [s for s in cs.scan_sdts(x) if s[2] == 'MENDELEY_BIBLIOGRAPHY']
    print('   bibliography:', ' / '.join(cs.para_texts(x[bib[0][3]:bib[0][4]])) if bib else '(none)',
          '| sdt ids unique:', len(set(re.findall(r'<w:id w:val="(-?\d+)"', x))) ==
          len(re.findall(r'<w:id w:val="(-?\d+)"', x)))
    names = d.names
    we = [n for n in names if re.search(r'webextension\d+\.xml$', n)]
    if we:
        w = d.read(we[0])
        props = {html.unescape(k): html.unescape(v) for k, v in re.findall(r'name="([^"]*)" value="([^"]*)"', w)}
        cites = json.loads(props['MENDELEY_CITATIONS'])
        tags = [s[2] for part, _ in d.story_parts() for s in cs.scan_sdts(d.read(part))
                if s[2].startswith('MENDELEY_CITATION')]
        same = [c['citationTag'] for c in cites] == tags and all(
            {k: v for k, v in c.items() if k != 'citationTag'} == cs.mendeley_tag_obj(t) for c, t in zip(cites, tags))
        print('   settings: %s | %d citations, same as the text and in its order: %s | keys %s | style %s | dirty %s'
              % (', '.join(we), len(cites), same, list(cites[0]) if cites else '-',
                 json.loads(props.get('MENDELEY_CITATIONS_STYLE', '{}')).get('id', '-').rsplit('/', 1)[-1],
                 props.get('MENDELEY_BIBLIOGRAPHY_IS_DIRTY')))
        ct = d.read('[Content_Types].xml')
        print('   package: taskpanes %d, root link %s, types %s, %s' % (
            len(re.findall(r'<wetp:taskpane\b', d.read('word/webextensions/taskpanes.xml'))),
            d.read('_rels/.rels').count('webextensiontaskpanes'), ct.count('webextensiontaskpanes+xml'),
            ct.count('webextension+xml')))
        for n in names:
            if n.endswith(('.xml', '.rels')):
                cs.well_formed(d.read(n), n)


def short(s, n=24):
    s = cs.plain(s or '')
    return s if len(s) <= n else s[:n - 1] + '…'


ART = {'type': 'article-journal', 'title': 'Buttons in boxes', 'author': [{'family': 'Ferreira', 'given': 'Ana'},
       {'family': 'Novik', 'given': 'Jan'}], 'issued': {'date-parts': [[2019]]}, 'container-title': 'Box Notes',
       'volume': '4', 'page': '1-9', 'DOI': '10.5555/bn.2019.1', '_uri': 'http://zotero.org/users/4242/items/AAAA1111'}
BOOK = {'type': 'book', 'title': 'Sticker List', 'author': [{'family': 'Lund', 'given': 'Per'}],
        'issued': {'date-parts': [[2001]]}, 'publisher': 'North Press', '_uri': 'http://zotero.org/users/4242/items/BBBB2222'}
DATA = {'type': 'dataset', 'title': 'Box Sizes Table', 'author': [{'literal': 'Sizes Group'}],
        'issued': {'date-parts': [[2022]]}, 'version': '2', '_uri': 'http://zotero.org/users/4242/items/CCCC3333'}
ZH = {'type': 'article-journal', 'title': '彩色画笔名称表整理', 'author': [{'family': '张', 'given': '三'}],
      'issued': {'date-parts': [[2020]]}, 'container-title': '文具学报', '_uri': 'http://zotero.org/users/4242/items/DDDD4444'}
ital = '<w:r><w:rPr><w:i/></w:rPr><w:t>Sticker List</w:t></w:r>'
zbib = ('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>%s</w:p>' % text('References') +
        '<w:p><w:pPr><w:pStyle w:val="Bibliography"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r>'
        '<w:instrText xml:space="preserve"> ADDIN ZOTERO_BIBL {"uncited":[["http://zotero.org/users/4242/items/EEEE5555"]],'
        '"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY '
        '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>%s</w:p>'
        '<w:p><w:pPr><w:pStyle w:val="Bibliography"/></w:pPr>%s%s%s</w:p>'
        '<w:p><w:pPr><w:pStyle w:val="Bibliography"/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>%s'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>') % (
    text('Ferreira, A., & Novik, J. (2019). Buttons in boxes. Box Notes, 4, 1-9.'), text('Lund, P. (2001). '), ital,
    text('. North Press.'), text('Sizes Group. (2022). Box Sizes Table (Version 2) [Data set].'))
edited = zfield([(1, dict(ART), None)], display='(Ferreira and Novik, 2019, my edit)')
edited = edited.replace('"noteIndex": 0', '"noteIndex": 0, "dontUpdate": true')
make_docx(B + '/zotero.docx', [
    zfield([(1, dict(ART), None), (2, dict(BOOK), None)], display='(Ferreira and Novik, 2019; Lund, 2001)')
    + text(' and ') + zfield([(3, dict(DATA), {'locator': '12', 'label': 'page', 'prefix': 'see '})],
                             display='(see Sizes Group, 2022, p. 12)'),
    zfield([(4, dict(ZH), None)], display='(张, 2020)') + text(' then ') + edited,
    zfield([(2, dict(BOOK), {'author-only': True})], display='Lund') + text(' ') +
    zfield([(2, dict(BOOK), {'suppress-author': True})], display='(2001)')], extra_body=zbib)

print('=' * 20, 'Zotero -> Mendeley Cite')
code, out = run('to-mendeley', 'zotero.docx')
show('to-mendeley zotero.docx', code, out)
mendeley_view(B + '/zotero_Mendeley.docx')
code, out = run('compare', 'zotero.docx', 'zotero_Mendeley.docx')
print('  compare:', ' | '.join(l.strip() for l in out.splitlines() if 'read the same' in l or 'They read' in l
                                or l.strip().startswith(('Bibliography:', 'Citations in'))))
x = zipfile.ZipFile(B + '/zotero_Mendeley.docx').read('word/document.xml').decode()
heading = x.find('>References<')
print('  heading outside the Mendeley bibliography:', 0 <= heading < x.find('MENDELEY_BIBLIOGRAPHY'),
      '| section break after it:', x.find('<w:sectPr><w:pgSz') > x.find('MENDELEY_BIBLIOGRAPHY'),
      '| Zotero fields left:', x.count('ZOTERO_'))
imp = open(B + '/zotero_Mendeley_import.xml', encoding='utf-8').read()
print('  import file:', re.findall(r'<ref-type name="([^"]+)"', imp), '| reads back:',
      len(list(cs.ET.fromstring(imp.encode()).iter('record'))))
tag = [s[2] for s in cs.scan_sdts(x) if s[2].startswith('MENDELEY_CITATION')][2]
raw = base64.b64decode(tag[len('MENDELEY_CITATION_v3_'):]).decode('utf-8')
print('  tag JSON as JavaScript writes it (compact, characters as they are):', ', "' not in raw and '张' in raw)

print('=' * 20, 'the same again: round trip back to Zotero and EndNote')
code, out = run('to-zotero', 'zotero_Mendeley.docx')
show('to-zotero zotero_Mendeley.docx', code, out, keep=('Written', 'Stopped'))
rd = cs.Reader(cs.Docx(B + '/zotero_Mendeley_Zotero.docx'))
print('   ', [(c.source, len(c.items)) for c in rd.cites], [b.source for b in rd.bibs])
code, out = run('to-endnote', 'zotero_Mendeley.docx')
show('to-endnote zotero_Mendeley.docx', code, out, keep=('Written', 'Stopped'))
code, out = run('to-mendeley', 'zotero_Mendeley.docx')
show('to-mendeley on a file that has only Mendeley Cite citations', code, out, keep=('Stopped',))

print('=' * 20, 'linking: a Word file with Mendeley Cite citations gives the Mendeley ids')
M_ART, M_BOOK = '0f6c1d2e-3a4b-3c5d-8e6f-708192a3b4c5', '1a2b3c4d-5e6f-3a7b-8c9d-0e1f2a3b4c5d'
lib_art = {'type': 'article-journal', 'title': 'Buttons in boxes', 'author': [{'family': 'Ferreira', 'given': 'Ana'}],
           'issued': {'date-parts': [[2019]]}, 'container-title': 'Box Notes', 'DOI': '10.5555/BN.2019.1'}
lib_book = {'type': 'book', 'title': 'Sticker list', 'author': [{'family': 'Lund', 'given': 'Per'}],
            'issued': {'date-parts': [[2001]]}, 'publisher': 'North Press'}
docx(B + '/ids.docx', '<w:p>%s</w:p>' % mc_cite('ids1', [(M_ART, lib_art), (M_BOOK, lib_book)], '(Ferreira, 2019; Lund, 2001)'))
code, out = run('to-mendeley', 'zotero.docx', 'ids.docx')
show('to-mendeley zotero.docx ids.docx', code, out)
mendeley_view(B + '/zotero_Mendeley_2.docx', {M_ART: 'M_ART', M_BOOK: 'M_BOOK'})
imp = open(B + '/zotero_Mendeley_import_2.xml', encoding='utf-8').read()
print('  import file now holds only:', [cs.plain(t) for t in re.findall(r'<title><style[^>]*>([^<]*)</style>', imp)])
code, out = run('to-mendeley', 'zotero.docx', 'zotero.docx')
show('a second file without Mendeley Cite citations', code, out, keep=('Stopped',))

print('=' * 20, 'an export of the Mendeley library says which references it has: only the others are imported')
mexp = ('<?xml version="1.0" encoding="UTF-8"?>\n<xml>\n  <records>\n'
        '    <record>\n      <ref-type name="Journal Article"></ref-type>\n      <contributors>\n        <authors>\n'
        '          <author>\n            Ferreira, Ana\n          </author>\n        </authors>\n      </contributors>\n'
        '      <titles>\n        <title>Buttons in boxes</title>\n      </titles>\n      <dates>\n        <year>2019</year>\n'
        '      </dates>\n      <electronic-resource-num>10.5555&#x2F;bn.2019.1</electronic-resource-num>\n'
        '      <periodical><full-title>Box Notes</full-title></periodical>\n    </record>\n'
        '    <record>\n      <ref-type name="generic"></ref-type>\n      <contributors>\n        <authors>\n'
        '          <author>\n            Sizes Group\n          </author>\n        </authors>\n      </contributors>\n'
        '      <titles>\n        <title>Box Sizes Table</title>\n      </titles>\n      <dates>\n        <year>2022</year>\n'
        '      </dates>\n    </record>\n  </records>\n</xml>\n')
open(B + '/mendeley_library.xml', 'w', encoding='utf-8').write(mexp)
code, out = run('to-mendeley', 'zotero.docx', 'mendeley_library.xml')
show('to-mendeley zotero.docx mendeley_library.xml (Mendeley\'s own EndNote XML export)', code, out,
     keep=('Mendeley export', 'Already', 'Not in', '   ', 'Written', '      2.', '      3.', 'Stopped'))
imp = open(B + '/zotero_Mendeley_import_3.xml', encoding='utf-8').read()
print('  import file holds only:', [cs.plain(t) for t in re.findall(r'<title><style[^>]*>([^<]*)</style>', imp)])
open(B + '/mendeley_library.ris', 'w', encoding='utf-8').write(
    'TY  - BOOK\nAU  - Lund, Per\nTI  - Sticker List\nPY  - 2001\nER  - \n\nTY  - JOUR\nAU  - 张, 三\nTI  - 彩色画笔名称表整理\n'
    'PY  - 2020\nER  - \n')
code, out = run('to-mendeley', 'zotero.docx', 'ids.docx', '--mendeley-export', 'mendeley_library.ris')
show('ids.docx and a RIS export together', code, out, keep=('Mendeley export', 'Already', 'Linked', 'Written',
                                                             'Nothing to import', 'Stopped'))
open(B + '/mendeley_library.bib', 'w').write('@book{x, title={Sticker List}}')
code, out = run('to-mendeley', 'zotero.docx', 'mendeley_library.bib')
show('a BibTeX export', code, out, keep=('Stopped',))

print('=' * 20, 'a document that already has Mendeley Cite citations (one fills its paragraph) and its settings')
M_OLD = '2b3c4d5e-6f70-3182-9a3b-4c5d6e7f8091'
old_art = dict(lib_art, title='Buttons in boxes')
body = ('<w:p>%s%s</w:p>' % (text('Zotero first '), zfield([(1, dict(ART), None)], display='(Ferreira and Novik, 2019)'))
        + mc_cite('old1', [(M_OLD, old_art)], '(Ferreira and Novik, 2019)', block=True)
        + '<w:p>%s%s</w:p>' % (text('A book '), zfield([(2, dict(BOOK), None)], display='(Lund, 2001)'))
        + '<w:sdt><w:sdtPr><w:tag w:val="MENDELEY_BIBLIOGRAPHY"/><w:id w:val="9"/></w:sdtPr><w:sdtContent><w:p>%s</w:p>'
          '</w:sdtContent></w:sdt>' % text('Ferreira, A. (2019). Buttons in boxes.')
        + '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_BIBL '
          '{} CSL_BIBLIOGRAPHY </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>%s<w:r>'
          '<w:fldChar w:fldCharType="end"/></w:r></w:p>' % text('Lund, P. (2001). Sticker List.'))
ieee = json.dumps({'id': 'https://www.zotero.org/styles/ieee', 'title': 'IEEE', 'format': 'numeric',
                   'defaultLocale': None, 'isLocaleCodeValid': True}, separators=(',', ':'))
docx(B + '/mixed.docx', body, webext={'MENDELEY_CITATIONS': '[]', 'MENDELEY_CITATIONS_STYLE': ieee})
code, out = run('inspect', 'mixed.docx')
print('  inspect:', out.splitlines()[2].strip())
code, out = run('to-mendeley', 'mixed.docx')
show('to-mendeley mixed.docx', code, out)
mendeley_view(B + '/mixed_Mendeley.docx', {M_OLD: 'M_OLD'})
old = [s[2] for s in cs.scan_sdts(cs.Docx(B + '/mixed.docx').read('word/document.xml')) if 'v3' in s[2]][0]
print('  the old citation is unchanged:', old in cs.Docx(B + '/mixed_Mendeley.docx').read('word/document.xml'))
for cmd in ('to-zotero', 'to-endnote'):
    code, out = run(cmd, 'mixed_Mendeley.docx')
    show('%s on it (a citation that fills its paragraph)' % cmd, code, out, keep=('Written', 'Stopped'))
x = zipfile.ZipFile(B + '/mixed_Mendeley_Zotero.docx').read('word/document.xml').decode()
para = re.search(r'<w:p\b(?:(?!</w:p>).)*?ZOTERO_ITEM(?:(?!</w:p>).)*?</w:p>', x[x.find('Zotero first') + 20:], re.S)
print('  the paragraph stays, with its properties:', '<w:jc w:val="left"/>' in para.group(0), '| sdt left:',
      x.count('<w:sdt>'))

print('=' * 20, 'EndNote -> Mendeley Cite: "Author (Year)", "show only in bibliography", links to the bibliography')
st = lambda v: '<style face="normal" font="default" size="100%%">%s</style>' % html.escape(v, quote=False)


def en_cite(rec, author, year, title, extra='', attrs=''):
    return ('<Cite%s><Author>%s</Author><Year>%s</Year><RecNum>%d</RecNum><record><rec-number>%d</rec-number>'
            '<foreign-keys><key app="EN" db-id="mdb">%d</key></foreign-keys><ref-type name="Journal Article">17'
            '</ref-type><contributors><authors><author>%s</author></authors></contributors><titles><title>%s</title>'
            '<secondary-title>%s</secondary-title></titles><dates><year>%s</year></dates>%s</record></Cite>') % (
        attrs, author.split(',')[0], year, rec, rec, rec, st(author), st(title), st('Pencil Letters'), st(year), extra)


def en_field(cites, shown_runs, display):
    xml = '<EndNote>%s<DisplayText>%s</DisplayText></EndNote>' % (''.join(cites), html.escape(display))
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE %s'
            '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>%s<w:r><w:fldChar '
            'w:fldCharType="end"/></w:r>') % (html.escape(xml, quote=False), shown_runs)


link = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK \\l '
        '"_ENREF_1" \\o "Kim, 2018 #1" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>1</w:t></w:r><w:r><w:fldChar '
        'w:fldCharType="end"/></w:r>')
make_docx(B + '/endnote.docx', [
    en_field([en_cite(1, 'Kim, Young', '2018', 'Paper clips')], link, '1'),
    en_field([en_cite(2, 'Smith, Jane', '2020', 'Pencil boxes', attrs=' AuthorYear="1"')], text('Smith (2020)'),
             'Smith (2020)'),
    en_field([en_cite(3, 'Lee, Min', '2019', 'Buttons', extra='<keywords><keyword>%s</keyword></keywords>'
                      % st('buttons'), attrs=' Hidden="1"')], '', ''),
    en_field([en_cite(4, 'Okafor, Chidi', '2022', 'Stamps', attrs=' ExcludeYear="1"')], text('(Okafor)'), '(Okafor)')])
code, out = run('to-mendeley', 'endnote.docx')
show('to-mendeley endnote.docx', code, out)
mendeley_view(B + '/endnote_Mendeley.docx')
x = zipfile.ZipFile(B + '/endnote_Mendeley.docx').read('word/document.xml').decode()
print('  text:', ' | '.join(cs.para_texts(x)), '| field codes left:', x.count('instrText'))
imp = open(B + '/endnote_Mendeley_import.xml', encoding='utf-8').read()
print('  EndNote keywords kept in the import file:', 'buttons' in imp)

print('=' * 20, 'Mendeley Desktop -> Mendeley Cite: the Mendeley document id is reused')
UUID = '5a3ae0ff-1a3e-4b4c-8d09-0123456789ab'
md = zfield([(1, dict(ART, _uri='http://www.mendeley.com/documents/?uuid=%s' % UUID), None)],
            instr_prefix='ADDIN CSL_CITATION ', display='(Ferreira and Novik, 2019)')
make_docx(B + '/desktop.docx', [md, zfield([(2, dict(BOOK), None)], display='(Lund, 2001)')])
code, out = run('to-mendeley', 'desktop.docx')
show('to-mendeley desktop.docx', code, out, keep=('Linked', 'Written'))
mendeley_view(B + '/desktop_Mendeley.docx', {UUID: 'DESKTOP_ID'})

print('=' * 20, 'citations in footnotes')
fn = ('<w:footnotes %s><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
      '<w:footnote w:id="1"><w:p>%s%s</w:p></w:footnote></w:footnotes>') % (
    NS, text('See '), zfield([(2, dict(BOOK), {'locator': '7'})], display='Lund, 2001, p. 7'))
make_docx(B + '/notes.docx', [zfield([(1, dict(ART), None)], display='(Ferreira and Novik, 2019)') +
                              '<w:r><w:footnoteReference w:id="1"/></w:r>'])
with zipfile.ZipFile(B + '/notes.docx') as z:
    parts = {n: z.read(n) for n in z.namelist()}
parts['[Content_Types].xml'] = parts['[Content_Types].xml'].replace(b'</Types>', (
    '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.'
    'wordprocessingml.footnotes+xml"/></Types>').encode())
parts['word/_rels/document.xml.rels'] = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s"><Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
    '</Relationships>' % cs.PKG_REL_NS).encode()
parts['word/footnotes.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + fn).encode()
with zipfile.ZipFile(B + '/notes.docx', 'w', zipfile.ZIP_DEFLATED) as z:
    for n, data in parts.items():
        z.writestr(n, data)
code, out = run('to-mendeley', 'notes.docx')
show('to-mendeley notes.docx', code, out, keep=('Written', 'Stopped'))
mendeley_view(B + '/notes_Mendeley.docx')
print('  in the footnote:', cs.para_texts(cs.Docx(B + '/notes_Mendeley.docx').read('word/footnotes.xml')))

print('=' * 20, 'the import file is written for Mendeley: types it has, no access dates, fields within its limits')
for d in (dict(DATA, DOI='10.5555/bst.2', publisher='Sizes Repository', URL='https://repo.example/bst'),
          {'type': 'software', 'title': 'ribboncount', 'author': [{'family': 'Ito', 'given': 'Ken'}], 'version': '1.2',
           'publisher': 'Code Hub', 'URL': 'https://code.example/ribboncount', 'issued': {'date-parts': [[2024]]}},
          {'type': 'webpage', 'title': 'Sticker portal', 'container-title': 'Pencil Society', 'URL': 'https://pencil.example',
           'issued': {'date-parts': [[2025, 3, 3]]}, 'accessed': {'date-parts': [[2026, 1, 9]]}},
          {'type': 'book', 'title': 'Pencils of the north', 'editor': [{'family': 'Lund', 'given': 'Per'}],
           'collection-title': 'Box Series', 'collection-number': '12', 'ISBN': '978-0-00-000000-1',
           'issued': {'date-parts': [[2010]]}},
          dict(ART, volume='4, supplement 2 (conference abstracts)', **{'title-short': 'Buttons ' * 9})):
    v, ctype, cut = cs.mendeley_view(d)
    print('  %-15s -> %-10s (Mendeley Cite: %s) | website/source %r | series %r | link %s | volume %r | number %r '
          '| access %r | authors %d, editors %d | moved for length: %s | notes: %s'
          % (d['type'], v['type'], ctype, v['secondary-title'], v['tertiary-title'], v['urls'], v['volume'],
             v['number'], v['access-date'], len(v['authors']), len(v['secondary-authors']), cut or '-',
             '; '.join(v['kept'][:4])))

print('=' * 20, 'linking to poorer Mendeley data: what the bibliography will show; or keep the document\'s data')
PAGE = {'type': 'webpage', 'title': 'Sticker portal', 'container-title': 'Pencil Society', 'URL': 'https://pencil.example',
        'issued': {'date-parts': [[2025]]}, 'accessed': {'date-parts': [[2026, 1, 9]]},
        '_uri': 'http://zotero.org/users/4242/items/FFFF6666'}
ART2 = dict(ART, title='Buttons of <i>Example ribbons</i> in boxes', **{'container-title-short': 'Box Not.'})
make_docx(B + '/poor.docx', [zfield([(1, dict(ART2), None), (2, dict(DATA), None), (3, dict(PAGE), None)],
                                    display='(Ferreira and Novik, 2019; Sizes Group, 2022; Sticker portal, 2025)')])
M_DATA, M_PAGE = '3c4d5e6f-7081-3293-a4b5-c6d7e8f90a1b', '4d5e6f70-8192-33a4-b5c6-d7e8f90a1b2c'
m_art = dict({k: v for k, v in ART.items() if not k.startswith('_')}, title='Buttons of Example ribbons in boxes')
m_data = {'type': 'article', 'title': 'Box Sizes Table', 'author': [{'family': 'Sizes Group'}],
          'issued': {'date-parts': [[2022]]}}
m_page = {'type': 'webpage', 'title': 'Sticker portal', 'container-title': 'Pencil Society', 'URL': 'https://pencil.example',
          'issued': {'date-parts': [[2025]]}, 'volume': '2026', 'issue': 'January 9'}
docx(B + '/poor_ids.docx', '<w:p>%s</w:p>' % mc_cite('ids2', [(M_ART, m_art), (M_DATA, m_data), (M_PAGE, m_page)],
                                                    '(Ferreira, 2019; Sizes Group, 2022; Sticker portal, 2025)'))
code, out = run('to-mendeley', 'poor.docx', 'poor_ids.docx')
show('to-mendeley poor.docx poor_ids.docx', code, out, keep=('Linked', 'With Mendeley', 'in the bibliography',
                                                              'Written', 'Stopped'))
mendeley_view(B + '/poor_Mendeley.docx', {M_ART: 'M_ART', M_DATA: 'M_DATA', M_PAGE: 'M_PAGE'})
code, out = run('to-mendeley', 'poor.docx', 'poor_ids.docx', '--keep-document-data', '--out', 'poor_kept.docx')
show('the same with --keep-document-data', code, out, keep=('Found', 'Linked', 'With Mendeley', 'differ',
                                                             'Written', '      The citations keep', 'Stopped'))
mendeley_view(B + '/poor_kept.docx', {M_ART: 'M_ART', M_DATA: 'M_DATA', M_PAGE: 'M_PAGE'})
obj = cs.mendeley_tag_obj([s[2] for s in cs.scan_sdts(cs.Docx(B + '/poor_kept.docx').read('word/document.xml'))
                           if s[2].startswith('MENDELEY_CITATION')][0])
print('  kept data:', [(ci['itemData']['type'], cs.plain(ci['itemData'].get('container-title-short', '')),
                        bool(ci['itemData'].get('accessed'))) for ci in obj['citationItems']])

print('=' * 20, '"exclude author" on a reference without an author, in a numbered style (EndNote sets it itself)')
anon = ('<Cite ExcludeAuth="1"><Year>2025</Year><RecNum>9</RecNum><record><rec-number>9</rec-number><foreign-keys>'
        '<key app="EN" db-id="mdb">9</key></foreign-keys><ref-type name="Web Page">12</ref-type><contributors/>'
        '<titles><title>%s</title><secondary-title>%s</secondary-title></titles><dates><year>%s</year></dates>'
        '</record></Cite>') % (st('Sticker portal'), st('Pencil Society'), st('2025'))
make_docx(B + '/anon.docx', [en_field([en_cite(1, 'Kim, Young', '2018', 'Paper clips'), anon], text('1, 2'), '1, 2'),
                             en_field([en_cite(5, 'Lee, Min', '2019', 'Buttons', attrs=' ExcludeAuth="1"')],
                                      text('3'), '3')])
make_docx(B + '/anon_ad.docx', [en_field([anon], text('(2025)'), '(2025)')])
for f in ('anon.docx', 'anon_ad.docx'):
    code, out = run('to-mendeley', f)
    show('to-mendeley %s' % f, code, out, keep=('Note: 1 reference without', 'Written', 'Stopped'))
    mendeley_view(B + '/' + f.replace('.docx', '_Mendeley.docx'))
code, out = run('to-zotero', 'anon.docx')
show('to-zotero anon.docx', code, out, keep=('Note: 1 reference without', 'Written', 'Stopped'))
rd = cs.Reader(cs.Docx(B + '/anon_Zotero.docx'))
print('  Zotero citations, "suppress author":', [[it.suppress_author for it in c.items] for c in rd.cites])
make_docx(B + '/anon_z.docx', [zfield([(1, dict(PAGE, author=[]), None)], display='(Sticker portal, 2025)')])
code, out = run('to-endnote', 'anon_z.docx')
show('to-endnote with a reference without an author', code, out, keep=('Note: 1 reference has no author',
                                                                        'Written', 'Stopped'))
from simulate import endnote_export
endnote_export(B + '/anon_z_EndNote_import.xml', B + '/anon_z_lib.xml', first=900)
code, out = run('to-endnote', 'anon_z.docx', 'anon_z_lib.xml')
show('... and with the EndNote export', code, out, keep=('Note: 1 reference has no author', 'Written', 'Stopped'))

print('=' * 20, 'a document that already has another add-in (its task pane), or an empty list of them')
WETP = 'http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11'
OREL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
OTHER_WE = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><we:webextension xmlns:we="http://schemas.microsoft.com/'
            'office/webextensions/webextension/2010/11" id="{AAAAAAAA-0000-0000-0000-000000000001}"><we:reference '
            'id="wa000000000" version="1.0.0.0" store="en-US" storeType="OMEX"/><we:alternateReferences/><we:properties/>'
            '<we:bindings/><we:snapshot xmlns:r="%s"/></we:webextension>' % OREL)
PANES = {'other': ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><wetp:taskpanes xmlns:wetp="%s"><wetp:taskpane '
                   'dockstate="right" visibility="0" width="350" row="1"><wetp:webextensionref xmlns:r="%s" r:id="rId1"/>'
                   '</wetp:taskpane></wetp:taskpanes>') % (WETP, OREL),
         'none': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><wetp:taskpanes xmlns:wetp="%s"/>' % WETP}
for name, panes in sorted(PANES.items()):
    path = B + '/addin_%s.docx' % name
    make_docx(path, [zfield([(1, {'type': 'book', 'title': 'Pane test', 'author': [{'family': 'Ode', 'given': 'Ann'}],
                                  'issued': {'date-parts': [[2021]]}, '_uri': 'http://zotero.org/users/42/items/PANE0001'},
                              None)], display='(Ode, 2021)')])
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts['_rels/.rels'] = parts['_rels/.rels'].replace(b'</Relationships>', (
        '<Relationship Id="rIdTp" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" '
        'Target="word/webextensions/taskpanes.xml"/></Relationships>').encode())
    parts['[Content_Types].xml'] = parts['[Content_Types].xml'].replace(b'</Types>', (
        '<Override PartName="/word/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/>'
        '<Override PartName="/word/webextensions/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"/>'
        '</Types>').encode())
    parts['word/webextensions/taskpanes.xml'] = panes.encode()
    parts['word/webextensions/webextension1.xml'] = OTHER_WE.encode()
    if 'webextensionref' in panes:
        parts['word/webextensions/_rels/taskpanes.xml.rels'] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/'
            'package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/'
            'webextension" Target="webextension1.xml"/></Relationships>').encode()
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, b in parts.items():
            z.writestr(n, b)
    code, out = run('to-mendeley', os.path.basename(path))
    show('to-mendeley addin_%s.docx' % name, code, out, keep=('Written: addin', 'Stopped'))
    if code == 0:
        with zipfile.ZipFile(B + '/addin_%s_Mendeley.docx' % name) as z:
            tp = z.read('word/webextensions/taskpanes.xml').decode()
            rels = z.read('word/webextensions/_rels/taskpanes.xml.rels').decode()
            mend = [n for n in z.namelist() if n.startswith('word/webextensions/webextension') and
                    'MENDELEY_CITATIONS' in z.read(n).decode()]
        print('  task panes:', tp.count('<wetp:taskpane '), '| linked:', re.findall(r'Target="([^"]+)"', rels),
              '| Mendeley settings in:', mend)

print('=' * 20, "the style a document was in: Zotero's stored preferences (in two pieces, stored out of order), Word's own")
prefs = ('<data data-version="3" zotero-version="7.0"><session id="abc"/><style id="http://www.zotero.org/styles/ieee" '
         'locale="en-US" hasBibliography="1" bibliographyStyleHasBeenSet="1"/><prefs><pref name="fieldType" '
         'value="Field"/><pref name="delayCitationUpdates" value="true"/></prefs></data>')
custom = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/'
          'officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
          '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="ZOTERO_PREF_2"><vt:lpwstr>%s</vt:lpwstr>'
          '</property><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="ZOTERO_PREF_1"><vt:lpwstr>%s'
          '</vt:lpwstr></property></Properties>') % (html.escape(prefs[120:]), html.escape(prefs[:120]))
make_docx(B + '/zprefs.docx', [zfield([(1, {'type': 'book', 'title': 'Pref test', 'author': [{'family': 'Ode', 'given': 'Ann'}],
                                             'issued': {'date-parts': [[2021]]}}, None)], display='[1]')])
with zipfile.ZipFile(B + '/zprefs.docx', 'a') as z:
    z.writestr('docProps/custom.xml', custom)
print('  Zotero:', cs.zotero_doc_state(cs.Docx(B + '/zprefs.docx')), cs.doc_style_name(cs.Docx(B + '/zprefs.docx')))
code, out = run('to-mendeley', 'zprefs.docx')
show('to-mendeley zprefs.docx', code, out, keep=('Note: Mendeley Cite is set',))

print('=' * 20, '--check, and what the window says')
n0 = len(os.listdir(B))
code, out = run('to-mendeley', 'zotero.docx', '--check')
print('  --check: exit', code, '| files written:', len(os.listdir(B)) - n0)
for f, mode in (('zotero.docx', 'to-mendeley'), ('mixed_Mendeley.docx', 'to-mendeley'),
                ('zotero_Mendeley.docx', 'to-zotero'), ('endnote.docx', 'to-mendeley')):
    r = cs.quick_look(os.path.join(B, f), mode)
    print('  window, %s, %s: [%s] %s%s' % (f, mode, r['level'], r['summary'],
                                          ' (switch to %s)' % r['suggest'] if r['suggest'] else ''))

print('=' * 20, 'italics in titles: <i> typed into the title, or --plain-titles')
make_docx(B + '/ital.docx', [zfield([(1, {'type': 'article-journal', 'title': 'Card printing in <i>two '
                                         'colours</i> by hand', 'author': [{'family': 'Rivera', 'given': 'Ana'}],
                                         'container-title': 'Journal of Probe Studies',
                                         'issued': {'date-parts': [[2021]]}}, None)], display='(Rivera, 2021)')])
for extra in ([], ['--plain-titles']):
    for f in os.listdir(B):
        if f.startswith('ital_'):
            os.remove(os.path.join(B, f))
    code, out = run('to-mendeley', 'ital.docx', *extra)
    show('to-mendeley ital.docx %s' % ' '.join(extra), code, out, keep=('Note: 1 title', 'Written', 'Stopped'))
    x = open(B + '/ital_Mendeley_import.xml', encoding='utf-8').read()
    print('  title in the import file:', html.unescape(re.sub(r'<style[^>]*>|</style>', '',
                                                             re.search(r'<title>(.*?)</title>', x).group(1))))

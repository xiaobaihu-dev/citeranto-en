"""to-word: Zotero, EndNote and Mendeley Cite citations -> Word's own citations (References > Insert Citation).

1. One Zotero item of every Zotero item type, every field it has filled in, through Word's source list and back (as
   Citeranto reads Word's citations): which Word source type each gets and what each loses on the way.
2. What the converted file holds: the citation fields, the source list, the bibliography, the package parts.
3. Citation forms: pages, other locators, prefixes and suffixes, "omit author", "author only" before the year.
4. EndNote (shown only in the bibliography, "Author (Year)", exclude year) and Mendeley Cite citations, and
   --no-uncited.
5. A document that has a source list already: its sources are kept and reused.
6. The other way: the sources in a Word document's source list that the text does not cite, carried to Zotero
   (uncited items of its bibliography), EndNote (citations shown only in the bibliography) and Mendeley, and
   --no-uncited; and what the window sees in such files.
Made-up references."""
import os, re, sys, json, html, shutil, subprocess, zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, zfield, mc_field
from simulate import endnote_export
import citeranto as cs

B = os.path.join(WORK, 'toword')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)


def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL] + list(a), capture_output=True, text=True,
                       encoding='utf-8', errors='replace', cwd=B)
    return r.returncode, hide_work(r.stdout + r.stderr)


def show(title, code, out, keep=('Written', 'Note', 'Stopped', 'Next', '  ')):
    print('---', title, '| exit', code)
    for line in out.splitlines():
        if line.strip().startswith(keep) or re.match(r'\s+\d+ .* (?:cited|comes? along \(.*)$', line):
            print('  ' + line.strip()[:230])


def word_parts(path):
    """(document XML, source list XML) of a Word file."""
    z = zipfile.ZipFile(path)
    doc = z.read('word/document.xml').decode('utf-8')
    src = ''
    for n in z.namelist():
        if re.match(r'customXml/item\d+\.xml$', n):
            t = cs.xml_text_from_bytes(z.read(n))
            if 'bibliography' in t[:600]:
                src = t
    return doc, src


def fields(doc):
    return [html.unescape(m).strip() for m in re.findall(r'<w:instrText[^>]*>([^<]*)</w:instrText>', doc)]


# ================================================================ 1. every Zotero item type
VALUES = {
    'container-title': 'Container of {t}', 'collection-title': 'Series of {t}', 'publisher': 'Publisher of {t}',
    'publisher-place': 'Place of {t}', 'volume': '12', 'issue': '3', 'page': '45-67', 'number': 'N-{t}-42',
    'edition': '2', 'number-of-pages': '320', 'number-of-volumes': '4', 'section': 'S-7', 'chapter-number': 'C-9',
    'collection-number': '9', 'part-number': '2', 'part-title': 'Part title of {t}', 'genre': 'Genre of {t}',
    'medium': 'Medium of {t}', 'dimensions': '90 min', 'scale': '1:50000', 'ISBN': '978-0-00-000000-2',
    'ISSN': '1234-5679', 'archive': 'Archive of {t}', 'archive_location': 'Box 3', 'call-number': 'CN 1.2',
    'source': 'Catalog of {t}', 'language': 'zh-CN', 'event-title': 'Event of {t}', 'event-place': 'Event place {t}',
    'authority': 'Authority of {t}', 'references': 'References of {t}', 'status': 'Status of {t}',
    'version': '1.2.3', 'original-date': {'date-parts': [[1999]]}, 'original-publisher': 'Original publisher',
    'original-publisher-place': 'Original place', 'submitted': {'date-parts': [[2020, 1, 2]]}, 'PMID': '12345678',
    'PMCID': 'PMC1234567', 'journalAbbreviation': 'J. Abbr. {t}'}


def zotero_item(zt, i):
    texts, people = cs.ZOTERO_VARS[zt].split('|')
    d = {'type': cs.ZOTERO_CSL_TYPE[zt], 'title': 'Title of %s' % zt, 'issued': {'date-parts': [[2021, 5, 17]]},
         'accessed': {'date-parts': [[2026, 1, 9]]}, 'URL': 'https://example.org/%s' % zt,
         'DOI': '10.5555/%s.%d' % (zt.lower(), i), 'abstract': 'Abstract of %s' % zt, 'title-short': 'Short %s' % zt,
         'note': 'Plain extra note of %s' % zt}
    for v in texts.split():
        x = VALUES[v]
        d[v] = x.format(t=zt) if isinstance(x, str) else x
    for k, role in enumerate(people.split()):
        d[role] = [{'family': 'Role%s' % role.replace('-', '').title(), 'given': 'Ann Lee'}] if k else \
            [{'family': 'Rivera', 'given': 'Ana Maria'}, {'family': 'Berg', 'given': 'Jan', 'non-dropping-particle': 'van den'}]
    return d


SKIP = {'id', 'journalAbbreviation', 'shortTitle'}


def nv(k, v):
    if isinstance(v, list):
        return tuple(sorted((cs.fold(' '.join(x for x in (p.get('non-dropping-particle'), p.get('family') or
                                                           p.get('literal')) if x)),
                             cs.fold(p.get('given') or '')) for p in v if isinstance(p, dict)))
    if isinstance(v, dict):
        y, m, dd, lit = cs.csl_date(v)
        return (y, m, dd) if y is not None else lit
    return cs.fold(cs.clean(cs.plain(str(v))))


def csl_diff(a, b):
    out = [] if a.get('type') == b.get('type') else ['type %s -> %s' % (a.get('type'), b.get('type'))]
    for k in sorted(set(a) | set(b)):
        if k in SKIP or k == 'type':
            continue
        x, y = a.get(k), b.get(k)
        if x in (None, '', []) and y in (None, '', []):
            continue
        if x in (None, '', []):
            out.append('+%s' % k)
        elif y in (None, '', []):
            out.append('-%s' % k)
        elif nv(k, x) != nv(k, y):
            out.append('~%s' % k)
    return out


print('== 1. every Zotero item type -> Word -> back')
types = sorted(cs.ZOTERO_VARS)
orig = {}
paras = []
for i, zt in enumerate(types):
    d = zotero_item(zt, i)
    orig[zt] = d
    paras.append(zfield([(i + 1, dict(d, _uri='http://zotero.org/users/42/items/Z%07d' % i), None)],
                        display='(Rivera et al., 2021)'))
make_docx(B + '/zall.docx', paras)
code, out = run('to-word', 'zall.docx')
show('to-word zall.docx', code, out, keep=('Written', 'Note: Word', 'Stopped'))
doc, src = word_parts(B + '/zall_Word.docx')
print('  Word source types:', ', '.join('%s %d' % (t, n) for t, n in sorted(
    {t: src.count('<b:SourceType>%s<' % t) for t in set(re.findall(r'<b:SourceType>(\w+)<', src))}.items())))
back = cs.Reader(cs.Docx(B + '/zall_Word.docx'))
got = [c.items[0].work.csl for c in back.cites]
for zt, d2 in zip(types, got):
    w = re.search(r'<b:Title>Title of %s</b:Title>' % zt, src)
    stype = re.findall(r'<b:SourceType>(\w+)</b:SourceType>(?:(?!</b:Source>).)*?<b:Title>Title of %s<' % zt, src)
    print('  %-22s %-24s %s' % (zt, stype[0] if stype else '?', '; '.join(csl_diff(orig[zt], d2)) or 'unchanged'))

# ================================================================ 2. what the file holds
print('== 2. the converted file')
print('  first citation:', fields(doc)[0])
print('  source list:', re.match(r'<b:Sources[^>]*>', src).group(0)[:140])
print('  sources:', src.count('<b:Source>'), '| tags unique:', len(set(re.findall(r'<b:Tag>([^<]+)<', src))) ==
      src.count('<b:Source>'), '| Chinese language (2052):', src.count('<b:LCID>2052</b:LCID>'))
with zipfile.ZipFile(B + '/zall_Word.docx') as z:
    names = z.namelist()
    print('  parts:', sorted(n for n in names if n.startswith('customXml')))
    print('  relationships:', re.findall(r'Type="[^"]*/(customXml)" Target="([^"]+)"', z.read(
        'word/_rels/document.xml.rels').decode()))
    print('  content type:', re.findall(r'PartName="(/customXml/[^"]+)"', z.read('[Content_Types].xml').decode()))
print('  citations as content controls:', doc.count('<w:citation/>'), 'of', len(types))

# ================================================================ 3. citation forms
print('== 3. citation forms')
A = {'type': 'article-journal', 'title': 'Ribbon tying by <i>Example</i>', 'author': [
    {'family': 'Smith', 'given': 'Jane'}], 'container-title': 'Pencil Letters', 'issued': {'date-parts': [[2020]]}}
K = {'type': 'book', 'title': 'Handbook of pencils', 'author': [{'family': 'Kim', 'given': 'Young'}],
     'number-of-volumes': '4', 'issued': {'date-parts': [[2019]]}, 'publisher': 'Probe Press'}
U = 'http://zotero.org/users/42/items/'
paras = [
    zfield([(1, dict(A, _uri=U + 'A0000001'), {'locator': '25-27', 'label': 'page', 'prefix': 'see "also"',
                                               'suffix': 'and elsewhere'})], display='(see "also" Smith, 2020)'),
    zfield([(2, dict(K, _uri=U + 'K0000001'), {'locator': '3, p. 120', 'label': 'volume'}),
            (1, dict(A, _uri=U + 'A0000001'), {'locator': '4', 'label': 'figure'})], display='(Kim, 2019; Smith, 2020)'),
    zfield([(2, dict(K, _uri=U + 'K0000001'), {'author-only': True})], display='Kim') + '<w:r><w:t xml:space="preserve"> </w:t></w:r>' +
    zfield([(2, dict(K, _uri=U + 'K0000001'), {'suppress-author': True})], display='(2019)'),
    zfield([(1, dict(A, _uri=U + 'A0000001'), None)], display=''),
]
bib = ('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>References</w:t></w:r></w:p>'
       '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_BIBL '
       '{&quot;uncited&quot;:[[&quot;%sUNCITED1&quot;]],&quot;omitted&quot;:[],&quot;custom&quot;:[]} CSL_BIBLIOGRAPHY '
       '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Kim, Y. (2019). Handbook of '
       'pencils.</w:t></w:r></w:p><w:p><w:r><w:t>Smith, J. (2020). Ribbon tying.</w:t></w:r><w:r><w:fldChar '
       'w:fldCharType="end"/></w:r></w:p><w:p><w:r><w:t>After the bibliography.</w:t></w:r></w:p>') % U
make_docx(B + '/forms.docx', paras, extra_body=bib)
code, out = run('to-word', 'forms.docx')
show('to-word forms.docx', code, out, keep=('Written', 'Note: citation', 'Note: 1 entry', 'Note: the', 'Stopped'))
doc, src = word_parts(B + '/forms_Word.docx')
for f in fields(doc):
    print('  field:', f)
vis = re.sub(r'<w:instrText\b.*?</w:instrText>', '', doc, flags=re.S)
print('  text:', ' | '.join(html.unescape(t) for t in re.findall(r'<w:t\b[^>]*>([^<]*)</w:t>', vis)))
print('  bibliography content controls:', doc.count('w:val="Bibliographies"'), doc.count('<w:bibliography/>'),
      '| heading kept outside:', doc.find('>References<') < doc.find('w:val="Bibliographies"'))
code, out = run('inspect', 'forms_Word.docx')
print('  read back:', ' | '.join(l.strip() for l in out.splitlines()[2:6]))

# ---------------------------------------------------------------- a citation of many references
# Word reads at most 10 switches in a field (\m and \p each count): of a citation of more, Word shows only the first ones.
# 14 references, three with pages, become several Word citations side by side, each within the limit.
many = [(30 + k, dict(A, title='Pencil study %d' % k, issued={'date-parts': [[2000 + k]]}, _uri=U + 'M%07d' % k),
         {'locator': str(10 + k), 'label': 'page'} if k in (1, 5, 9) else None) for k in range(14)]
make_docx(B + '/many.docx', [zfield(many, display='(Smith, 2000, ...)')])
code, out = run('to-word', 'many.docx')
show('to-word many.docx', code, out, keep=('Written', 'Note: citation', 'Stopped'))
doc, src = word_parts(B + '/many_Word.docx')
for f in fields(doc):
    if f.startswith('CITATION'):
        print('  field: %d references, %d switches | %s' % (len(re.findall(r'(?:CITATION|\\m)\s+\S+', f)),
                                                         len(re.findall(r'\\[a-z]', f)), f[:70]))
vis = re.sub(r'<w:instrText\b.*?</w:instrText>', '', doc, flags=re.S)
print('  text:', ' | '.join(html.unescape(t) for t in re.findall(r'<w:t\b[^>]*>([^<]*)</w:t>', vis)))
back = cs.Reader(cs.Docx(B + '/many_Word.docx'))
print('  read back: %d Word citations, %d references, pages %s' % (
    len(back.cites), sum(len(c.items) for c in back.cites),
    [it.locator for c in back.cites for it in c.items if it.locator]))

# ================================================================ 4. EndNote and Mendeley Cite citations
print('== 4. EndNote and Mendeley Cite citations')


def st(t):
    return '<style face="normal" font="default" size="100%%">%s</style>' % html.escape(t)


def en_cite(rec, author, year, title, attrs=''):
    return ('<Cite%s><Author>%s</Author><Year>%s</Year><RecNum>%d</RecNum><record><rec-number>%d</rec-number>'
            '<foreign-keys><key app="EN" db-id="tdb">%d</key></foreign-keys><ref-type name="Journal Article">17'
            '</ref-type><contributors><authors><author>%s</author></authors></contributors><titles><title>%s</title>'
            '<secondary-title>%s</secondary-title></titles><dates><year>%s</year></dates></record></Cite>') % (
        attrs, author.split(',')[0], year, rec, rec, rec, st(author), st(title), st('Pencil Letters'), st(year))


def en_field(cites, display):
    xml = '<EndNote>%s<DisplayText>%s</DisplayText></EndNote>' % (''.join(cites), html.escape(display))
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE %s'
            '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t xml:space="preserve">%s'
            '</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>') % (html.escape(xml, quote=False), display)


make_docx(B + '/en.docx', [
    en_field([en_cite(1, 'Kim, Young', '2018', 'Paper clips'), en_cite(2, 'Lee, Min', '2019', 'Buttons', ' Hidden="1"')],
             '(Kim, 2018)'),
    en_field([en_cite(3, 'Novik, Ivan', '2017', 'Pencil boxes', ' AuthorYear="1"')], 'Novik (2017)'),
    en_field([en_cite(1, 'Kim, Young', '2018', 'Paper clips', ' ExcludeYear="1"')], '(Kim)')])
for flags in ((), ('--no-uncited',)):
    code, out = run('to-word', 'en.docx', '--out', 'en_Word%s.docx' % len(flags), *flags)
    show('to-word en.docx %s' % ' '.join(flags), code, out, keep=('Written', 'Note: 1', 'Note: citation', 'Stopped'))
    doc, src = word_parts(B + '/en_Word%s.docx' % len(flags))
    print('  fields:', fields(doc), '| sources:', re.findall(r'<b:Title>([^<]+)<', src))
    vis = re.sub(r'<w:instrText\b.*?</w:instrText>', '', doc, flags=re.S)
    print('  text:', ' | '.join(html.unescape(t) for t in re.findall(r'<w:t\b[^>]*>([^<]*)</w:t>', vis)))
M = {'type': 'article-journal', 'title': 'Mendeley probe', 'author': [{'family': 'Rivera', 'given': 'Ana'}],
     'container-title': 'Probe Letters', 'container-title-short': '', 'issued': {'date-parts': [[2022]]}}
make_docx(B + '/mc.docx', [mc_field('a1', [('11111111-2222-3333-4444-555555555555', M)], '(Rivera, 2022)')])
code, out = run('to-word', 'mc.docx')
show('to-word mc.docx', code, out, keep=('Written', 'Stopped'))
doc, src = word_parts(B + '/mc_Word.docx')
print('  fields:', fields(doc), '| Mendeley content controls left:', doc.count('MENDELEY_CITATION'))
code, out = run('to-word', 'mc_Word.docx')
show('to-word on its own output', code, out, keep=('Stopped',))

# ================================================================ 5. a document with a source list already
print('== 5. a document with a source list already')
SRC = ('<b:Sources SelectedStyle="\\IEEE2006OfficeOnline.xsl" StyleName="IEEE" Version="2006" '
       'xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" '
       'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"><b:Source><b:Tag>Smi20</b:Tag>'
       '<b:SourceType>JournalArticle</b:SourceType><b:Author><b:Author><b:NameList><b:Person><b:Last>Smith</b:Last>'
       '<b:First>Jane</b:First></b:Person></b:NameList></b:Author></b:Author><b:Title>Ribbon tying by Example'
       '</b:Title><b:JournalName>Pencil Letters</b:JournalName><b:Year>2020</b:Year></b:Source></b:Sources>')
word_cite = ('<w:sdt><w:sdtPr><w:id w:val="101"/><w:citation/></w:sdtPr><w:sdtContent><w:r><w:fldChar '
             'w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> CITATION Smi20 \\l 1033 '
             '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>[1]</w:t></w:r><w:r>'
             '<w:fldChar w:fldCharType="end"/></w:r></w:sdtContent></w:sdt>')
make_docx(B + '/mixed.docx', [word_cite, zfield([(1, dict(A, _uri=U + 'A0000001'), None), (2, dict(K, _uri=U + 'K0000001'), None)],
                                                display='[1], [2]')])
with zipfile.ZipFile(B + '/mixed.docx', 'a') as z:
    z.writestr('customXml/item1.xml', SRC.encode('utf-16'))
code, out = run('to-word', 'mixed.docx')
show('to-word mixed.docx', code, out, keep=('Written', 'Note: 1 ref', 'Note: the doc', 'Stopped'))
doc, src = word_parts(B + '/mixed_Word.docx')
print('  fields:', fields(doc))
print('  source list:', re.match(r'<b:Sources[^>]*>', src).group(0)[:70], '| sources:', re.findall(r'<b:Tag>([^<]+)<', src))

# ================================================================ 6. uncited sources of a Word document
print('== 6. the uncited sources in a Word document\'s source list')
WSRC = ('<b:Sources SelectedStyle="\\APASixthEditionOfficeOnline.xsl" StyleName="APA" Version="6" '
        'xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" '
        'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography">' + ''.join(
            '<b:Source><b:Tag>%s</b:Tag><b:SourceType>Book</b:SourceType><b:Author><b:Author><b:NameList><b:Person>'
            '<b:Last>%s</b:Last><b:First>Ann</b:First></b:Person></b:NameList></b:Author></b:Author><b:Title>%s'
            '</b:Title><b:Year>%s</b:Year><b:Publisher>Probe Press</b:Publisher></b:Source>' % t for t in (
                ('Cit20', 'Cited', 'A cited book', '2020'), ('Unc19', 'Uncited', 'An uncited book', '2019'),
                ('Unl18', 'Unlisted', 'Another uncited book', '2018'))) + '</b:Sources>')
wcite = word_cite.replace('Smi20 \\l 1033', 'Cit20 \\l 1033').replace('[1]', '(Cited, 2020)')
wbib = ('<w:sdt><w:sdtPr><w:id w:val="300"/><w:docPartObj><w:docPartGallery w:val="Bibliographies"/><w:docPartUnique/>'
        '</w:docPartObj></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="301"/><w:bibliography/></w:sdtPr>'
        '<w:sdtContent><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> '
        'BIBLIOGRAPHY </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Cited, A. (2020). '
        'A cited book.</w:t></w:r></w:p><w:p><w:r><w:t>Uncited, A. (2019). An uncited book.</w:t></w:r><w:r><w:fldChar '
        'w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt></w:sdtContent></w:sdt>')
make_docx(B + '/wun.docx', [wcite], extra_body=wbib)
with zipfile.ZipFile(B + '/wun.docx', 'a') as z:
    z.writestr('customXml/item1.xml', WSRC)
for mode in ('to-zotero', 'to-endnote', 'to-mendeley'):
    r = cs.quick_look(B + '/wun.docx', mode)
    print('  window, %s: %s uncited | %s' % (mode, r['uncited'], r['summary'][:80]))
print('  window, to-word on zall.docx:', cs.quick_look(B + '/zall.docx', 'to-word')['summary'][:70],
      '| on en.docx: uncited', cs.quick_look(B + '/en.docx', 'to-word')['uncited'])
# Zotero: linked through a library export, the uncited sources are uncited items of the Zotero bibliography
lib = [{'id': 'http://zotero.org/users/42/items/WUNC0001', 'type': 'book', 'title': 'An uncited book',
        'author': [{'family': 'Uncited', 'given': 'Ann'}], 'issued': {'date-parts': [[2019]]}},
       {'id': 'http://zotero.org/users/42/items/WCIT0001', 'type': 'book', 'title': 'A cited book',
        'author': [{'family': 'Cited', 'given': 'Ann'}], 'issued': {'date-parts': [[2020]]}}]
json.dump(lib, open(B + '/zlib.json', 'w', encoding='utf-8'))
code, out = run('to-zotero', 'wun.docx', 'zlib.json')
show('to-zotero wun.docx zlib.json', code, out, keep=('Linked', '  2 sources', 'Note: 1 unc', 'Written', 'Stopped'))
x = zipfile.ZipFile(B + '/wun_Zotero.docx').read('word/document.xml').decode('utf-8')
m = re.search(r'ADDIN ZOTERO_BIBL (\{.*?\}) CSL_BIBLIOGRAPHY', html.unescape(x))
print('  Zotero bibliography, uncited:', json.loads(m.group(1))['uncited'] if m else None)
imp = json.load(open(B + '/wun_Zotero_import.json', encoding='utf-8'))
print('  import file:', [d['title'] for d in imp])
code, out = run('to-zotero', 'wun.docx', 'zlib.json', '--no-uncited', '--out', 'wun_Zotero_none.docx')
x = zipfile.ZipFile(B + '/wun_Zotero_none.docx').read('word/document.xml').decode('utf-8')
m = re.search(r'ADDIN ZOTERO_BIBL (\{.*?\}) CSL_BIBLIOGRAPHY', html.unescape(x))
print('  --no-uncited: exit %d | uncited: %s | %s' % (code, json.loads(m.group(1))['uncited'] if m else None,
                                                     [l.strip()[:60] for l in out.splitlines() if 'cited' in l][:2]))
# EndNote: citations shown only in the bibliography, where the old bibliography was
code, out = run('to-endnote', 'wun.docx')
show('to-endnote wun.docx (first run)', code, out, keep=('Written', '  2 sources'))
endnote_export(B + '/wun_EndNote_import.xml', B + '/wun_lib.xml', first=800)
code, out = run('to-endnote', 'wun.docx', 'wun_lib.xml')
show('to-endnote wun.docx wun_lib.xml', code, out, keep=('Written', 'Note: 2 unc', 'All match', 'Stopped'))
x = zipfile.ZipFile(B + '/wun_EndNote.docx').read('word/document.xml').decode('utf-8')
print('  temporary citations:', re.findall(r'\{[^{}<]*#\d+[^{}<]*\}', html.unescape(x)))
code, out = run('to-endnote', 'wun.docx', 'wun_lib.xml', '--record-only', '--out', 'wun_EndNote_rec.docx')
x = zipfile.ZipFile(B + '/wun_EndNote_rec.docx').read('word/document.xml').decode('utf-8')
print('  --record-only:', re.findall(r'\{[^{}<]*#\d+[^{}<]*\}', html.unescape(x)))
# no bibliography: after the last citation
make_docx(B + '/wun2.docx', [wcite])
with zipfile.ZipFile(B + '/wun2.docx', 'a') as z:
    z.writestr('customXml/item1.xml', WSRC)
run('to-endnote', 'wun2.docx')
endnote_export(B + '/wun2_EndNote_import.xml', B + '/wun2_lib.xml', first=850)
code, out = run('to-endnote', 'wun2.docx', 'wun2_lib.xml')
x = zipfile.ZipFile(B + '/wun2_EndNote.docx').read('word/document.xml').decode('utf-8')
print('  no bibliography: exit %d |' % code, re.findall(r'\{[^{}<]*#\d+[^{}<]*\}', html.unescape(x)),
      '| one paragraph:', x.count('<w:p>') == 1)
# Mendeley: only in the import file
code, out = run('to-mendeley', 'wun.docx')
show('to-mendeley wun.docx', code, out, keep=('Note: Mendeley Cite cannot', 'Written: wun_Mendeley_import'))

"""Word's own sources (References > Manage Sources): one source of each of Word's 17 source types, every field of
Word's bibliography format filled in with a value that can be traced, each cited once, converted to Zotero,
EndNote and Mendeley Cite. For each type: the CSL type Citeranto reads, the types written for Zotero, EndNote and
Mendeley, and the fields whose values do not arrive in the import file of each (a value kept in a note or in
Extra counts as arriving). Last, the same file through Word's own citations again (to-word on a Zotero copy of
it), which shows what a round trip Word > Zotero > Word keeps.
The format is published (ECMA-376 Part 1, Bibliography); made-up references."""
import os, re, sys, json, html, shutil, subprocess, zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx
import citeranto as cs
from xml.etree import ElementTree as ET

B = os.path.join(WORK, 'wordtypes')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)


def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL] + list(a), capture_output=True, text=True,
                       encoding='utf-8', errors='replace', cwd=B)
    return r.returncode, hide_work(r.stdout + r.stderr)


TYPES = ['ArticleInAPeriodical', 'Art', 'Book', 'BookSection', 'Case', 'ConferenceProceedings',
         'DocumentFromInternetSite', 'ElectronicSource', 'Film', 'InternetSite', 'Interview', 'JournalArticle',
         'Misc', 'Patent', 'Performance', 'Report', 'SoundRecording']
# the text fields of Word's format (ECMA-376 Part 1, 22.6.2), each with a value that names it
TEXT = ['AbbreviatedCaseNumber', 'AlbumTitle', 'BookTitle', 'Broadcaster', 'BroadcastTitle', 'CaseNumber', 'City',
        'Comments', 'ConferenceName', 'CountryRegion', 'Court', 'Department', 'Distributor', 'Institution',
        'InternetSiteTitle', 'JournalName', 'Medium', 'PatentNumber', 'PeriodicalTitle', 'ProductionCompany',
        'PublicationTitle', 'Publisher', 'RecordingNumber', 'Reporter', 'ShortTitle', 'StateProvince', 'Station',
        'Theater', 'ThesisType', 'Type', 'Version']
NUMBERS = {'Volume': '112', 'Issue': '13', 'Pages': '145-167', 'NumberVolumes': '14', 'Edition': '12',
           'ChapterNumber': '17'}
ROLES = ['Artist', 'Author', 'BookAuthor', 'Compiler', 'Composer', 'Conductor', 'Counsel', 'Director', 'Editor',
         'Interviewee', 'Interviewer', 'Inventor', 'Performer', 'ProducerName', 'Translator', 'Writer']


def value(field, t):
    # a Report's ThesisType with "thesis" in it would make it a thesis: its value does not say ThesisType
    return 'W%s %s' % ('KindOfReport' if field == 'ThesisType' else field, t)


def source(i, t):
    x = ['<b:Source><b:Tag>W%02d</b:Tag><b:SourceType>%s</b:SourceType><b:LCID>1031</b:LCID>' % (i, t),
         '<b:Author>%s</b:Author>' % ''.join(
             '<b:%s><b:NameList><b:Person><b:Last>Fam%s%s</b:Last><b:First>Ann</b:First></b:Person></b:NameList>'
             '</b:%s>' % (r, r, t, r) for r in ROLES),
         '<b:Title>Word %s</b:Title>' % t, '<b:Year>2021</b:Year><b:Month>May</b:Month><b:Day>17</b:Day>',
         '<b:YearAccessed>2026</b:YearAccessed><b:MonthAccessed>January</b:MonthAccessed>'
         '<b:DayAccessed>9</b:DayAccessed>',
         '<b:StandardNumber>%s</b:StandardNumber>' % ('1234-5679' if t in ('JournalArticle', 'ArticleInAPeriodical')
                                                     else '978-0-00-000000-2'),
         '<b:URL>https://example.org/w/%s</b:URL><b:DOI>10.5555/w.%s</b:DOI>' % (t, t.lower())]
    x += ['<b:%s>%s</b:%s>' % (k, html.escape(value(k, t)), k) for k in TEXT]
    x += ['<b:%s>%s</b:%s>' % (k, v, k) for k, v in NUMBERS.items()]
    return ''.join(x) + '</b:Source>'


SRC = ('<b:Sources SelectedStyle="\\APASixthEditionOfficeOnline.xsl" StyleName="APA" Version="6" '
       'xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" '
       'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography">%s</b:Sources>'
       % ''.join(source(i, t) for i, t in enumerate(TYPES)))


def cite(i):
    return ('<w:sdt><w:sdtPr><w:id w:val="%d"/><w:citation/></w:sdtPr><w:sdtContent><w:r><w:fldChar '
            'w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> CITATION W%02d \\l 1033 '
            '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(Fam, 2021)</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:sdtContent></w:sdt>') % (200 + i, i)


make_docx(B + '/w.docx', [cite(i) for i in range(len(TYPES))])
with zipfile.ZipFile(B + '/w.docx', 'a') as z:
    z.writestr('customXml/item1.xml', SRC)


def key(title):
    m = re.search(r'Word (\w+)', cs.plain(title or ''))
    return m.group(1) if m else cs.plain(title or '')


def missing(t, text):
    """The fields of Word source t whose values the text (a converted reference, as one string) lacks."""
    low = cs.fold(text)
    out = [k for k in TEXT if cs.fold(value(k, t)) not in low]
    out += [k for k, v in NUMBERS.items() if v not in text and v.replace('-', '\u2013') not in text]
    out += [r for r in ROLES if ('fam%s%s' % (r, t)).lower() not in low]
    for k, v in (('StandardNumber', '1234-5679' if t in ('JournalArticle', 'ArticleInAPeriodical') else
                  '978-0-00-000000-2'), ('URL', 'example.org/w/' + t), ('DOI', '10.5555/w.' + t.lower()),
                 ('Year', '2021'), ('YearAccessed', '2026')):
        if v.lower() not in text.lower():
            out.append(k)
    return out


def csl_text(d):
    """A CSL item as text, its dates written out, for missing()."""
    d = dict(d)
    for k in ('issued', 'accessed'):
        if isinstance(d.get(k), dict):
            y, m, dd, lit = cs.csl_date(d[k])
            d[k] = '%s-%s-%s' % (y, m, dd) if y else lit
    return json.dumps(d, ensure_ascii=False)


def dates_ok(d):
    got = []
    for k, want in (('issued', (2021, 5, 17)), ('accessed', (2026, 1, 9))):
        y, m, dd, _ = cs.csl_date(d.get(k) or {})
        if (y, m, dd) != want:
            got.append('%s %s' % (k, '-'.join(str(x) for x in (y, m, dd) if x) or '-'))
    return got


def records(path):
    return {key(''.join(r.find('titles/title').itertext())): r for r in ET.parse(path).getroot().iter('record')}


print('== Word source types, every field: what Citeranto reads, and what each import file holds')
code, out = run('inspect', 'w.docx')
print('inspect: exit', code, '|', ' | '.join(l.strip() for l in out.splitlines() if 'citations (' in l))
csl = {}
for c in cs.Reader(cs.Docx(B + '/w.docx')).cites:
    for it in c.items:
        csl[key(it.work.csl.get('title'))] = it.work.csl
code, out = run('to-zotero', 'w.docx')
print('to-zotero: exit', code, '|', ' | '.join(l.strip()[:120] for l in out.splitlines() if l.startswith('Written')))
zimp = {key(d.get('title')): d for d in json.load(open(B + '/w_Zotero_import.json', encoding='utf-8'))}
code, out = run('to-endnote', 'w.docx')
print('to-endnote: exit', code, '|', ' | '.join(l.strip()[:120] for l in out.splitlines() if l.startswith('Written')))
erec = records(B + '/w_EndNote_import.xml')
code, out = run('to-mendeley', 'w.docx')
print('to-mendeley: exit', code, '|', ' | '.join(l.strip()[:120] for l in out.splitlines() if l.startswith('Written')))
mrec = records(B + '/w_Mendeley_import.xml')
for t in TYPES:
    d, z, e, m = csl.get(t, {}), zimp.get(t, {}), erec.get(t), mrec.get(t)
    zt = cs.zotero_import_type(z) if z else None
    mz = re.search(r'^type: (\S+)$', z.get('note') or '', re.M)
    print('%s: CSL %s | Zotero %s%s | EndNote %s | Mendeley %s' % (
        t, d.get('type'), zt, ' (then %s)' % mz.group(1) if mz else '',
        e.find('ref-type').get('name') if e is not None else None, m.find('ref-type').get('name') if m is not None
        else None))
    for name, text in (('read', csl_text(d)), ('Zotero file', csl_text(z)),
                       ('EndNote file', ET.tostring(e, encoding='unicode') if e is not None else ''),
                       ('Mendeley file', ET.tostring(m, encoding='unicode') if m is not None else '')):
        lost = missing(t, html.unescape(text))
        if lost:
            print('   %-14s not there: %s' % (name, ', '.join(lost)))
    wrong = dates_ok(d)
    if wrong:
        print('   %-14s dates: %s' % ('read', '; '.join(wrong)))

print('== the same file through Zotero and back to Word\'s own citations')
# the Zotero copy without the source list it still holds (else to-word reuses those sources)
with zipfile.ZipFile(B + '/w_Zotero.docx') as zin, zipfile.ZipFile(B + '/wz.docx', 'w', zipfile.ZIP_DEFLATED) as zo:
    for n in zin.namelist():
        if not n.startswith('customXml/'):
            zo.writestr(n, zin.read(n))
code, out = run('to-word', 'wz.docx')
print('to-word wz.docx: exit', code, '|', ' | '.join(l.strip()[:150] for l in out.splitlines()
                                                   if l.startswith(('Written', 'Stopped'))))
back = {}
with zipfile.ZipFile(B + '/wz_Word.docx') as z:
    for n in z.namelist():
        if re.match(r'customXml/item\d+\.xml$', n):
            for src in re.findall(r'<b:Source>.*?</b:Source>', cs.xml_text_from_bytes(z.read(n)), re.S):
                ti = re.search(r'<b:Title>([^<]*)<', src)
                back[key(html.unescape(ti.group(1)) if ti else '')] = src
for t in TYPES:
    src = back.get(t, '')
    ty = re.search(r'<b:SourceType>(\w+)<', src)
    lost = missing(t, html.unescape(src))
    print('%-24s back as %-24s not there: %s' % (t, ty.group(1) if ty else None, ', '.join(lost) or '-'))

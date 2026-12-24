"""EndNote -> Zotero for many reference types (legal ones included): what lands where, the Zotero import
file, the keyword (tag) script, and the way back to EndNote."""
import os, re, sys, shutil, json, html, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx
import citeranto as cs
from xml.etree import ElementTree as ET

B = os.path.join(WORK, 'reverse')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)
EN_NUM = dict(cs.EN_TYPE_NUM, **{'Interview': 63, 'Podcast': 64, 'Television Episode': 66})


def st(x):
    return '<style face="normal" font="default" size="100%%">%s</style>' % html.escape(x, quote=False)


def record(n, typ, title, roles=None, titles=None, year='', date='', keywords=(), notes='', research='', **fields):
    roles, titles = roles or {}, titles or {}
    out = ['<record><database name="My.enl" path="My.enl">My.enl</database><source-app name="EndNote" '
           'version="22">EndNote</source-app><rec-number>%d</rec-number><foreign-keys><key app="EN" '
           'db-id="testdb">%d</key></foreign-keys><ref-type name="%s">%d</ref-type>' % (n, n, typ, EN_NUM[typ])]
    if roles:
        out.append('<contributors>%s</contributors>' % ''.join(
            '<%s>%s</%s>' % (r, ''.join('<author>%s</author>' % st(a) for a in names), r) for r, names in roles.items()))
    out.append('<titles><title>%s</title>%s</titles>' % (st(title), ''.join(
        '<%s>%s</%s>' % (k, st(x), k) for k, x in titles.items())))
    for k, x in fields.items():
        k = k.replace('_', '-')
        out.append('<%s>%s</%s>' % (k, st(x), k))
    if keywords:
        out.append('<keywords>%s</keywords>' % ''.join('<keyword>%s</keyword>' % st(k) for k in keywords))
    if year or date:
        out.append('<dates>%s%s</dates>' % ('<year>%s</year>' % st(year) if year else '',
                                             '<pub-dates><date>%s</date></pub-dates>' % st(date) if date else ''))
    if notes:
        out.append('<notes>%s</notes>' % st(notes).replace('\n', '&#xD;'))
    if research:
        out.append('<research-notes>%s</research-notes>' % st(research).replace('\n', '&#xD;'))
    out.append('</record>')
    return ''.join(out)


R = [
    record(1, 'Case', 'Brown v. Example Board', year='1990', date='April 3', keywords=['red', 'blue'],
           titles={'secondary-title': 'Example Court Reports', 'short-title': 'Brown'}, publisher='Example Court',
           volume='12', pages='345', number='1', num_vols='E.C.R.', orig_pub='Reheard 1991',
           roles={'subsidiary-authors': ['Counsel, Carl']}, custom1='filed note'),
    record(2, 'Statute', 'Paper Sizes Act', year='1985', date='April 2', titles={'secondary-title': 'Example Code'},
           volume='7', number='99-9999', section='201', edition='12th Assembly', orig_pub='Amended 1995',
           publisher='Example Printing Office'),
    record(3, 'Bill', 'Coloured Pencils Act', year='2001', titles={'secondary-title': 'E.B.',
           'tertiary-title': 'Example Assembly'}, number='1234', edition='12th Assembly',
           roles={'subsidiary-authors': ['Sponsor, Sam B.']}, orig_pub='Referred to committee'),
    record(4, 'Hearing', 'Review of the Paper Office', year='2005', titles={'secondary-title': 'Committee on Stationery',
           'tertiary-title': 'Example Assembly'}, number='12-34', edition='12th Assembly, 1st session', publisher='Example Printing Office',
           pub_location='Exampletown', pages='120', custom2='12'),
    record(5, 'Legal Rule or Regulation', 'General Envelope Regulations', year='2011',
           roles={'secondary-authors': ['Example Paper Agency,']}, titles={'secondary-title': '9', 'alt-title': 'E.C.R.'},
           volume='12', isbn='RULE-2011-0001', section='12.34', orig_pub='Final rule 2012'),
    record(6, 'Patent', 'Method for folding paper with rulers', year='2008', date='May 6',
           roles={'authors': ['Rivera, Ana M.'], 'secondary-authors': ['Example Patent Office,']},
           isbn='EX 1,234,567 B2', number='12/345,678', orig_pub='EX 60/000,001', publisher='Paperworks Inc.',
           pub_location='United States', custom5='EX 1,111,111', custom6='Active', custom4='Smith, Agent'),
    record(7, 'Standard', 'Envelopes and boxes - Names of sizes', year='2010',
           roles={'authors': ['Example Standards Organization,']}, isbn='STD 12345:2010',
           publisher='Example Standards Organization', pub_location='Exampletown', work_type='International Standard'),
    record(8, 'Web Page', 'Online Sticker Index', year='2026', roles={'authors': ['ONSI,']},
           titles={'secondary-title': 'Example Stationers, Exampletown'}, number='October 20', volume='2026',
           keywords=['database', 'stickers']),
    record(9, 'Report', 'Yearly Report of the Paper Office', year='1995', roles={'authors': ['Paper Office,']},
           isbn='YR-1995-12', number='Doc 7', publisher='Example Printing Service',
           titles={'secondary-title': 'Yearly Report Series'}, num_vols='12', work_type='Technical report'),
    record(10, 'Dataset', 'Box Sizes Register', year='2019', roles={'authors': ['Register Team,']},
           publisher='Example Repository', edition='2019-04-05', accession_num='a1b2c3d4', custom3='Table of sizes',
           electronic_resource_num='10.5555/bsr.2019'),
    record(11, 'Thesis', 'Pencil boxes in two sizes', year='2020', roles={'authors': ['Okonkwo, Ann'],
           'tertiary-authors': ['Advisor, Pat']}, titles={'secondary-title': 'Example Department'},
           publisher='Example University', pub_location='Exampletown, EX', work_type='PhD thesis', pages='212',
           volume='PhD'),
    record(12, 'Film or Broadcast', 'Episode 3: Pencils', year='2014', roles={'authors': ['Fischer, D.'],
           'tertiary-authors': ['Producer, Petra']}, titles={'secondary-title': 'On the Desk'}, publisher='Example Channel',
           pages='45 min', work_type='Documentary', custom5='Streaming'),
    record(13, 'Music', 'Song No. 5', year='1901', roles={'authors': ['Muster, Max van'],
           'secondary-authors': ['Beispiel, Eva von']}, titles={'secondary-title': 'The Songs'},
           publisher='Example Records', custom1='CD'),
    record(14, 'Conference Proceedings', 'Boxmaking trials', year='2012', roles={'authors': ['Novik, Ivan']},
           titles={'secondary-title': 'Example Conference on Paper', 'tertiary-title': 'Lecture Notes'},
           custom3='Proceedings of ECP 4', pub_location='Exampletown', custom1='Sampleton', publisher='Example Press',
           pages='21-30'),
    record(15, 'Electronic Article', 'Online first paper', year='2024', date='2025-01-15',
           roles={'authors': ['Doe, Jane']}, titles={'secondary-title': 'Pencils and Ribbons'}, number='3', custom3='PMC123',
           custom7='e1234', isbn='1234-5679'),
    record(16, 'Interview', 'On pencil boxes', year='2021', roles={'authors': ['Moreau, Nina'],
           'secondary-authors': ['Kim, Lee']}, work_type='Video call'),
    record(17, 'Podcast', 'Pencils in colour', year='2022', roles={'authors': ['Host, Hana']},
           titles={'secondary-title': 'Ribbon Talk'}, number='42', section='35 min', work_type='MP3'),
    record(18, 'Journal Article', 'Kept values come back', year='2020', roles={'authors': ['Smith, Jane']},
           titles={'secondary-title': 'Pencils and Ribbons'}, volume='1', pages='1-2', notes='My note\nsecond line',
           research='[citeranto:0123456789ab] Imported by Citeranto.\n' + cs.KEPT_HEAD +
                    '\ntype: article-journal\npublisher: Example Press\ncontributor: Helper || Hal\nlicense: CC BY'),
]
xmls = ['<EndNote><Cite><Author>X</Author><Year>2020</Year><RecNum>%d</RecNum><DisplayText>[%d]</DisplayText>%s</Cite>'
        '</EndNote>' % (i, i, r) for i, r in enumerate(R, 1)]
field = lambda xml, shown: (
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE %s'
    '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>%s</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>') % (html.escape(xml, quote=False), shown)
doc = B + '/en.docx'
make_docx(doc, [field(x, '[%d]' % i) for i, x in enumerate(xmls, 1)])
r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL, 'to-zotero', doc, '--tags'], capture_output=True, text=True, encoding='utf-8', errors='replace', cwd=B)
print('exit', r.returncode)
print(hide_work(r.stdout + r.stderr).strip().replace('<work>/reverse/', ''))

zdoc = cs.Docx(B + '/en_Zotero.docx')
rd = cs.Reader(zdoc)
print('\n--- itemData in the Zotero document')
for c in rd.cites:
    d = {k: x for k, x in c.items[0].work.csl.items() if k not in ('id',)}
    print(json.dumps(d, ensure_ascii=False, sort_keys=True))
print('\n--- Zotero import file (what Zotero keeps: fields + Extra)')
imp = json.load(open(B + '/en_Zotero_import.json', encoding='utf-8'))
for d in imp:
    d = {k: x for k, x in d.items() if k != 'id'}
    if 'note' in d:
        d['note'] = re.sub(r'\[citeranto:[0-9a-f]+\] Imported by Citeranto from en.docx on [0-9-]+', '[marker]', d['note'])
    print(json.dumps(d, ensure_ascii=False, sort_keys=True))
print('\n--- tag script')
js = open(B + '/en_Zotero_tags.js', encoding='utf-8').read()
print(js[:js.index('let tagged')].split('const tags = ')[1].strip()[:900])
print('\n--- and back to EndNote: the import file Citeranto writes from the Zotero document')
r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL, 'to-endnote', B + '/en_Zotero.docx'], capture_output=True, text=True, encoding='utf-8', errors='replace',
                   cwd=B)
print('exit', r.returncode)
back = {cs.el_text(x.find('titles/title')): cs.en_view_from_element(x, keep_abstract=True)
        for x in ET.parse(B + '/en_Zotero_EndNote_import.xml').getroot().iter('record')}
orig = [cs.en_view_from_element(ET.fromstring(x)) for x in R]
skip = {'rec', 'dbid', 'db', 'app', 'marker', 'typenum', 'kept', 'kept_in', 'title_runs', 'research-notes',
        'abstract'}
for o in orig:
    b = back.get(o['title'])
    if b is None:
        print('  MISSING', o['title'])
        continue
    diffs = []
    for k in sorted(set(o) | set(b)):
        if k in skip:
            continue
        x, y = o.get(k), b.get(k)
        if (x or y) and x != y:
            diffs.append('%s: %r -> %r' % (k, x, y))
    print('  %-26s %s' % (o['type'], '; '.join(diffs) if diffs else 'same'))

"""The check the window runs as soon as a Word file is chosen (quick_look): what the file holds, whether the
chosen task can run, the likely reason when it cannot, and which task fits instead."""
import os, sys, html, shutil, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import WORK, hide_work
from harness import make_docx, zfield
import citeranto as cs

B = os.path.join(WORK, 'look')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)
S = os.path.join(WORK, 'sources')
if not os.path.isfile(os.path.join(S, 'citavi.docx')):     # made by run_sources.py
    subprocess.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'run_sources.py')],
                   capture_output=True)

ITEM = {'type': 'article-journal', 'title': 'Pencils in colour', 'author': [{'family': 'Smith', 'given': 'Jane'}],
        'issued': {'date-parts': [[2020]]}, 'container-title': 'Box Journal', 'volume': '3', 'page': '1-9',
        '_uri': 'http://zotero.org/users/1/items/AAAA1111'}


def en_field(rec, shown):
    xml = ('<EndNote><Cite><Author>Smith</Author><Year>2020</Year><RecNum>%d</RecNum><DisplayText>%s</DisplayText>'
           '<record><rec-number>%d</rec-number><ref-type name="Journal Article">17</ref-type><contributors><authors>'
           '<author>Smith, Jane</author></authors></contributors><titles><title>Pencils in colour</title>'
           '<secondary-title>Box Journal</secondary-title></titles><dates><year>2020</year></dates></record>'
           '</Cite></EndNote>') % (rec, shown, rec)
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE %s'
            '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>%s</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>') % (html.escape(xml, quote=False), shown)


def text(t):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % html.escape(t)


make_docx(B + '/zotero.docx', [zfield([(1, dict(ITEM), None)], display='(Smith, 2020)')])
make_docx(B + '/endnote.docx', [en_field(12, '(Smith, 2020)')])
make_docx(B + '/mixed.docx', [zfield([(1, dict(ITEM), None)], display='(Smith, 2020)'), en_field(12, '(Smith, 2020)')])
make_docx(B + '/edited.docx', [zfield([(1, dict(ITEM), None)], display='(Smith, 2020)')
                               .replace('<w:t>(Smith, 2020)</w:t>', '<w:t>(Smith et al., 2020, p. 4)</w:t>')])
make_docx(B + '/draft_EndNote.docx', [text('As shown {Smith, 2020 #12}.')])
shutil.copy(B + '/zotero.docx', B + '/draft.docx')        # the original that Convert to EndNote started from
make_docx(B + '/empty.docx', [text('No citations here.')])
with open(B + '/old.docx', 'wb') as f:
    f.write(b'\xd0\xcf\x11\xe0 an old .doc file renamed')

files = [(B, 'zotero.docx'), (B, 'endnote.docx'), (B, 'mixed.docx'), (B, 'edited.docx'), (S, 'word.docx'),
         (S, 'citavi.docx'), (B, 'draft_EndNote.docx'), (S, 'gdocs.docx'), (S, 'plain.docx'), (S, 'static.docx'),
         (B, 'empty.docx'), (B, 'old.docx')]
for folder, name in files:
    print('=' * 12, name)
    for mode in ('to-endnote', 'to-zotero', 'inspect'):
        r = cs.quick_look(os.path.join(folder, name), mode)
        print('%-10s %-4s%s | %s' % (mode, r['level'], ' -> ' + r['suggest'] if r['suggest'] else '',
                                     hide_work(r['summary'])))
    for line in cs.quick_look(os.path.join(folder, name), 'to-zotero')['lines']:
        print('   ' + hide_work(line))

# the file is read into memory, not held open: Word can save it while the window shows it
shutil.copy(B + '/zotero.docx', B + '/held.docx')
shutil.copy(B + '/endnote.docx', B + '/saved.docx')
d = cs.Docx(B + '/held.docx')
os.replace(B + '/saved.docx', B + '/held.docx')                 # what Word does when it saves
print('replaced while open:', os.path.isfile(B + '/held.docx'), '| parts still readable:', bool(d.read(d.main)))

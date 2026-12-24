import os, re, sys, json, html, zipfile, subprocess, shutil, copy
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, en_record, make_xml, zfield
from simulate import endnote_export
import citeranto as cs
T = TOOL
B = os.path.join(WORK, 'opts'); shutil.rmtree(B, ignore_errors=True); os.makedirs(B)
def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', T] + list(a), capture_output=True, text=True, encoding='utf-8', errors='replace')
    return r.returncode, hide_work(r.stdout + r.stderr)
def temps(p):
    return re.findall(r'\{[^{}]*#\d+[^{}]*\}', html.unescape(zipfile.ZipFile(p).read('word/document.xml').decode()))
def show(title, code, out, keep=('Found', 'Stopped', 'Note', 'Several', 'Record #', 'Not in', '   ', 'Written', 'Linked', 'differ')):
    print('==', title, '| exit', code)
    for l in out.splitlines():
        if any(k in l for k in keep): print('   ', l.strip()[:150])
U = lambda k: 'http://zotero.org/users/1/items/' + k
A = {'type': 'article-journal', 'title': 'Pencils in boxes', 'author': [{'family': 'Smith', 'given': 'Jane'}], 'issued': {'date-parts': [[2020]]},
     'container-title': 'Box Making', 'DOI': '10.1000/a', '_uri': U('AAAAAAAA')}
bib = ('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY </w:instrText></w:r>'
       '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Smith, J. (2020). Pencils in boxes.</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
make_docx(B + '/a.docx', [zfield([(1, copy.deepcopy(A), {'locator': '5'})])], extra_body=bib)
make_xml(B + '/lib.xml', [en_record(11, 'Journal Article', 'Pencils in boxes', ['Smith, Jane'], '2020', 'Box Making', '10.1000/a')])
c, o = run('to-endnote', B + '/a.docx', B + '/lib.xml', '--record-only', '--place-bibliography', '--out', B + '/ro.docx'); show('record-only + place-bibliography', c, o)
x = zipfile.ZipFile(B + '/ro.docx').read('word/document.xml').decode()
print('   temp:', temps(B + '/ro.docx'), '| EN.REFLIST:', x.count('EN.REFLIST'), '| old bib text:', 'Pencils in boxes.' in x, '| ZOTERO:', x.count('ZOTERO'))
make_xml(B + '/lib2.xml', [en_record(11, 'Journal Article', 'Pencils in boxes', ['Smith, J.'], '2021', 'Box Mak.', '10.1000/a')])
n0 = len(os.listdir(B)); c, o = run('to-endnote', B + '/a.docx', B + '/lib2.xml', '--strict'); show('strict', c, o); print('    files written:', len(os.listdir(B)) - n0)
# duplicates by DOI -> lowest record number
make_xml(B + '/dup.xml', [en_record(31, 'Journal Article', 'Pencils in boxes', ['Smith, Jane'], '2020', 'Box Making', '10.1000/a'),
                          en_record(17, 'Journal Article', 'Pencils in boxes', ['Smith, Jane'], '2020', 'Box Making', '10.1000/a')])
c, o = run('to-endnote', B + '/a.docx', B + '/dup.xml'); show('duplicates', c, o); print('   ', temps(B + '/a_EndNote.docx'))
# generic titles
G = lambda fam, k: {'type': 'article-journal', 'title': 'Introduction', 'author': [{'family': fam, 'given': 'X'}], 'issued': {'date-parts': [[2020]]}, '_uri': U(k)}
make_docx(B + '/g1.docx', [zfield([(1, G('Lee', 'LEELEELE'), None)])])
make_xml(B + '/g1.xml', [en_record(40, 'Journal Article', 'Introduction', ['Smith, Jane'], '2020')])
c, o = run('to-endnote', B + '/g1.docx', B + '/g1.xml', '--check'); show('short title, other first author, single record', c, o)
make_xml(B + '/g2.xml', [en_record(40, 'Journal Article', 'Introduction', ['Smith, Jane'], '2020'), en_record(41, 'Journal Article', 'Introduction', ['Brown, Al'], '2020')])
c, o = run('to-endnote', B + '/g1.docx', B + '/g2.xml', '--check'); show('short title, two other records', c, o)
make_docx(B + '/g3.docx', [zfield([(1, G('Lee', 'LEELEELE'), None)]), zfield([(2, G('Smith', 'SMITHSMI'), None)])])
c, o = run('to-endnote', B + '/g3.docx', B + '/g1.xml', '--check'); show('two references, one record', c, o)
# mixed: Zotero + Mendeley Desktop + EndNote in one document
md = {'citationItems': [{'id': 'ITEM-1', 'uris': ['http://www.mendeley.com/documents/?uuid=1111'], 'itemData': {'id': 'ITEM-1', 'type': 'article-journal', 'title': 'Buttons in boxes',
      'author': [{'family': 'Kim', 'given': 'Y'}], 'issued': {'date-parts': [['2018']]}}}], 'properties': {'noteIndex': 0}, 'schema': 'x'}
mfield = zfield([], instr_prefix='ADDIN CSL_CITATION ' + json.dumps(md) + ' X', display='(Kim 2018)').replace(html.escape('{"citationID": "abc"', quote=False), 'IGNORED', 1)
mfield = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">ADDIN CSL_CITATION %s</w:instrText></w:r>'
          '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(Kim 2018)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>') % html.escape(json.dumps(md), quote=False)
rec = en_record(11, 'Journal Article', 'Pencils in boxes', ['Smith, Jane'], '2020', 'Box Making', '10.1000/a')
enfield = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE %s</w:instrText></w:r>'
           '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(Smith 2020)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>') % html.escape(
           '<EndNote><Cite><Author>Smith</Author><Year>2020</Year><RecNum>11</RecNum><DisplayText>(Smith 2020)</DisplayText>%s</Cite></EndNote>' % rec, quote=False)
make_docx(B + '/mix.docx', [zfield([(1, copy.deepcopy(A), None)]), mfield, enfield])
c, o = run('inspect', B + '/mix.docx'); print('== inspect mixed'); print('   ', o.splitlines()[2])
for f in os.listdir(B):
    if f.startswith('mix_EndNote'): os.remove(os.path.join(B, f))
c, o = run('to-endnote', B + '/mix.docx'); show('mixed, first step', c, o)
DB = 'testdbid0000000000000000000000000001'
endnote_export(B + '/mix_EndNote_import.xml', B + '/mixlib.xml', first=200, extra=[rec.replace('abc123', DB)])
endnote_export(B + '/mix_EndNote_import.xml', B + '/mixlib57.xml', first=200, extra=[rec.replace('abc123', DB).replace('<rec-number>11<', '<rec-number>57<').replace('>11</key>', '>57</key>')])
c, o = run('to-endnote', B + '/mix.docx', B + '/mixlib57.xml', '--check'); show('mixed, library numbers differ', c, o)
c, o = run('to-endnote', B + '/mix.docx', B + '/mixlib.xml'); show('mixed -> EndNote', c, o); print('   ', temps(B + '/mix_EndNote.docx'), '| EN.CITE kept:', zipfile.ZipFile(B + '/mix_EndNote.docx').read('word/document.xml').decode().count('EN.CITE'))
c, o = run('to-zotero', B + '/mix.docx'); show('mixed -> Zotero', c, o)
rd = cs.Reader(cs.Docx(B + '/mix_Zotero.docx')); print('   ', [(c.source, [it.work.uris for it in c.items]) for c in rd.cites])
# citation keys in a Zotero export
item = json.load(open(B + '/mix_Zotero_import.json', encoding='utf-8'))
for d in item: d['id'] = 'key' + d['id'][-4:]
json.dump(item, open(B + '/keys.json', 'w'))
c, o = run('to-zotero', B + '/mix.docx', B + '/keys.json', '--check'); show('citation keys', c, o)

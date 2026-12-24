import os, re, sys, json, html, subprocess, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, en_record
import citeranto as cs
T = TOOL
B = os.path.join(WORK, 'forms'); shutil.rmtree(B, ignore_errors=True); os.makedirs(B)
def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', T] + list(a), capture_output=True, text=True, encoding='utf-8', errors='replace')
    return r.returncode, hide_work(r.stdout + r.stderr)
r1 = en_record(11, 'Journal Article', 'Pencils in boxes', ['Smith, Jane'], '2020', 'Box Making', '10.1000/a')
r2 = en_record(12, 'Journal Article', 'Buttons in boxes', ['Kim, Young'], '2018', 'Box Sizes', '10.1000/b')
def cite(rec, **attrs):
    return ('<Cite%s><Author>X</Author><Year>2020</Year><RecNum>%s</RecNum><DisplayText>X</DisplayText>%s</Cite>'
            % (''.join(' %s="%s"' % kv for kv in attrs.items()), re.search(r'<rec-number>(\d+)', rec).group(1), rec))
def field(cites, shown, rpr=''):
    xml = '<EndNote>%s</EndNote>' % ''.join(cites)
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE %s</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>%s<w:t>%s</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>') % (
            html.escape(xml, quote=False), rpr, shown)
reflist = ('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.REFLIST </w:instrText></w:r>'
           '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Kim Y (2018) Buttons. Smith J (2020) Pencils.</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
make_docx(B + '/f.docx', [field([cite(r1, AuthorYear='1')], 'Smith (2020)', '<w:rPr><w:b/></w:rPr>'),
                          field([cite(r2, Hidden='1')], ''),
                          field([cite(r1), cite(r2, Hidden='1')], '(Smith 2020)')], extra_body=reflist)
zot = [{'id': 'http://zotero.org/users/9/items/SMITH001', 'type': 'article-journal', 'title': 'Pencils in boxes', 'author': [{'family': 'Smith', 'given': 'Jane'}],
        'issued': {'date-parts': [[2020]]}, 'container-title': 'Box Making', 'DOI': '10.1000/a'},
       {'id': 'http://zotero.org/users/9/items/KIM00001', 'type': 'article-journal', 'title': 'Buttons in boxes', 'author': [{'family': 'Kim', 'given': 'Young'}],
        'issued': {'date-parts': [[2018]]}, 'container-title': 'Box Sizes', 'DOI': '10.1000/b'}]
json.dump(zot, open(B + '/zot.json', 'w'))
for lib in ([], [B + '/zot.json']):
    c, o = run('to-zotero', B + '/f.docx', *lib, '--out', B + '/out%d.docx' % len(lib))
    print('== library' if lib else '== no library', '| exit', c)
    print('\n'.join('   ' + l.strip()[:160] for l in o.splitlines() if 'Note' in l or 'Linked' in l or 'agree' in l))
    d = cs.Docx(B + '/out%d.docx' % len(lib)); rd = cs.Reader(d); x = d.read(d.main)
    for cc in rd.cites:
        print('   citation', cc.n, [(it.work.uris[0][-8:], 'author-only' if it.author_only else '', 'suppress' if it.suppress_author else '') for it in cc.items])
    print('   shown:', [cs.visible_text(m) for m in re.findall(r'<w:p>.*?</w:p>', x, re.S)][:3])
    print('   bold runs:', x.count('<w:b/>'), '| uncited:', [b.data.get('uncited') for b in rd.bibs])

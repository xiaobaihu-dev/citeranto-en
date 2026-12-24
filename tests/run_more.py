import os, re, sys, shutil, json, html, zipfile, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import zfield, make_docx, en_record, make_xml, NS
T = TOOL
B = os.path.join(WORK, 'more')
shutil.rmtree(B, ignore_errors=True); os.makedirs(B)
A = lambda i: '10.1000/%s' % i
def art(title, fam, giv, year, doi=None, **kw):
    d = {'type': 'article-journal', 'title': title, 'author': [{'family': fam, 'given': giv}],
         'issued': {'date-parts': [[year]]}, 'container-title': 'Pencils and Ribbons'}
    if doi: d['DOI'] = doi
    d.update(kw); return d
def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', T] + list(a), capture_output=True, text=True, encoding='utf-8', errors='replace')
    return r.returncode, hide_work(r.stdout + r.stderr)
def show(name, code, out, keep=('Stopped', 'Note', 'Written', 'Found', 'differ', 'Problem', '      ')):
    print('=' * 8, name, '| exit', code)
    for l in out.splitlines():
        if l.strip().startswith(keep) or l.startswith(keep):
            print('  ' + l.strip()[:200])
def temps(path, part='word/document.xml'):
    x = zipfile.ZipFile(path).read(part).decode()
    return re.findall(r'\{[^{}]*#\d+[^{}]*\}', html.unescape(x))
REC = en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a'))
CIT = lambda **e: zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a'), _uri='http://zotero.org/users/1/items/AAAAAAAA'), e or None)])

# 14 All Caps damage
d = B + '/14'; os.makedirs(d)
j = {"CITATIONID": "ABC", "PROPERTIES": {"NOTEINDEX": 0}, "CITATIONITEMS": [{"ID": 1, "URIS": ["HTTP://ZOTERO.ORG/USERS/1/ITEMS/AAAA"], "ITEMDATA": {"TITLE": "PENCILS"}}]}
run_xml = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">%s</w:instrText></w:r>'
           '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>') % html.escape('ADDIN ZOTERO_ITEM CSL_CITATION ' + json.dumps(j), quote=False)
make_docx(d + '/a.docx', [run_xml]); make_xml(d + '/x.xml', [REC])
show('14_all_caps', *run('to-endnote', d + '/a.docx', d + '/x.xml'))

# 15 uncited / hand-edited bibliography entries
d = B + '/15'; os.makedirs(d)
bibl = {'uncited': [['http://zotero.org/users/1/items/UNCITED1']], 'omitted': [], 'custom': [[['http://zotero.org/users/1/items/AAAAAAAA'], 'edited']]}
bib = ('<w:p><w:pPr><w:pStyle w:val="Bibliography"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">%s</w:instrText></w:r>'
       '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1. Smith J. Pencils.</w:t></w:r></w:p>'
       '<w:p><w:r><w:t>2. Uncited paper.</w:t></w:r><w:bookmarkStart w:id="5" w:name="_Ref123"/><w:bookmarkEnd w:id="5"/>'
       '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
       '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr><w:r><w:t>Appendix follows</w:t></w:r></w:p>') % html.escape('ADDIN ZOTERO_BIBL ' + json.dumps(bibl) + ' CSL_BIBLIOGRAPHY', quote=False)
make_docx(d + '/a.docx', [CIT()], extra_body=bib); make_xml(d + '/x.xml', [REC])
code, out = run('to-endnote', d + '/a.docx', d + '/x.xml')
show('15_bibliography_extras', code, out)
x = zipfile.ZipFile(d + '/a_EndNote.docx').read('word/document.xml').decode()
print('  bibliography text left:', 'Uncited paper' in x, '| kept _Ref123 bookmark:', '_Ref123' in x, '| appendix paragraph kept:', 'Appendix follows' in x)

# 16 citation structures: bookmarks + comment inside, text before field in the same run, footnote citation
d = B + '/16'; os.makedirs(d)
c = CIT()
c_bm = c.replace('<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
                 '<w:bookmarkStart w:id="1" w:name="MyMark"/><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:commentRangeStart w:id="3"/>', 1)
c_bm = c_bm.replace('<w:r><w:fldChar w:fldCharType="end"/></w:r>',
                    '<w:r><w:fldChar w:fldCharType="end"/></w:r><w:bookmarkEnd w:id="1"/>', 1)
c_bm += '<w:commentRangeEnd w:id="3"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="3"/></w:r>'
c_txt = c.replace('<w:r><w:fldChar w:fldCharType="begin"/></w:r>', '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Bold before </w:t><w:fldChar w:fldCharType="begin"/></w:r>', 1)
make_docx(d + '/a.docx', [c_bm, c_txt])
# add a footnote with a Zotero citation
z = zipfile.ZipFile(d + '/a.docx'); parts = {n: z.read(n) for n in z.namelist()}; z.close()
foot = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes %s><w:footnote w:id="1"><w:p><w:r><w:t xml:space="preserve">See </w:t></w:r>%s</w:p></w:footnote></w:footnotes>' % (NS, CIT(locator='12')))
parts['word/footnotes.xml'] = foot.encode()
with zipfile.ZipFile(d + '/a.docx', 'w') as z:
    for n, b in parts.items(): z.writestr(n, b)
make_xml(d + '/x.xml', [REC])
code, out = run('to-endnote', d + '/a.docx', d + '/x.xml')
show('16_structures', code, out)
out_doc = d + '/a_EndNote.docx'
x = zipfile.ZipFile(out_doc).read('word/document.xml').decode()
print('  text:', temps(out_doc), '| footnote:', temps(out_doc, 'word/footnotes.xml'))
print('  MyMark kept:', x.count('w:name="MyMark"'), x.count('<w:bookmarkEnd w:id="1"/>'), '| comment kept:', x.count('commentReference'), x.count('commentRangeStart'), x.count('commentRangeEnd'),
      '| bold text kept:', 'Bold before' in x)

# 17 citation in a header -> stop
d = B + '/17'; os.makedirs(d)
make_docx(d + '/a.docx', [CIT()])
z = zipfile.ZipFile(d + '/a.docx'); parts = {n: z.read(n) for n in z.namelist()}; z.close()
parts['word/header1.xml'] = ('<?xml version="1.0" encoding="UTF-8"?><w:hdr %s><w:p>%s</w:p></w:hdr>' % (NS, CIT())).encode()
with zipfile.ZipFile(d + '/a.docx', 'w') as z:
    for n, b in parts.items(): z.writestr(n, b)
make_xml(d + '/x.xml', [REC])
show('17_header', *run('to-endnote', d + '/a.docx', d + '/x.xml'))

# 18 bookmark-mode Zotero document, transfer format, not a docx
d = B + '/18'; os.makedirs(d)
make_docx(d + '/a.docx', ['<w:bookmarkStart w:id="0" w:name="ZOTERO_BREF_abc"/><w:r><w:t>(Smith, 2020)</w:t></w:r><w:bookmarkEnd w:id="0"/>'])
show('18a_bookmarks', *run('to-endnote', d + '/a.docx'))
make_docx(d + '/b.docx', ['<w:r><w:t>ZOTERO_TRANSFER_DOCUMENT</w:t></w:r>'])
show('18b_transfer', *run('to-endnote', d + '/b.docx'))
open(d + '/c.docx', 'wb').write(b'\xd0\xcf\x11\xe0 old word file')
show('18c_doc_file', *run('inspect', d + '/c.docx'))

# 19 track changes setting + braces in text
d = B + '/19'; os.makedirs(d)
make_docx(d + '/a.docx', [CIT(), '<w:r><w:t>Set {x | x &gt; 0}</w:t></w:r>'])
z = zipfile.ZipFile(d + '/a.docx'); parts = {n: z.read(n) for n in z.namelist()}; z.close()
parts['word/settings.xml'] = ('<?xml version="1.0"?><w:settings %s><w:trackRevisions/></w:settings>' % NS).encode()
with zipfile.ZipFile(d + '/a.docx', 'w') as z:
    for n, b in parts.items(): z.writestr(n, b)
make_xml(d + '/x.xml', [REC])
show('19_warnings', *run('to-endnote', d + '/a.docx', d + '/x.xml', '--check'))

# 20 deleted citation kept as tracked change
d = B + '/20'; os.makedirs(d)
dele = CIT().replace('<w:instrText', '<w:delInstrText').replace('</w:instrText>', '</w:delInstrText>')
make_docx(d + '/a.docx', [CIT(), '<w:del w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z">%s</w:del>' % dele])
make_xml(d + '/x.xml', [REC])
show('20_deleted_citation', *run('to-endnote', d + '/a.docx', d + '/x.xml'))

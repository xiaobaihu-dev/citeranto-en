import os, re, sys, shutil, json, html, subprocess, base64
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, en_record
import citeranto as cs
T = TOOL
B = os.path.join(WORK, 'endnote')
shutil.rmtree(B, ignore_errors=True); os.makedirs(B)
def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', T] + list(a), capture_output=True, text=True, encoding='utf-8', errors='replace')
    return r.returncode, hide_work(r.stdout + r.stderr)

r1 = en_record(11, 'Journal Article', 'Ribbon tying by hand in <i>Example</i>', ['Smith, Jane', 'van den Burg, Anna'], '2020',
               'Pencils and Ribbons', '10.1000/a', volume='12', pages='34-56', number='3-4',
               italic=[('normal', 'Ribbon tying by hand in '), ('italic', 'Example')])
r2 = en_record(12, 'Web Page', 'Online Sticker Index', ['ONSI,'], '2023', 'Example Stationers, Exampletown', urls=['https://index.example.org/'])
r3 = en_record(13, 'Book Section', 'Pencil repair', ['Lee, Kim'], '2019', 'Boxmaking handbook', editors=['Novik, Ivan'], pages='1-20')
def cite_xml(recs, attrs=None, pages=None, prefix=None, suffix=None):
    out = ['<EndNote>']
    for i, r in enumerate(recs):
        a = (attrs or [{}] * len(recs))[i] or {}
        out.append('<Cite%s><Author>X</Author><Year>2020</Year><RecNum>%s</RecNum>' % (''.join(' %s="%s"' % kv for kv in a.items()), re.search(r'<rec-number>(\d+)', r).group(1)))
        if pages and pages[i]: out.append('<Pages>%s</Pages>' % pages[i])
        if prefix and prefix[i]: out.append('<Prefix>%s</Prefix>' % prefix[i])
        if suffix and suffix[i]: out.append('<Suffix>%s</Suffix>' % suffix[i])
        out.append('<DisplayText>(X)</DisplayText>%s</Cite>' % r)
    out.append('</EndNote>')
    return ''.join(out)
def inline_field(xml, shown):
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE %s</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>%s</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>') % (html.escape(xml, quote=False), shown)
def data_field(xml, shown):
    b = base64.b64encode(xml.encode('utf-8')).decode()
    fc = '<w:r><w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">%s</w:fldData></w:fldChar></w:r>' % b
    return (fc + '<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText></w:r>' + fc +
            '<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE.DATA </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>%s</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>') % shown
reflist = ('<w:p><w:pPr><w:pStyle w:val="EndNoteBibliography"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.REFLIST </w:instrText></w:r>'
           '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:bookmarkStart w:id="10" w:name="_ENREF_1"/><w:r><w:t>1. Smith J, van den Burg A. Pencils.</w:t></w:r><w:bookmarkEnd w:id="10"/></w:p>'
           '<w:p><w:pPr><w:pStyle w:val="EndNoteBibliography"/></w:pPr><w:r><w:t>2. ONSI.</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
d = B + '/a'; os.makedirs(d)
make_docx(d + '/en.docx', [inline_field(cite_xml([r1], pages=['25'], prefix=['see '], suffix=[', fig. 2']), '1'),
                           data_field(cite_xml([r2, r3], attrs=[{}, {'ExcludeAuth': '1'}]), '2,3'),
                           inline_field(cite_xml([r1]), '1')], extra_body=reflist)
code, out = run('to-zotero', d + '/en.docx')
print('exit', code); print(out)
# read the result back as a Zotero document
doc = cs.Docx(d + '/en_Zotero.docx'); rd = cs.Reader(doc)
for c in rd.cites:
    print(c.n, c.source, [(it.work.csl.get('type'), cs.plain(it.work.csl.get('title'))[:40], it.locator, it.prefix, it.suffix, it.suppress_author, it.work.uris) for it in c.items])
print('bibliographies:', [(b.source, b.data) for b in rd.bibs])
x = doc.read(doc.main)
print('visible text kept:', re.findall(r'<w:t>([^<]*)</w:t>', x)[:4], '| superscript kept:', x.count('vertAlign'))
print('itemData 1:', json.dumps(rd.cites[0].items[0].work.csl, ensure_ascii=False)[:600])
print('itemData 2:', json.dumps(rd.cites[1].items[0].work.csl, ensure_ascii=False)[:400])
print('itemData 3:', json.dumps(rd.cites[1].items[1].work.csl, ensure_ascii=False)[:400])

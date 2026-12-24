import os, re, sys, html, zipfile, subprocess, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, en_record, make_xml, zfield
from simulate import endnote_export
import citeranto as cs
T = TOOL
B = os.path.join(WORK, 'pairs'); shutil.rmtree(B, ignore_errors=True); os.makedirs(B)
def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', T] + list(a), capture_output=True, text=True, encoding='utf-8', errors='replace')
    return r.returncode, hide_work(r.stdout + r.stderr)
def temps(p):
    return re.findall(r'\{[^{}]*#\d+[^{}]*\}', html.unescape(zipfile.ZipFile(p).read('word/document.xml').decode()))
# 1. EndNote doc from run_forms (Author (Year), hidden) -> Zotero (linked) -> back to EndNote
src = os.path.join(WORK, 'forms/out1.docx')     # converted with the Zotero export
shutil.copy(src, B + '/z.docx')
c, o = run('to-endnote', B + '/z.docx'); print('prepare', c)
endnote_export(B + '/z_EndNote_import.xml', B + '/lib.xml', first=300)
c, o = run('to-endnote', B + '/z.docx', B + '/lib.xml'); print('convert', c)
print('\n'.join('   ' + l.strip()[:150] for l in o.splitlines() if 'Note' in l or 'Found' in l))
print('  ', temps(B + '/z_EndNote.docx'))
x = zipfile.ZipFile(B + '/z_EndNote.docx').read('word/document.xml').decode()
print('   paragraphs:', [cs.visible_text(m) for m in re.findall(r'<w:p>.*?</w:p>', x, re.S)])
# 2. pair with a page number, a pair separated by real text (must not merge), and a pair across paragraphs
A = {'type': 'article-journal', 'title': 'Pencils in boxes', 'author': [{'family': 'Smith', 'given': 'Jane'}], 'issued': {'date-parts': [[2020]]}, 'DOI': '10.1000/a', '_uri': 'http://zotero.org/users/9/items/SMITH001'}
f1 = zfield([(1, dict(A), {'author-only': True})], display='Smith')
f2 = zfield([(1, dict(A), {'suppress-author': True, 'locator': '25'})], display='(2020, p. 25)')
make_docx(B + '/p.docx', [f1 + '<w:r><w:t xml:space="preserve"> </w:t></w:r>' + f2,
                          f1 + '<w:r><w:t xml:space="preserve"> showed </w:t></w:r>' + f2,
                          f1 + '<w:r><w:tab/></w:r>' + f2])
make_xml(B + '/plib.xml', [en_record(11, 'Journal Article', 'Pencils in boxes', ['Smith, Jane'], '2020', 'Ribbons', '10.1000/a')])
c, o = run('to-endnote', B + '/p.docx', B + '/plib.xml'); print('pairs', c)
print('\n'.join('   ' + l.strip()[:150] for l in o.splitlines() if 'Note' in l))
x = zipfile.ZipFile(B + '/p_EndNote.docx').read('word/document.xml').decode()
print('   paragraphs:', [cs.visible_text(m) for m in re.findall(r'<w:p>.*?</w:p>', x, re.S)], '| tab kept:', '<w:tab/>' in x)

import os, re, sys, html, zipfile, subprocess, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, en_record, make_xml, zfield
T = TOOL
B = os.path.join(WORK, 'kinds'); shutil.rmtree(B, ignore_errors=True); os.makedirs(B)
def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', T] + list(a), capture_output=True, text=True, encoding='utf-8', errors='replace')
    return r.returncode, hide_work(r.stdout + r.stderr)
def temps(p):
    return re.findall(r'\{[^{}]*#\d+[^{}]*\}', html.unescape(zipfile.ZipFile(p).read('word/document.xml').decode()))
# the document cites the journal version; the library has the conference paper (#20) and the journal article (#21)
J = {'type': 'article-journal', 'title': 'Short lists for long tables', 'author': [{'family': 'Kim', 'given': 'Ana'}], 'issued': {'date-parts': [[2021]]},
     'container-title': 'Listweek', '_uri': 'http://zotero.org/users/1/items/KIMJ0001'}
make_docx(B + '/a.docx', [zfield([(1, dict(J), None)])])
conf = en_record(20, 'Conference Paper', 'Short lists for long tables', ['Kim, Ana'], '2021').replace('>17</ref-type>', '>47</ref-type>')
jour = en_record(21, 'Journal Article', 'Short lists for long tables', ['Kim, Ana'], '2021', 'Listweek')
make_xml(B + '/lib.xml', [conf, jour])
c, o = run('to-endnote', B + '/a.docx', B + '/lib.xml'); print('exit', c, [l.strip() for l in o.splitlines() if 'Found' in l or 'Several' in l or 'duplicates' in l])
if os.path.exists(B + '/a_EndNote.docx'): print(temps(B + '/a_EndNote.docx'))

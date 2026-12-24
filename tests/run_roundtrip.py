import os, re, sys, json, html, zipfile, subprocess, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import HERE, TOOL, WORK, hide_work
import citeranto as cs
from simulate import endnote_export
T = TOOL
def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', T] + list(a), capture_output=True, text=True, encoding='utf-8', errors='replace')
    return r.returncode, hide_work(r.stdout + r.stderr)
d = os.path.join(WORK, 'endnote/a')
# 1. the Zotero document made from EndNote -> back to EndNote
for f in os.listdir(d):
    if f.startswith('en_Zotero_EndNote'): os.remove(os.path.join(d, f))
code, out = run('to-endnote', d + '/en_Zotero.docx'); print('prepare exit', code)
endnote_export(d + '/en_Zotero_EndNote_import.xml', d + '/lib.xml', first=500)
code, out = run('to-endnote', d + '/en_Zotero.docx', d + '/lib.xml')
print('convert exit', code); print('\n'.join(l for l in out.splitlines() if 'Found' in l or 'differ' in l or 'match' in l or '      ' in l[:7]))
x = html.unescape(zipfile.ZipFile(d + '/en_Zotero_EndNote.docx').read('word/document.xml').decode())
print(re.findall(r'\{[^{}]*#\d+[^{}]*\}', x))

# 2. link the EndNote-made citations to a (simulated) Zotero library export
zot = []
for i, item in enumerate(json.load(open(d + '/en_Zotero_import.json', encoding='utf-8'))):
    item = dict(item); item['id'] = 'http://zotero.org/users/4242/items/ITEM%04d' % i
    if i == 2: item['title'] = 'Pencil sorting by colour'    # changed in Zotero: matched by marker, difference reported
    zot.append(item)
zot.append({'id': 'http://zotero.org/users/4242/items/OTHER001', 'type': 'book', 'title': 'Unrelated'})
json.dump(zot, open(d + '/zotero_export.json', 'w', encoding='utf-8'))
code, out = run('to-zotero', d + '/en.docx', d + '/zotero_export.json', '--out', d + '/linked.docx')
print('link exit', code); print('\n'.join(l for l in out.splitlines() if 'Linked' in l or 'differ' in l or '      ' in l[:7] or 'Written' in l))
rd = cs.Reader(cs.Docx(d + '/linked.docx'))
print([[it.work.uris for it in c.items] for c in rd.cites])

# 3. real Mendeley sample -> Zotero, and -> EndNote round trip
r = os.path.join(WORK, 'real')
SAMPLES = os.path.join(HERE, 'samples')     # mendeley_citations.docx from Pandoc's tests (test/docx), not included
if not os.path.isfile(os.path.join(SAMPLES, 'mendeley_citations.docx')):
    print('skipped: tests/samples/mendeley_citations.docx (from https://github.com/jgm/pandoc/tree/main/test/docx) '
          'is not there')
    sys.exit(0)
shutil.rmtree(r, ignore_errors=True); shutil.copytree(SAMPLES, r)
code, out = run('to-zotero', r + '/mendeley_citations.docx'); print('mendeley->zotero exit', code)
rd = cs.Reader(cs.Docx(r + '/mendeley_citations_Zotero.docx'))
print([(c.source, [it.work.uris[0][:50] for it in c.items]) for c in rd.cites], [b.source for b in rd.bibs])
for f in os.listdir(r):
    if f.startswith('mendeley_citations_EndNote'): os.remove(os.path.join(r, f))
run('to-endnote', r + '/mendeley_citations.docx')
endnote_export(r + '/mendeley_citations_EndNote_import.xml', r + '/libm.xml', first=900)
code, out = run('to-endnote', r + '/mendeley_citations.docx', r + '/libm.xml')
print('mendeley->endnote exit', code, [l for l in out.splitlines() if 'Found' in l or 'match' in l or 'differ' in l])
print(re.findall(r'\{[^{}]*#\d+[^{}]*\}', html.unescape(zipfile.ZipFile(r + '/mendeley_citations_EndNote.docx').read('word/document.xml').decode())))

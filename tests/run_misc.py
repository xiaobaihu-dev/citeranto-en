import os, re, sys, json, html, zipfile, subprocess, shutil, base64
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, en_record, make_xml, zfield
from simulate import endnote_export
import citeranto as cs
T = TOOL
B = os.path.join(WORK, 'misc'); shutil.rmtree(B, ignore_errors=True); os.makedirs(B)
def run(*a, env=None):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', T] + list(a), capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
    return r.returncode, hide_work(r.stdout + r.stderr)
def temps(p, part='word/document.xml'):
    return re.findall(r'\{[^{}]*#\d+[^{}]*\}', html.unescape(zipfile.ZipFile(p).read(part).decode()))
# --- Mendeley Cite content controls
item = {'id': '5f1c2d3e-0000-4000-8000-000000000001', 'type': 'article-journal', 'title': 'Erasers in rows',
        'author': [{'family': 'Webb', 'given': 'Li', 'parse-names': False, 'dropping-particle': '', 'non-dropping-particle': ''}],
        'issued': {'date-parts': [['2021']]}, 'container-title': 'Journal of Erasers', 'DOI': '10.5555/eraser.2021.1'}
obj = {'citationID': 'MENDELEY_CITATION_abc', 'properties': {'noteIndex': 0}, 'isEdited': False,
       'citationItems': [{'id': item['id'], 'itemData': item, 'locator': '7', 'label': 'page', 'isTemporary': False}]}
tag = 'MENDELEY_CITATION_v3_' + base64.b64encode(json.dumps(obj).encode()).decode()
sdt = ('<w:sdt><w:sdtPr><w:tag w:val="%s"/><w:id w:val="1"/></w:sdtPr><w:sdtContent><w:r><w:t>(Webb, 2021, p. 7)</w:t></w:r></w:sdtContent></w:sdt>' % tag)
bibsdt = '<w:sdt><w:sdtPr><w:tag w:val="MENDELEY_BIBLIOGRAPHY"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Webb, L. (2021). Erasers in rows.</w:t></w:r></w:p></w:sdtContent></w:sdt>'
make_docx(B + '/mc.docx', [sdt], extra_body=bibsdt)
print(run('inspect', B + '/mc.docx')[1].splitlines()[1:4])
run('to-endnote', B + '/mc.docx'); endnote_export(B + '/mc_EndNote_import.xml', B + '/lib.xml', first=70)
code, out = run('to-endnote', B + '/mc.docx', B + '/lib.xml'); print('mendeley cite -> endnote', code, temps(B + '/mc_EndNote.docx'))
x = zipfile.ZipFile(B + '/mc_EndNote.docx').read('word/document.xml').decode(); print('  sdt left:', x.count('<w:sdt'), '| bibliography text left:', 'Erasers in rows.' in x)
code, out = run('to-zotero', B + '/mc.docx'); rd = cs.Reader(cs.Docx(B + '/mc_Zotero.docx'))
print('mendeley cite -> zotero', code, [(c.source, it.locator, it.work.uris) for c in rd.cites for it in c.items], [b.source for b in rd.bibs])

# --- names that clash: second run gets _2; --check writes nothing
n0 = len(os.listdir(B)); run('to-endnote', B + '/mc.docx', B + '/lib.xml', '--check'); print('--check wrote files:', len(os.listdir(B)) - n0)
run('to-endnote', B + '/mc.docx', B + '/lib.xml'); print('second output:', sorted(f for f in os.listdir(B) if f.startswith('mc_EndNote') and f.endswith('.docx')))

# --- console that cannot show Chinese
make_docx(B + '/zh.docx', [zfield([(1, {'type': 'article-journal', 'title': '办公用纸常用尺寸的整理', 'author': [{'family': '张', 'given': '三'}], 'issued': {'date-parts': [[2020]]}, '_uri': 'http://zotero.org/users/1/items/ZHZHZHZH'}, None)])])
env = dict(os.environ, PYTHONIOENCODING='ascii')
code, out = run('inspect', B + '/zh.docx', env=env); print('ascii console exit', code, out.splitlines()[-1])

# --- RIS export, UTF-16 XML export, repeated record numbers, two libraries
recs = [en_record(11, 'Journal Article', 'Erasers in rows', ['Webb, Li'], '2021', 'Journal of Erasers', '10.5555/eraser.2021.1')]
ris = 'TY  - JOUR\nID  - 11\nAU  - Webb, Li\nTI  - Erasers in rows\nT2  - Journal of Erasers\nPY  - 2021\nDO  - 10.5555/eraser.2021.1\nER  - \n'
open(B + '/lib.ris', 'w').write(ris)
code, out = run('to-endnote', B + '/mc.docx', B + '/lib.ris', '--check'); print('RIS', code, [l.strip() for l in out.splitlines() if 'Found' in l or 'RIS' in l][:2])
make_xml(B + '/u8.xml', recs); open(B + '/u16.xml', 'wb').write(open(B + '/u8.xml', encoding='utf-8').read().replace('UTF-8', 'UTF-16').encode('utf-16'))
code, out = run('to-endnote', B + '/mc.docx', B + '/u16.xml', '--check'); print('UTF-16', code, [l.strip() for l in out.splitlines() if 'Found' in l])
make_xml(B + '/dup.xml', recs + recs); print('repeated numbers', run('to-endnote', B + '/mc.docx', B + '/dup.xml')[1].splitlines()[-1][:110])
two = recs + [en_record(12, 'Journal Article', 'Other', ['A, B'], '2000').replace('abc123', 'zzz999')]
make_xml(B + '/two.xml', two); print('two libraries', run('to-endnote', B + '/mc.docx', B + '/two.xml')[1].splitlines()[-1][:110])
zx = B + '/zot.xml'; open(zx, 'w').write('<?xml version="1.0"?><xml><records><record><source-app name="Zotero">Zotero</source-app><ref-type name="Journal Article">17</ref-type><titles><title>Erasers in rows</title></titles></record></records></xml>')
print('Zotero XML', run('to-endnote', B + '/mc.docx', zx)[1].splitlines()[-1][:120])

# --- interactive prompt (as when double-clicked)
import builtins
answers = iter(['5', '"%s"' % (B + '/mc.docx')])
builtins.input = lambda q='': next(answers)
print('interactive args:', [hide_work(a) for a in cs.interactive()])
answers = iter(['4', '"%s"' % (B + '/mc.docx')])                              # Convert to Word's own citations
print('interactive args:', [hide_work(a) for a in cs.interactive()])
answers = iter(['3', '"%s"' % (B + '/mc.docx'), '', 'k', '', '', ''])        # Convert to Mendeley, keep the data
print('interactive args:', [hide_work(a) for a in cs.interactive()])

# --- EndNote temporary citations that EndNote has not formatted yet (a file to-endnote wrote)
make_docx(B + '/temp.docx', ['<w:r><w:t>{Smith, 2020 #12;Lee, 2019 #7} and {Kim, 2018 #3@25}.</w:t></w:r>',
                             '<w:r><w:t>A set {a, b} in the text.</w:t></w:r>'])
code, out = run('to-zotero', B + '/temp.docx'); print('temporary citations, to-zotero', code); print(out.splitlines()[-1])
code, out = run('inspect', B + '/temp.docx'); print('temporary citations, inspect', code)
print('\n'.join(l for l in out.splitlines() if 'Note:' in l))

# --- help: every command and option has an explanation
import argparse
p = cs.build_parser()
subs = [a for a in p._actions if isinstance(a, argparse._SubParsersAction)][0]
print('commands:', [(c.dest, bool(c.help)) for c in subs._choices_actions])
for name, sp in subs.choices.items():
    print('help', name, 'without explanation:', [a.dest for a in sp._actions if not a.help])

# --- the warnings about the reference data itself: an article number counts as pages
class G:
    def __init__(self, d):
        self.csl = d
    def label(self):
        return cs.csl_label(self.csl)
arts = [G({'type': 'article-journal', 'title': 'With pages', 'volume': '3', 'page': '1-9', 'author': [{'family': 'Ode', 'given': 'A.'}]}),
        G({'type': 'article-journal', 'title': 'With an article number', 'volume': '3', 'number': 'e123'}),
        G({'type': 'article-journal', 'title': 'With neither', 'volume': '3'}),
        G({'type': 'article-journal', 'title': 'Swapped', 'container-title': 'J. Probe Res.', 'container-title-short': 'Journal of Probe Research', 'page': '2'}),
        G({'type': 'article-journal', 'title': 'English title', 'language': 'zh-CN', 'page': '2'})]
print('data warnings:', cs.data_warnings(arts))

import os, sys, time, subprocess, random
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import zfield, make_docx
from simulate import endnote_export
B = os.path.join(WORK, 'big'); os.makedirs(B, exist_ok=True)
for f in os.listdir(B): os.remove(os.path.join(B, f))
rnd = random.Random(1)
refs = [{'type': 'article-journal', 'title': 'Study number %d of pencils' % i, 'author': [{'family': 'Author%d' % i, 'given': 'A'}],
         'issued': {'date-parts': [[2000 + i % 25]]}, 'container-title': 'Journal %d' % (i % 40), 'container-title-short': 'J. %d' % (i % 40),
         'DOI': '10.1000/big.%d' % i, '_uri': 'http://zotero.org/users/1/items/B%07d' % i} for i in range(300)]
paras = []
for p in range(1000):
    pick = rnd.sample(range(300), rnd.randint(1, 3))
    paras.append('<w:r><w:t xml:space="preserve">Paragraph %d text. </w:t></w:r>' % p + zfield([(k + 1, dict(refs[k]), None) for k in pick]))
make_docx(B + '/big.docx', paras)
t = time.time(); r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL, 'to-endnote', B + '/big.docx'], capture_output=True, text=True, encoding='utf-8', errors='replace')
print('prepare: %.1f s' % (time.time() - t), r.returncode)
def tweak(i, rec):   # EndNote's term list has other abbreviations for a few journals
    if i % 50 == 0:
        per = rec.find('periodical')
        if per is not None and per.find('abbr-1') is not None:
            per.find('abbr-1')[0].text = 'J%d' % i
endnote_export(B + '/big_EndNote_import.xml', B + '/lib.xml', first=1000, tweak=tweak)
t = time.time(); r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL, 'to-endnote', B + '/big.docx', B + '/lib.xml'], capture_output=True, text=True, encoding='utf-8', errors='replace')
print('convert: %.1f s' % (time.time() - t), r.returncode)
print('\n'.join(l for l in hide_work(r.stdout).splitlines() if 'Found' in l or 'Journal abbrev' in l or 'Written' in l or 'match' in l))
print(open(B + '/big_EndNote_journal_terms.txt', 'rb').read()[:120])

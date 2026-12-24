"""compare: two documents' bibliographies and citations."""
import os, sys, html, subprocess, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, zfield

B = os.path.join(WORK, 'compare')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)


def bib_field(entries, instr='ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY'):
    paras = []
    for i, e in enumerate(entries):
        start = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">%s</w:instrText>'
                 '</w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' % html.escape(instr, quote=False)) if i == 0 else ''
        end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>' if i == len(entries) - 1 else ''
        paras.append('<w:p><w:pPr><w:pStyle w:val="Bibliography"/></w:pPr>%s<w:r><w:t xml:space="preserve">%s</w:t>'
                     '</w:r><w:r><w:tab/></w:r>%s</w:p>' % (start, html.escape(e), end))
    return ''.join(paras)


def styled(entries):
    return ''.join('<w:p><w:pPr><w:pStyle w:val="EndNoteBibliography"/></w:pPr><w:r><w:t xml:space="preserve">%s'
                   '</w:t></w:r></w:p>' % html.escape(e) for e in entries)


item = lambda n: (str(n), {'type': 'article-journal', 'title': 'Paper %d' % n, '_uri': 'http://zotero.org/users/1/items/'
                           'AAAAAAA%d' % n}, None)
A = ['1.\tSmith, J. Pencils in boxes. Pencils Ribbons 12, 34–56 (2020).',
     '2.\tLee, K. Pencils. (Example Press, 2019).',
     '3.\tONSI. Online Sticker Index. https://doi.org/10.1000/x (2021).',
     '4.\tBrown, A. & Green, B. Paper clips. Box Notes 7, 1–9 (2018).']
same_b = ['1. Smith, J. Pencils in boxes. Pencils Ribbons 12, 34-56 (2020).',
          '2. Lee, K. Pencils. (Example Press, 2019).',
          '3. ONSI. Online Sticker Index. doi:10.1000/x (2021).',
          '4. Brown, A. & Green, B. Paper clips. Box Notes 7, 1–9 (2018).']
other_b = ['1. Smith J. Pencils in Boxes. Pencils and Ribbons. 2020;12:34–56.',
           '2. Brown, A. & Green, B. Paper clips. Box Notes 7, 1–9 (2018).',
           '3. Lee, K. Pencils. (Example Press, 2021).',
           '4. White, C. Buttons. (2017).']
make_docx(B + '/a.docx', [zfield([item(1)], display='1'), zfield([item(2), item(3)], display='2,3')],
          extra_body=bib_field(A))
make_docx(B + '/same.docx', [zfield([item(1)], display='1'), zfield([item(2), item(3)], display='2, 3')],
          extra_body=styled(same_b))
make_docx(B + '/other.docx', [zfield([item(1)], display='1'), zfield([item(2), item(3)], display='2–4')],
          extra_body=styled(other_b))
make_docx(B + '/none.docx', ['<w:r><w:t>No citations here.</w:t></w:r>'])
for other in ('same.docx', 'other.docx', 'none.docx'):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL, 'compare', B + '/a.docx', B + '/' + other], capture_output=True,
                       text=True, encoding='utf-8', errors='replace')
    print('=' * 20, 'a.docx vs', other, '| exit', r.returncode)
    print(hide_work(r.stdout + r.stderr).strip())

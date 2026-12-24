import os, re, sys, shutil, html, zipfile, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import zfield, make_docx, en_record, make_xml
T = TOOL
B = os.path.join(WORK, 'bugs')
shutil.rmtree(B, ignore_errors=True); os.makedirs(B)

def art(title, fam, giv, year, doi=None, **kw):
    d = {'type': 'article-journal', 'title': title, 'author': [{'family': fam, 'given': giv}],
         'issued': {'date-parts': [[year]]}, 'container-title': 'Pencils and Ribbons'}
    if doi: d['DOI'] = doi
    d.update(kw); return d

def temps(path):
    x = zipfile.ZipFile(path).read('word/document.xml').decode()
    return re.findall(r'\{[^{}]*#\d+[^{}]*\}', html.unescape(x))

def case(name, fields, records, *flags, extra_body='', show=12):
    d = os.path.join(B, name); os.makedirs(d)
    docx, xml = os.path.join(d, 'draft.docx'), os.path.join(d, 'export.xml')
    make_docx(docx, fields, extra_body); make_xml(xml, records)
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', T, 'to-endnote', docx, xml] + list(flags), capture_output=True, text=True, encoding='utf-8', errors='replace')
    lines = [l for l in hide_work(r.stdout + r.stderr).splitlines() if l.strip() and not l.startswith(('Citeranto ', 'Document:', 'Next:', '      ', 'Report saved'))]
    print('=' * 8, name, '| exit', r.returncode)
    for l in lines[:show]: print('  ' + l)
    out = os.path.join(d, 'draft_EndNote.docx')
    if os.path.exists(out): print('  -> ', temps(out))

A = lambda i: '10.1000/%s' % i
case('00_baseline', [zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a')), None)])],
     [en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a'))])
case('01_id_collision',
     [zfield([(5, art('Paper A about pencils', 'Smith', 'Jane', 2020, A('a'), _uri='http://zotero.org/users/111/items/AAAAAAAA'), None)]),
      zfield([(5, art('Paper B about stickers', 'Lee', 'Kim', 2019, A('b'), _uri='http://zotero.org/users/222/items/BBBBBBBB'), None)])],
     [en_record(11, 'Journal Article', 'Paper A about pencils', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a')),
      en_record(12, 'Journal Article', 'Paper B about stickers', ['Lee, Kim'], '2019', 'Pencils and Ribbons', A('b'))])
case('02_chinese_title', [zfield([(7, art('办公用纸常用尺寸的整理', '张', '三', 2020, **{'container-title': '文具学报'}), None)])],
     [en_record(21, 'Journal Article', '信封折叠方法综述', ['李, 四'], '2020', '文具学报')], show=6)
case('03a_no_keyword', [zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a')), None)], instr_prefix='ADDIN ZOTERO_ITEM ')],
     [en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a'))])
case('03b_trailing_RND', [zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a')), None)], trailer=' RNDa1b2c3d4e5')],
     [en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a'))])
case('04_doi_with_tag', [zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a')), None)])],
     [en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a') + ' [doi]')])
case('05_numeric_page', [zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a'), page=25, volume=12), None)])],
     [en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a'), volume='12', pages='25')])
case('06_untitled', [zfield([(1, {'type': 'personal_communication', 'author': [{'family': 'Novik', 'given': 'Ivan'}], 'issued': {'date-parts': [[2024]]}}, None)])],
     [en_record(11, 'Personal Communication', '', ['Novik, Ivan'], '2024')])
case('07_org_in_family', [zfield([(1, {'type': 'report', 'title': 'Ribbon report 2021', 'author': [{'family': 'World Ribbon Organization'}], 'issued': {'date-parts': [[2021]]}}, None)])],
     [en_record(11, 'Report', 'Ribbon report 2021', ['World Ribbon Organization'], '2021')])
case('08_subscript', [zfield([(1, art('Storage of A<sub>4</sub> in drawers', 'Smith', 'Jane', 2020, A('a')), None)])],
     [en_record(11, 'Journal Article', 'Storage of A4 in drawers', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a'))])
case('09_book_fields', [zfield([(1, {'type': 'book', 'title': 'Boxmaking', 'author': [{'family': 'Kim', 'given': 'Ann'}], 'issued': {'date-parts': [[2016]]}, 'publisher': 'Example Press', 'publisher-place': 'Sampleton', 'edition': '2', 'URL': 'https://example.org/book'}, None)])],
     [en_record(11, 'Book', 'Boxmaking', ['Kim, Ann'], '2016')])
case('10_locator', [zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a')), {'locator': '25', 'label': 'page'})]),
                    zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a')), {'locator': '3', 'label': 'figure', 'suppress-author': True, 'prefix': 'see'})])],
     [en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a'))])
case('11_typo_flag', [zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a')), None)])],
     [en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smyth, Jane'], '2020', 'Pencils and Ribbons', A('a'))], '--strcit')
mv = ('<w:p><w:moveTo w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z">%s</w:moveTo></w:p>' %
      zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a')), None)]))
case('12_moveTo', [], [en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a'))], extra_body=mv)
# A Zotero item merged twice: older citations carry the addresses of the items merged into it, so one item turns up
# under several addresses, and two of them can already belong together (this crashed: "list.remove(x)")
U = 'http://zotero.org/users/42/items/'
def zmulti(uris):
    f = zfield([(1, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a'), _uri=uris[0]), None)])
    return f.replace(html.escape('"uris": ["%s"]' % uris[0], quote=False),
                     html.escape('"uris": [%s]' % ', '.join('"%s"' % u for u in uris), quote=False))
case('13_merged_twice', [zmulti([U + 'MASTER01']), zmulti([U + 'OLD00001', U + 'OLD00002']),
                         zmulti([U + 'MASTER01', U + 'OLD00001', U + 'OLD00002'])],
     [en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a'))])
# A reference named like one of this tool's files: an import file that was added to Mendeley as a document became a
# reference called "Draft_Zotero_import_2" and got cited; the run says so
case('14_file_as_reference', [zfield([(1, {'type': 'article-journal', 'title': 'Draft_Zotero_import_2'}, None)]),
                              zfield([(2, art('Ribbon tying by hand', 'Smith', 'Jane', 2020, A('a')), None)])],
     [en_record(11, 'Journal Article', 'Ribbon tying by hand', ['Smith, Jane'], '2020', 'Pencils and Ribbons', A('a'))], show=4)

import os, sys, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, zfield
import citeranto as cs, subprocess
from xml.etree import ElementTree as ET
B = os.path.join(WORK, 'types'); os.makedirs(B, exist_ok=True)
U = lambda k: 'http://zotero.org/users/1/items/' + k
items = [
 {'type': 'webpage', 'title': 'Online Sticker Index', 'author': [{'literal': 'ONSI'}], 'container-title': 'Example Stationers, Exampletown',
  'URL': 'https://index.example.org/', 'accessed': {'date-parts': [['2022', 2, 3]]}, 'issued': {'date-parts': [['2021']]}},
 {'type': 'dataset', 'title': 'Paper size table', 'author': [{'literal': 'Paper.Org User'}], 'publisher': 'Paper Data', 'version': '1.2',
  'DOI': '10.5555/pst.abcd12', 'issued': {'date-parts': [['2020', 8, 2]]}, 'language': 'en'},
 {'type': 'report', 'title': 'Yearly Report', 'author': [{'literal': 'Example Paper Office'}], 'publisher': 'Example Printing Office',
  'publisher-place': 'Exampletown', 'number': 'TR-42', 'genre': 'Technical report', 'issued': {'date-parts': [['2017']]}},
 {'type': 'book', 'title': 'Envelopes and Boxes', 'editor': [{'family': 'Harlow', 'given': 'A. B.'}, {'family': 'Winslow', 'given': 'C. D.'}],
  'collection-title': 'Desk Papers', 'collection-number': '7', 'publisher': 'Desk Books', 'publisher-place': 'Musterhäusen',
  'issued': {'date-parts': [['2015']]}, 'ISBN': '978-0-00-000000-2'},
 {'type': 'chapter', 'title': 'Pencil making', 'author': [{'family': 'Moreau', 'given': 'Nina B.'}], 'container-title': 'Desk Drawers',
  'editor': [{'family': 'van den Burg', 'given': 'Anna'}], 'page': '40–55', 'publisher': 'Example Press', 'publisher-place': 'Sampleton', 'edition': '3',
  'issued': {'date-parts': [['2017']]}, 'DOI': '10.5555/978-0-000-00000-2_3'},
 {'type': 'thesis', 'title': 'Pencil boxes in two sizes', 'author': [{'family': 'Okonkwo', 'given': 'Ann'}], 'genre': 'PhD Thesis',
  'publisher': 'Example University', 'publisher-place': 'Exampletown, EX', 'issued': {'date-parts': [['2020']]}},
 {'type': 'software', 'title': 'Sticker Sorting System', 'author': [{'literal': 'Sticker Development Team'}], 'version': '2.1',
  'publisher': 'Open Sticker Foundation', 'URL': 'https://sorter.example.org', 'issued': {'date-parts': [['2022']]}},
 {'type': 'article-journal', 'title': 'Ink marks on <i>Example</i> brand boxes and A<sub>4</sub> sheets', 'author': [{'family': 'Okafor', 'given': 'M.'}],
  'container-title': 'Journal of Paper Folding', 'container-title-short': 'J. Paper Fold.', 'volume': '21', 'issue': '4',
  'page': '5–12', 'publisher': 'Example Press', 'DOI': '10.5555/jpf.2016.21', 'issued': {'date-parts': [['2016', 4]]}, 'URL': 'https://doi.org/10.5555/jpf.2016.21'},
 {'type': 'article-journal', 'title': 'Envelopes in offices', 'author': [{'family': 'Lindqvist', 'given': 'Eva'}], 'container-title': 'Advances in Paper Folding',
  'volume': '8', 'page': '1000001', 'DOI': '10.5555/test.2021.1000001', 'issued': {'date-parts': [['2021']]}},
]
fields = [zfield([(i + 1, dict(d, _uri=U('K%07d' % i)), None)]) for i, d in enumerate(items)]
make_docx(B + '/types.docx', fields)
for f in os.listdir(B):
    if f.endswith('.xml'): os.remove(os.path.join(B, f))
r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL, 'to-endnote', B + '/types.docx'], capture_output=True, text=True, encoding='utf-8', errors='replace')
print([l for l in hide_work(r.stdout).splitlines() if 'Written' in l])
root = ET.parse(B + '/types_EndNote_import.xml').getroot()
for rec in root.iter('record'):
    v = cs.en_view_from_element(rec)
    keep = {k: x for k, x in v.items() if x and k not in ('title_runs', 'marker', 'app', 'periodical') and not k.startswith('_')}
    keep['faces'] = cs.styled_parts(v['title_runs'])
    print(json.dumps(keep, ensure_ascii=False))

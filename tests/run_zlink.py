"""to-zotero and the user's own Zotero library: the citations are linked to the items Zotero already has (found
in a copy of Zotero's database: by DOI, title and year, or the import marker of an earlier run), the import file
holds only the missing references, and Zotero's CSL JSON import accepts that file (its list of CSL types has no
"software", so a Computer Program is written as a book with a "type: software" line). Also: Zotero's data
folder is found from its settings (prefs.js), and EndNote versions written as "4th" come back as "4"."""
import os, re, sys, json, html, shutil, sqlite3, hashlib, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx
import citeranto as cs

B = os.path.join(WORK, 'zlink')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)
st = lambda x: '<style face="normal" font="default" size="100%%">%s</style>' % html.escape(x, quote=False)


def record(n, typ, title, authors=(), year='', **fields):
    out = ['<record><database name="My.enl" path="My.enl">My.enl</database><source-app name="EndNote" version="22">'
           'EndNote</source-app><rec-number>%d</rec-number><foreign-keys><key app="EN" db-id="zlinkdb">%d</key>'
           '</foreign-keys><ref-type name="%s">%d</ref-type>' % (n, n, typ, cs.EN_TYPE_NUM[typ])]
    if authors:
        out.append('<contributors><authors>%s</authors></contributors>'
                   % ''.join('<author>%s</author>' % st(a) for a in authors))
    out.append('<titles><title>%s</title>%s</titles>' % (st(title), ''.join(
        '<secondary-title>%s</secondary-title>' % st(fields.pop('journal')) for _ in [0] if 'journal' in fields)))
    for k, x in fields.items():
        k = k.replace('_', '-')
        out.append('<%s>%s</%s>' % (k, st(x), k))
    if year:
        out.append('<dates><year>%s</year></dates>' % st(year))
    return ''.join(out) + '</record>'


R = [record(1, 'Journal Article', 'Pencil making in small numbers', ['Smith, Jane'], '2020', journal='Box Journal',
            volume='12', pages='101-118', electronic_resource_num='10.5555/zl.1'),
     record(2, 'Book', 'Pencils of the World', ['Lee, Min'], '2019', publisher='Box Press'),
     record(3, 'Journal Article', 'Ribbon boxes and stickers', ['Okafor, Chidi'], '2022', journal='Box Making',
            electronic_resource_num='10.5555/zl.3'),
     record(4, 'Web Page', 'Sticker List Online', ['StickerList,'], '2023', url='https://stickerlist.example.org'),
     record(5, 'Dataset', 'Register of Paper Sizes', ['Ferreira, Lucia'], '2018', edition='4th',
            publisher='Paper Trust'),
     record(6, 'Computer Program', 'stickcheck: a sticker checker', ['Novik, Petr'], '2019', publisher='Zenodo',
            electronic_resource_num='10.5555/zl.6'),
     record(7, 'Journal Article', 'Keys in the trash', ['Garcia, Ana'], '2021', journal='Key Letters',
            electronic_resource_num='10.5555/zl.7')]
field = lambda n, rec: (
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE %s'
    '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>[%d]</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>') % (html.escape(
        '<EndNote><Cite><Author>X</Author><Year>2020</Year><RecNum>%d</RecNum><DisplayText>[%d]</DisplayText>%s'
        '</Cite></EndNote>' % (n, n, rec), quote=False), n)
DOC = B + '/paper.docx'
make_docx(DOC, [field(i, r) for i, r in enumerate(R, 1)])


def run(*args, env=None):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL] + list(args), capture_output=True, text=True,
                       encoding='utf-8', errors='replace', cwd=B, env=env)
    return r.returncode, hide_work(r.stdout + r.stderr)


def show(out, words):
    for line in out.splitlines():
        if any(w in line for w in words):
            print('   ' + line.strip()[:230].replace('\\', '/'))      # Windows paths


# ---------------------------------------------------------------- 1. no Zotero database: everything to import
print('=' * 16, 'without Zotero\'s database')
code, out = run('to-zotero', DOC)
print('exit', code)
show(out, ('Linked', 'not found', 'Written: <work>/zlink/paper_Zotero_import', 'version "4th"', 'The citations work'))
imp = json.load(open(B + '/paper_Zotero_import.json', encoding='utf-8'))
print('import file: %d references; CSL types: %s' % (len(imp), ', '.join(d['type'] for d in imp)))
print('every type is one Zotero\'s CSL JSON import accepts:', all(d['type'] in cs.ZOTERO_FILE_TYPES for d in imp))
soft = next(d for d in imp if d['title'].startswith('stickcheck'))
print('the Computer Program:', json.dumps({k: soft[k] for k in ('type', 'publisher', 'DOI')}),
      '| Extra starts with:', soft['note'].split('\n')[0])
print('the dataset version:', next(d for d in imp if d['type'] == 'dataset').get('version'))
marker = {d['title']: re.search(r'\[citeranto:([0-9a-f]{12})\]', d['note']).group(1) for d in imp}

# ---------------------------------------------------------------- 2. a stand-in Zotero database
DB = B + '/Zotero data/zotero.sqlite'
os.makedirs(os.path.dirname(DB))
con = sqlite3.connect(DB)
con.executescript('''
CREATE TABLE settings (setting TEXT, key TEXT, value, PRIMARY KEY (setting, key));
CREATE TABLE libraries (libraryID INTEGER PRIMARY KEY, type TEXT NOT NULL, editable INT, filesEditable INT);
CREATE TABLE groups (groupID INTEGER PRIMARY KEY, libraryID INT NOT NULL UNIQUE, name TEXT NOT NULL);
CREATE TABLE itemTypesCombined (itemTypeID INT NOT NULL PRIMARY KEY, typeName TEXT NOT NULL, display INT, custom INT);
CREATE TABLE fieldsCombined (fieldID INT NOT NULL PRIMARY KEY, fieldName TEXT NOT NULL, label TEXT, fieldFormatID INT,
                             custom INT);
CREATE TABLE baseFieldMappingsCombined (itemTypeID INT, baseFieldID INT, fieldID INT,
                                        PRIMARY KEY (itemTypeID, baseFieldID, fieldID));
CREATE TABLE items (itemID INTEGER PRIMARY KEY, itemTypeID INT NOT NULL, libraryID INT NOT NULL, key TEXT NOT NULL);
CREATE TABLE itemDataValues (valueID INTEGER PRIMARY KEY, value UNIQUE);
CREATE TABLE itemData (itemID INT, fieldID INT, valueID, PRIMARY KEY (itemID, fieldID));
CREATE TABLE creators (creatorID INTEGER PRIMARY KEY, firstName TEXT, lastName TEXT, fieldMode INT);
CREATE TABLE itemCreators (itemID INT NOT NULL, creatorID INT NOT NULL, creatorTypeID INT NOT NULL, orderIndex INT);
CREATE TABLE deletedItems (itemID INTEGER PRIMARY KEY);
INSERT INTO settings VALUES ('account', 'userID', 4242), ('account', 'localUserKey', 'AbCd1234');
INSERT INTO libraries VALUES (1, 'user', 1, 1), (2, 'group', 1, 1), (3, 'feed', 0, 0);
INSERT INTO groups VALUES (777, 2, 'Lab');
INSERT INTO itemTypesCombined VALUES (1, 'journalArticle', 1, 0), (2, 'book', 1, 0), (3, 'webpage', 1, 0),
                                     (4, 'note', 1, 0), (5, 'attachment', 1, 0);
INSERT INTO fieldsCombined VALUES (1, 'title', '', 0, 0), (2, 'date', '', 0, 0), (3, 'DOI', '', 0, 0),
    (4, 'publicationTitle', '', 0, 0), (5, 'websiteTitle', '', 0, 0), (6, 'url', '', 0, 0), (7, 'extra', '', 0, 0),
    (8, 'volume', '', 0, 0), (9, 'pages', '', 0, 0);
INSERT INTO baseFieldMappingsCombined VALUES (3, 4, 5);
''')
values = {}


def item(iid, typ, lib, key, creators=(), **data):
    con.execute('INSERT INTO items VALUES (?, ?, ?, ?)', (iid, typ, lib, key))
    fid = {'title': 1, 'date': 2, 'DOI': 3, 'publicationTitle': 4, 'websiteTitle': 5, 'url': 6, 'extra': 7,
           'volume': 8, 'pages': 9}
    for f, v in data.items():
        if v not in values:
            values[v] = len(values) + 1
            con.execute('INSERT INTO itemDataValues VALUES (?, ?)', (values[v], v))
        con.execute('INSERT INTO itemData VALUES (?, ?, ?)', (iid, fid[f], values[v]))
    for i, (last, first) in enumerate(creators):
        cid = con.execute('INSERT INTO creators (firstName, lastName, fieldMode) VALUES (?, ?, ?)',
                          (first, last, 1 if first is None else 0)).lastrowid
        con.execute('INSERT INTO itemCreators VALUES (?, ?, 1, ?)', (iid, cid, i))


item(1, 1, 2, 'GRPA0001', [('Smith', 'Jane')], title='Pencil making in small numbers', date='2020-00-00 2020',
     DOI='10.5555/zl.1', publicationTitle='Box Journal', volume='12', pages='101-118')
item(2, 2, 1, 'USRB0002', [('Lee', 'Min')], title='Pencils of the World', date='2019-05-00 May 2019')
item(3, 1, 1, 'USRC0003', [('Okafor', 'Chidi')], title='Ribbon boxes and stickers', date='2022-00-00 2022',
     DOI='10.5555/zl.3')
item(4, 1, 2, 'GRPC0004', [('Okafor', 'Chidi')], title='Ribbon boxes and stickers', date='0000-00-00 Spring 2022',
     DOI='10.5555/zl.3')
item(5, 3, 1, 'USRD0005', [('StickerList', None)], title='Sticker List Online (archive)', date='2023',
     websiteTitle='Sticker Trust', extra='[citeranto:%s] Imported by Citeranto' % marker['Sticker List Online'])
item(6, 1, 1, 'USRE0006', [('Garcia', 'Ana')], title='Keys in the trash', date='2021', DOI='10.5555/zl.7')
con.execute('INSERT INTO deletedItems VALUES (6)')
item(7, 4, 1, 'USRF0007', title='Pencils of the World')                # a note
item(8, 1, 3, 'FEED0008', [('Smith', 'Jane')], title='Pencil making in small numbers', date='2020', DOI='10.5555/zl.1')
con.commit()
con.close()
before = hashlib.sha256(open(DB, 'rb').read()).hexdigest()

print('=' * 16, 'the library as read from the database')
for d in sorted(cs.zotero_library_items(DB), key=lambda d: d['id']):
    print('   %s | %s | %s | %s | %s | %s' % (d['id'].replace('http://zotero.org/', ''), d['_library'], d['type'],
                                            d.get('title'), (d.get('issued') or {}).get('date-parts'),
                                            d.get('container-title', '')))

# ---------------------------------------------------------------- 3. with the database
print('=' * 16, 'with Zotero\'s database')
code, out = run('to-zotero', DOC, '--zotero-db', DB)
print('exit', code)
show(out, ('Zotero database:', 'Linked', 'Written:', 'To add the', 'EndNote does not'))
for c in cs.Reader(cs.Docx(B + '/paper_Zotero_2.docx')).cites:
    w = c.items[0].work
    print('   %-32s -> %s' % (w.csl['title'][:32], w.uris[0].replace('http://zotero.org/', '')))
imp2 = json.load(open(B + '/paper_Zotero_import_2.json', encoding='utf-8'))
print('import file now:', ', '.join(d['title'][:30] for d in imp2))
print('the database file itself is unchanged:', before == hashlib.sha256(open(DB, 'rb').read()).hexdigest())

# ---------------------------------------------------------------- 4. found from Zotero's own settings
print('=' * 16, 'Zotero\'s data folder from its settings (prefs.js)')
home, appdata = B + '/home', B + '/appdata'
for prof in (appdata + '/Zotero/Zotero/Profiles/abc.default',                      # Windows
             home + '/Library/Application Support/Zotero/Profiles/abc.default',    # macOS
             home + '/.zotero/zotero/abc.default'):                                # Linux
    os.makedirs(prof)
    with open(prof + '/prefs.js', 'w', encoding='utf-8') as f:
        f.write('user_pref("extensions.zotero.dataDir", %s);\nuser_pref("extensions.zotero.useDataDir", true);\n'
                % json.dumps(os.path.abspath(os.path.dirname(DB))))
env = {k: v for k, v in os.environ.items() if k not in ('CITERANTO_ZOTERO_DB', 'HOMEDRIVE', 'HOMEPATH')}
env.update(HOME=home, USERPROFILE=home, APPDATA=appdata)
code, out = run('to-zotero', DOC, '--check', env=env)
show(out, ('Zotero database:', 'Linked'))

"""--tags / --manual-tags / --collections / --collections-field with a stand-in Zotero database."""
import os, re, sqlite3, subprocess, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, zfield
from xml.etree import ElementTree as ET

TOOL = TOOL
B = os.path.join(WORK, 'tags')
os.makedirs(B, exist_ok=True)
for f in os.listdir(B):
    os.remove(os.path.join(B, f))

# --- a Zotero database with the tables Citeranto reads
db = os.path.join(B, 'zotero.sqlite')
c = sqlite3.connect(db)
c.executescript('''
CREATE TABLE libraries(libraryID INTEGER PRIMARY KEY, type TEXT);
CREATE TABLE groups(groupID INT, libraryID INT);
CREATE TABLE items(itemID INTEGER PRIMARY KEY, libraryID INT, key TEXT);
CREATE TABLE tags(tagID INTEGER PRIMARY KEY, name TEXT);
CREATE TABLE itemTags(itemID INT, tagID INT, type INT);
CREATE TABLE collections(collectionID INTEGER PRIMARY KEY, collectionName TEXT, parentCollectionID INT);
CREATE TABLE collectionItems(collectionID INT, itemID INT);
CREATE TABLE deletedCollections(collectionID INT);
CREATE TABLE itemNotes(itemID INTEGER PRIMARY KEY, parentItemID INT, note TEXT, title TEXT);
CREATE TABLE deletedItems(itemID INT);
INSERT INTO libraries VALUES (1, 'user'), (2, 'group');
INSERT INTO groups VALUES (777, 2);
INSERT INTO items VALUES (10, 1, 'AAAA1111'), (11, 1, 'BBBB2222'), (12, 2, 'CCCC3333');
INSERT INTO tags VALUES (1, 'read'), (2, 'Ribbon making'), (3, '已看'), (4, 'ribbon colours');
INSERT INTO itemTags VALUES (10, 1, 0), (10, 2, 1), (10, 3, 0), (11, 4, 1), (12, 1, 0);
INSERT INTO collections VALUES (1, 'Thesis', NULL), (2, 'Chapter 2', 1), (3, 'Old', NULL), (4, 'Group stuff', NULL);
INSERT INTO collectionItems VALUES (2, 10), (3, 10), (1, 11), (4, 12);
INSERT INTO deletedCollections VALUES (3);
INSERT INTO items VALUES (20, 1, 'NOTE0001'), (21, 1, 'NOTE0002'), (22, 1, 'NOTE0003');
INSERT INTO itemNotes VALUES (20, 10, '<div data-schema-version="9"><h1>Summary</h1><p>Pencils &amp; buttons <b>over</b>lapping.</p><ul><li>point one</li><li>point two</li></ul></div>', 'Summary');
INSERT INTO itemNotes VALUES (21, 10, '<p>In the trash</p>', 'trash');
INSERT INTO itemNotes VALUES (22, 11, '<p>type: book<br/>publisher: tricky</p>', 'tricky');
INSERT INTO deletedItems VALUES (21);
CREATE TABLE relationPredicates(predicateID INTEGER PRIMARY KEY, predicate TEXT);
CREATE TABLE itemRelations(itemID INT, predicateID INT, object TEXT);
INSERT INTO items VALUES (30, 1, 'OLDD0001'), (31, 1, 'MAST0001'), (32, 1, 'NOTE0004');
INSERT INTO deletedItems VALUES (30);
INSERT INTO tags VALUES (5, 'merged');
INSERT INTO itemTags VALUES (31, 5, 0);
INSERT INTO collectionItems VALUES (1, 31);
INSERT INTO itemNotes VALUES (32, 31, '<p>Moved here by the merge</p>', 'merge');
INSERT INTO relationPredicates VALUES (1, 'dc:replaces');
INSERT INTO itemRelations VALUES (31, 1, 'http://zotero.org/users/42/items/OLDD0001');
''')
c.commit()
c.close()

U = 'http://zotero.org/users/%s/items/%s'
items = [
    ('1', {'type': 'article-journal', 'title': 'Pencils in boxes', 'author': [{'family': 'Smith', 'given': 'Jane'}],
           'container-title': 'Pencils and Ribbons', 'issued': {'date-parts': [[2020]]}, '_uri': U % ('42', 'AAAA1111')}, None),
    ('2', {'type': 'book', 'title': 'Pencils', 'author': [{'family': 'Lee', 'given': 'Kim'}],
           'issued': {'date-parts': [[2019]]}, '_uri': U % ('local/abcd', 'BBBB2222')}, None),
    ('3', {'type': 'report', 'title': 'Group report', 'author': [{'literal': 'Agency'}],
           'issued': {'date-parts': [[2018]]}, '_uri': 'http://zotero.org/groups/777/items/CCCC3333'}, None),
    ('4', {'type': 'webpage', 'title': 'Not in the database', 'issued': {'date-parts': [[2017]]},
           '_uri': U % ('42', 'ZZZZ9999')}, None),
    # cited before its duplicate was merged into another item in Zotero: the data of the item kept
    ('5', {'type': 'book', 'title': 'Merged duplicate', 'author': [{'family': 'Lee', 'given': 'Kim'}],
           'issued': {'date-parts': [[2016]]}, '_uri': U % ('42', 'OLDD0001')}, None),
]
doc = os.path.join(B, 'paper.docx')
make_docx(doc, [zfield([it]) for it in items])


def run(name, *flags):
    for f in os.listdir(B):
        if f.startswith('paper_'):
            os.remove(os.path.join(B, f))
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL, 'to-endnote', doc] + list(flags), capture_output=True,
                       text=True, cwd=B)
    print('=' * 20, name, '| exit', r.returncode)
    out = hide_work(r.stdout + r.stderr).strip()
    print('\n'.join(l for l in out.splitlines() if 'Zotero database' in l or 'Stopped' in l or 'error' in l.lower()
                    or 'not allowed' in l or 'get none' in l))
    xml = os.path.join(B, 'paper_EndNote_import.xml')
    if os.path.exists(xml):
        for rec in ET.parse(xml).getroot().iter('record'):
            t = ''.join(rec.find('titles/title').itertext())
            kw = [''.join(k.itertext()) for k in rec.findall('keywords/keyword')]
            lab = ''.join(rec.find('label').itertext()) if rec.find('label') is not None else ''
            notes = ''.join(rec.find('notes').itertext()) if rec.find('notes') is not None else ''
            rn = ''.join(rec.find('research-notes').itertext()) if rec.find('research-notes') is not None else ''
            rn = re.sub(r'\[citeranto:[0-9a-f]+\] Imported by Citeranto [0-9.]+ from paper.docx on [0-9-]+\.', '[marker]', rn)
            print('   %-22s keywords=%s label=%r notes=%r' % (t, kw, lab, notes))
            if '--notes' in flags:
                print('      research notes: %r' % rn)
    return r


run('no options')
run('all tags', '--tags', '--zotero-db', db)
run('only my own tags', '--manual-tags', '--zotero-db', db)
run('collections (Label)', '--collections', '--zotero-db', db)
run('tags + collections in notes', '--tags', '--collections', '--collections-field', 'notes', '--zotero-db', db)
run('own tags + collections in keywords', '--manual-tags', '--collections', '--collections-field', 'keywords',
    '--zotero-db', B)
run('notes', '--notes', '--zotero-db', db)
import citeranto as cs
xml = os.path.join(B, 'paper_EndNote_import.xml')
for rec in ET.parse(xml).getroot().iter('record'):
    v = cs.en_view_from_element(rec)
    print('   kept read back:', cs.plain(''.join(rec.find('titles/title').itertext())), v['kept_in'])
run('both tag options', '--tags', '--manual-tags', '--zotero-db', db)
run('missing database', '--tags', '--zotero-db', os.path.join(B, 'nope.sqlite'))

"""Every reference type in every direction, and which references count as one.

1. One Zotero item of every Zotero item type, every field it has filled in: to EndNote (the import file; then a
   document cited from the records EndNote would export) and back to Zotero (the document and the import file, as
   Zotero's import reads it); to Mendeley Cite and from there to Zotero and EndNote; from EndNote to Mendeley Cite.
2. One EndNote record of every EndNote reference type (the seven of newer EndNote versions too), every field it has
   filled in: to Zotero (document and import file) and Mendeley Cite, and back to EndNote.
3. Mendeley's 20 types, with the fields Mendeley Cite gives them (Mendeley's list of their CSL equivalents), to
   Zotero and EndNote.
4. Which references are one: inside a document (cited through two reference managers) and between a document and a
   library (an e-mail and another of the same subject, two acts of one name, data set versions ...).
5. A citation of several references stays one citation in every direction.
6. tools/mendeley_probe.py writes its files and reads a Mendeley Cite file.
Sections 1 to 3 also convert to Word's own citations (to-word) and read the Word file back as citeranto reads
Word's sources (Z>W, E>W>E, M>W): the Word source type each gets and what each loses. Section 3b does the same for
one Citavi reference of every Citavi reference type, every field filled in (Citavi's placeholder format as
published; made-up data, not Citavi's own output): to Zotero, EndNote, Mendeley Cite and Word.
Each line lists what changed on the way; a type with nothing listed came through unchanged. Made-up references."""
import os, re, sys, json, html, shutil, subprocess, collections, zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work
from harness import make_docx, zfield, mc_field, en_field, citavi_field
from simulate import endnote_export
import citeranto as cs
from xml.etree import ElementTree as ET

B = os.path.join(WORK, 'alltypes')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)


def run(*a):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL] + list(a), capture_output=True, text=True,
                       encoding='utf-8', errors='replace', cwd=B)
    return r.returncode, hide_work(r.stdout + r.stderr)


def step(what, *a, keep=('Written', 'Found in', 'Stop', 'differ')):
    code, out = run(*a)
    print('--- %s: exit %d | %s' % (what, code, ' | '.join(l.strip()[:150] for l in out.splitlines()
                                                           if l.startswith(keep) or l.strip().startswith(keep))))
    return out


# ================================================================ comparing CSL items
def full_name(p):
    """(family with its particle, first letter of the given name): "van den" + "Berg" and "van den Burg" are the
    same name, "Berg" is not."""
    n = cs.name_parts(p)
    fam = ' '.join(x for x in (n.get('non-dropping-particle'), n.get('family') or n.get('literal')) if x)
    return cs.fold(fam), cs.fold((n.get('given') or '')[:1])


def nv(k, v):
    if isinstance(v, list):
        return tuple(sorted(full_name(p) for p in v if isinstance(p, dict)))
    if isinstance(v, dict):
        y, m, dd, lit = cs.csl_date(v)
        return (y, m, dd) if y is not None else lit
    x = cs.fold(cs.clean(cs.plain(str(v))))
    if k == 'page':
        x = cs.norm_pages(x)
    if k == 'edition':
        x = cs.norm_edition(x)
    return x


SKIP = {'id', 'note', 'journalAbbreviation', 'shortTitle', 'keyword'}     # keywords: counted on their own (3b)


def csl_diff(a, b):
    """What differs between CSL items a (sent) and b (came back), with the "variable: value" lines of Extra
    applied, as Zotero and citeproc apply them."""
    a2, _, _ = cs.csl_from_note(a)
    b2, _, _ = cs.csl_from_note(b)
    out = [] if a2.get('type') == b2.get('type') else ['type %s -> %s' % (a2.get('type'), b2.get('type'))]
    for k in sorted(set(a2) | set(b2)):
        if k in SKIP or k == 'type':
            continue
        x, y = a2.get(k), b2.get(k)
        if x in (None, '', []) and y in (None, '', []):
            continue
        if x in (None, '', []):
            out.append('+%s' % k)
        elif y in (None, '', []):
            out.append('-%s' % k)
        elif nv(k, x) != nv(k, y):
            out.append('~%s' % k)
    plain = [l for l in (a.get('note') or '').split('\n') if l and not cs._CSL_VAR.match(l)]
    if plain and not all(l in (b.get('note') or '') for l in plain):
        out.append('-extra text')
    return out


def zotero_after_import(d):
    """(Zotero item type, the CSL Zotero then gives the item) for an entry of an import file: Zotero's CSL JSON
    import, then the move to the type that an Extra "type:" line names."""
    zt = cs.zotero_import_type(d)
    after = dict(d)
    m = re.search(r'^type: (\S+)$', d.get('note') or '', re.M)
    if m and m.group(1) in cs.ZOTERO_CSL_TYPE:
        zt = m.group(1)
        after['note'] = re.sub(r'^type: \S+\n?', '', d['note'], flags=re.M).strip()
    elif m and d.get('type') == 'book':
        zt = cs.ZOTERO_TYPE_OF_CSL.get(m.group(1), zt)
    after['type'] = cs.ZOTERO_CSL_TYPE.get(zt, d.get('type'))
    for k in cs.CSL_NAME_VARS:          # Zotero reads only "family" and "given" (or "literal") of a name
        if isinstance(after.get(k), list):
            after[k] = [{x: p[x] for x in ('family', 'given', 'literal') if p.get(x)} for p in after[k]
                        if isinstance(p, dict)]
    if m and d.get('type') == 'book' and m.group(1) not in cs.ZOTERO_CSL_TYPE:
        after['type'] = m.group(1)
    if after.get('journalAbbreviation'):
        after['container-title-short'] = after.pop('journalAbbreviation')
    return zt, after


def mendeley_after_import(v):
    """The CSL Mendeley Cite has for a record of the Mendeley import file once Mendeley has imported it, as
    tools/mendeley_probe.py showed: the EndNote types it knows (else Generic), Secondary Author as editors, Number
    as the issue, Section as the chapter number, the year only; Tertiary Title and Author, Type of Work, Custom
    fields, access dates, the journal abbreviation and a thesis's university dropped; <i> in a title kept. Then
    read back as citeranto reads Mendeley's data."""
    names = lambda els: [cs.parse_en_name(x) for x in els if cs.parse_en_name(x)]
    d = {'type': cs.MENDELEY_CSL_OF_EN.get(v['type'], 'article'), 'title': v['title'], 'container-title-short': ''}
    if v['authors']:
        d['author'] = names(v['authors'])
    if v['secondary-authors']:
        d['editor'] = names(v['secondary-authors'])
    pairs = (('secondary-title', 'container-title'), ('publisher', 'publisher'), ('pub-location', 'publisher-place'),
             ('volume', 'volume'), ('number', 'issue'), ('pages', 'page'), ('edition', 'edition'),
             ('section', 'chapter-number'), ('short-title', 'title-short'), ('electronic-resource-num', 'DOI'),
             ('language', 'language'), ('abstract', 'abstract'))
    for el, var in pairs:
        if v.get(el) and not (el == 'publisher' and v['type'] == 'Thesis'):
            d[var] = v[el]
    if (v.get('periodical') or {}).get('full-title'):
        d['container-title'] = v['periodical']['full-title']
    if v.get('isbn'):
        d['ISSN' if d['type'] == 'article-journal' else 'ISBN'] = v['isbn']
    if v.get('urls'):
        d['URL'] = v['urls'][0]
    m = re.search(r'\d{4}', v.get('year') or '')
    if m:
        d['issued'] = {'date-parts': [[int(m.group(0))]]}
    return cs.from_mendeley_csl(d)


def works(path, source):
    seen, out = set(), []
    for c in cs.Reader(cs.Docx(path)).cites:
        for it in c.items:
            if id(it.work) not in seen and it.work.source == source:
                seen.add(id(it.work))
                out.append(it.work)
    return out


def word_types(path):
    """title -> the Word source type of each source in the source list of a file to-word wrote."""
    out = {}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if re.match(r'customXml/item\d+\.xml$', n):
                for src in re.findall(r'<b:Source>.*?</b:Source>', cs.xml_text_from_bytes(z.read(n)), re.S):
                    ty, ti = re.search(r'<b:SourceType>(\w+)<', src), re.search(r'<b:Title>([^<]*)<', src)
                    if ty and ti:
                        out[html.unescape(ti.group(1))] = ty.group(1)
    return out


def import_records(path):
    return [cs.en_view_from_element(r, keep_abstract=True) for r in ET.parse(path).getroot().iter('record')]


report = collections.OrderedDict()


def note(key, direction, diffs):
    report.setdefault(key, collections.OrderedDict())[direction] = diffs


def show_report(head):
    for key, dirs in report.items():
        print(head(key))
        for k, diffs in dirs.items():
            if diffs:
                print('   %-16s %s' % (k, '; '.join(diffs)))
    report.clear()


# ================================================================ 1. every Zotero item type
print('== 1. Zotero item types')
VALUES = {
    'container-title': 'Container of {t}', 'collection-title': 'Series of {t}', 'publisher': 'Publisher of {t}',
    'publisher-place': 'Place of {t}', 'volume': '12', 'issue': '3', 'page': '45-67', 'number': 'N-{t}-42',
    'edition': '2', 'number-of-pages': '320', 'number-of-volumes': '4', 'section': 'S-7', 'chapter-number': 'C-9',
    'collection-number': '9', 'part-number': '2', 'part-title': 'Part title of {t}', 'genre': 'Genre of {t}',
    'medium': 'Medium of {t}', 'dimensions': '90 min', 'scale': '1:50000', 'ISBN': '978-0-00-000000-2',
    'ISSN': '1234-5679', 'archive': 'Archive of {t}', 'archive_location': 'Box 3', 'call-number': 'CN 1.2',
    'source': 'Catalog of {t}', 'language': 'en', 'event-title': 'Event of {t}', 'event-place': 'Event place {t}',
    'authority': 'Authority of {t}', 'references': 'References of {t}', 'status': 'Status of {t}',
    'version': '1.2.3', 'original-date': {'date-parts': [[1999]]}, 'original-publisher': 'Original publisher',
    'original-publisher-place': 'Original place', 'submitted': {'date-parts': [[2020, 1, 2]]}, 'PMID': '12345678',
    'PMCID': 'PMC1234567', 'journalAbbreviation': 'J. Abbr. {t}'}


def zotero_item(zt, i):
    texts, people = cs.ZOTERO_VARS[zt].split('|')
    d = {'type': cs.ZOTERO_CSL_TYPE[zt], 'title': 'Title of %s' % zt, 'issued': {'date-parts': [[2021, 5, 17]]},
         'accessed': {'date-parts': [[2026, 1, 9]]}, 'URL': 'https://example.org/%s' % zt,
         'DOI': '10.5555/%s.%d' % (zt.lower(), i), 'abstract': 'Abstract of %s' % zt, 'title-short': 'Short %s' % zt,
         'note': 'Plain extra note of %s' % zt}
    for v in texts.split():
        x = VALUES[v]
        d[v] = x.format(t=zt) if isinstance(x, str) else x
    if 'journalAbbreviation' in d:
        d['container-title-short'] = d['journalAbbreviation']
    for role in people.split() or ['author']:
        d[role] = [{'family': 'Fam' + re.sub(r'[^A-Za-z]', '', role.title()), 'given': 'G.'}]
    d['_uri'] = 'http://zotero.org/users/4242/items/Z%07d' % i
    return d


def zkey(title):
    m = re.search(r'Title of (\w+)', cs.plain(title or ''))
    return m.group(1) if m else cs.plain(title or '')


ZTYPES = sorted(cs.ZOTERO_VARS)
zitems = [zotero_item(zt, i) for i, zt in enumerate(ZTYPES)]
orig = {zt: {k: x for k, x in d.items() if k != '_uri'} for zt, d in zip(ZTYPES, zitems)}
make_docx(B + '/z.docx', [zfield([(i + 1, dict(d), None)], display='[%d]' % (i + 1)) for i, d in enumerate(zitems)])

step('Zotero -> EndNote, no library', 'to-endnote', 'z.docx')
en_type, en_kept = {}, {}
for v in import_records(B + '/z_EndNote_import.xml'):
    zt = zkey(v['title'])
    en_type[zt] = v['type']
    en_kept[zt] = sorted(v['kept_in'])
    note(zt, 'Z>E(file)>Z', csl_diff(orig[zt], cs.en_view_to_csl(v)))
endnote_export(B + '/z_EndNote_import.xml', B + '/enlib.xml', first=100)
step('Zotero -> EndNote, with the records EndNote exported', 'to-endnote', 'z.docx', 'enlib.xml')
librecs = list(ET.parse(B + '/enlib.xml').getroot().iter('record'))
make_docx(B + '/ze.docx', [en_field([r], '[%d]' % (i + 1)) for i, r in enumerate(librecs)])
step('EndNote -> Zotero', 'to-zotero', 'ze.docx')
for w in works(B + '/ze_Zotero.docx', 'zotero'):
    note(zkey(w.csl.get('title')), 'Z>E>Z(doc)', csl_diff(orig[zkey(w.csl.get('title'))], w.csl))
back_type = {}
for d in json.load(open(B + '/ze_Zotero_import.json', encoding='utf-8')):
    zt = zkey(d.get('title'))
    back_type[zt], after = zotero_after_import(d)
    note(zt, 'Z>E>Z(import)', csl_diff(orig[zt], after))
step('Zotero -> Mendeley Cite', 'to-mendeley', 'z.docx', keep=('Written', 'Stop', 'Note: Mendeley drops'))
for w in works(B + '/z_Mendeley.docx', 'mendeley-cite'):
    note(zkey(w.csl.get('title')), 'Z>M(doc)', csl_diff(orig[zkey(w.csl.get('title'))], w.csl))
mend_type = {}
for v in import_records(B + '/z_Mendeley_import.xml'):
    mend_type[zkey(v['title'])] = v['type']
    note(zkey(v['title']), 'Z>M(import)', csl_diff(orig[zkey(v['title'])], mendeley_after_import(v)))
step('Mendeley Cite -> Zotero', 'to-zotero', 'z_Mendeley.docx')
for w in works(B + '/z_Mendeley_Zotero.docx', 'zotero'):
    note(zkey(w.csl.get('title')), 'Z>M>Z(doc)', csl_diff(orig[zkey(w.csl.get('title'))], w.csl))
step('Mendeley Cite -> EndNote', 'to-endnote', 'z_Mendeley.docx')
for v in import_records(B + '/z_Mendeley_EndNote_import.xml'):
    note(zkey(v['title']), 'Z>M>E(file)>Z', csl_diff(orig[zkey(v['title'])], cs.en_view_to_csl(v)))
step('EndNote -> Mendeley Cite', 'to-mendeley', 'ze.docx')
for w in works(B + '/ze_Mendeley.docx', 'mendeley-cite'):
    note(zkey(w.csl.get('title')), 'Z>E>M(doc)', csl_diff(orig[zkey(w.csl.get('title'))], w.csl))
step("Zotero -> Word's own", 'to-word', 'z.docx')
zw_type = {zkey(t): x for t, x in word_types(B + '/z_Word.docx').items()}
for w in works(B + '/z_Word.docx', 'word'):
    note(zkey(w.csl.get('title')), 'Z>W', csl_diff(orig[zkey(w.csl.get('title'))], w.csl))
show_report(lambda zt: '%s: CSL %s | EndNote %s, Research Notes keep %s | Mendeley import as %s | back to Zotero '
            'as %s | Word %s' % (zt, orig[zt]['type'], en_type.get(zt), ', '.join(en_kept.get(zt) or []) or '-',
                                 mend_type.get(zt), back_type.get(zt), zw_type.get(zt)))


# ================================================================ 2. every EndNote reference type
print('\n== 2. EndNote reference types')


def st(x):
    return '<style face="normal" font="default" size="100%%">%s</style>' % html.escape(x, quote=False)


NEWER = {'Interview': 63, 'Podcast': 64, 'Television Episode': 66, 'Discussion Forum': 67,
         'Multimedia Application': 68, 'Press Release': 69, 'Social Media': 70}
EN_NUM = dict(cs.EN_TYPE_NUM, **NEWER)
EN_VALUES = {'pub-location': 'Place {T}', 'publisher': 'Publisher {T}', 'volume': '12', 'num-vols': '4',
             'number': 'N-42', 'pages': '45-67', 'section': 'S-7', 'edition': '2nd', 'work-type': 'Work type {T}',
             'isbn': '978-0-00-000000-2', 'orig-pub': 'Original pub {T}', 'reviewed-item': 'Reviewed {T}',
             'call-num': 'CN 1.2', 'accession-num': 'ACC-1', 'label': 'Label {T}', 'reprint-edition': 'Reprint {T}',
             'secondary-volume': 'SV-1', 'issue': 'I-5', 'custom1': 'C1 {T}', 'custom2': 'C2 {T}',
             'custom3': 'C3 {T}', 'custom4': 'C4 {T}', 'custom5': 'C5 {T}', 'custom6': 'C6 {T}',
             'custom7': 'C7 {T}', 'remote-database-name': 'Database {T}', 'remote-database-provider': 'Provider {T}'}
EN_TITLES = {'secondary-title': 'Secondary {T}', 'tertiary-title': 'Tertiary {T}', 'alt-title': 'Alt {T}',
             'short-title': 'Short {T}', 'translated-title': 'Translated {T}'}
EN_ROLES = {'authors': 'Aut, A.', 'secondary-authors': 'Sec, B.', 'tertiary-authors': 'Ter, C.',
            'subsidiary-authors': 'Sub, D.', 'translated-authors': 'Tra, E.'}


def en_record(n, T):
    spec = cs.en_spec(T)
    has = lambda el: spec.get(el, '') is not None
    out = ['<record><database name="My.enl" path="My.enl">My.enl</database><source-app name="EndNote" '
           'version="22">EndNote</source-app><rec-number>%d</rec-number><foreign-keys><key app="EN" '
           'db-id="testdb">%d</key></foreign-keys><ref-type name="%s">%d</ref-type>' % (n, n, T, EN_NUM[T])]
    org = lambda r: str(spec.get(r) or '').startswith('org:')     # an issuing body: a group name
    out.append('<contributors>%s</contributors>' % ''.join(
        '<%s><author>%s</author></%s>' % (r, st('Probe Office,' if org(r) else x), r)
        for r, x in EN_ROLES.items() if has(r)))
    out.append('<titles><title>%s</title>%s</titles>' % (st('Record of %s' % T), ''.join(
        '<%s>%s</%s>' % (k, st(x.format(T=T)), k) for k, x in EN_TITLES.items() if has(k))))
    if T in ('Journal Article', 'Electronic Article', 'Magazine Article', 'Newspaper Article'):
        out.append('<periodical><full-title>%s</full-title><abbr-1>%s</abbr-1></periodical>'
                   % (st('Secondary %s' % T), st('Alt %s' % T)))
    vals = dict(EN_VALUES)
    if T == 'Web Page':                          # its Volume and Number are the access year and date
        vals.update({'volume': '2026', 'number': 'January 9'})
    if spec.get('edition') == 'version':
        vals['edition'] = '2.1'
    for k, x in vals.items():
        if has(k):
            out.append('<%s>%s</%s>' % (k, st(x.format(T=T)), k))
    out.append('<keywords><keyword>%s</keyword></keywords>' % st('kw %s' % T))
    out.append('<dates><year>%s</year>%s</dates>' % (st('2021'), '<pub-dates><date>%s</date></pub-dates>'
                                                     % st('May 17') if has('date') else ''))
    out.append('<electronic-resource-num>%s</electronic-resource-num>' % st('10.5555/en.%d' % n))
    out.append('<abstract>%s</abstract><notes>%s</notes><language>%s</language>'
               % (st('Abstract of %s' % T), st('Notes of %s' % T), st('en')))
    out.append('<urls><related-urls><url>%s</url></related-urls></urls>' % st('https://example.org/en/%d' % n))
    if T != 'Web Page':
        out.append('<access-date>%s</access-date>' % st('2026-01-09'))
    out.append('</record>')
    return ''.join(out)


ENTYPES = sorted(EN_NUM)
en_xml = [en_record(200 + i, T) for i, T in enumerate(ENTYPES)]
en_orig = {T: cs.en_view_from_element(ET.fromstring(x), keep_abstract=True) for T, x in zip(ENTYPES, en_xml)}
make_docx(B + '/e.docx', [en_field([ET.fromstring(x)], '[%d]' % (i + 1)) for i, x in enumerate(en_xml)])
with open(B + '/elib.xml', 'w', encoding='utf-8') as f:
    f.write('<?xml version="1.0" encoding="UTF-8" ?><xml><records>%s</records></xml>' % ''.join(en_xml))


def ekey(title):
    t = cs.plain(title or '')
    if t == 'Secondary Television Episode':        # a TV episode's Episode Title is its title
        return 'Television Episode'
    m = re.search(r'Record of (.+)$', t)
    return m.group(1) if m else t


def en_back(T, csl):
    """What changed: the CSL against the record's own; then the EndNote record Citeranto writes from that CSL,
    read as CSL again; and its type."""
    csl0 = cs.en_view_to_csl(en_orig[T])
    out = csl_diff(csl0, csl)
    v = cs.en_view_from_csl(csl)
    v['kept_in'] = cs.kept_from_notes(cs.KEPT_HEAD + '\n' + '\n'.join(v['kept'])) if v['kept'] else {}
    out += ['record: ' + x for x in csl_diff(csl0, cs.en_view_to_csl(v))]
    if v['type'] != T:
        out.append('written as %s' % v['type'])
    return out


step('EndNote -> Zotero', 'to-zotero', 'e.docx')
for w in works(B + '/e_Zotero.docx', 'zotero'):
    note(ekey(w.csl.get('title')), 'E>Z(doc)>E', en_back(ekey(w.csl.get('title')), w.csl))
ez_type = {}
for d in json.load(open(B + '/e_Zotero_import.json', encoding='utf-8')):
    T = ekey(d.get('title'))
    ez_type[T], after = zotero_after_import(d)
    note(T, 'E>Z(import)>E', en_back(T, after))
step('EndNote -> Mendeley Cite', 'to-mendeley', 'e.docx')
for w in works(B + '/e_Mendeley.docx', 'mendeley-cite'):
    note(ekey(w.csl.get('title')), 'E>M(doc)>E', en_back(ekey(w.csl.get('title')), w.csl))
em_type = {}
for v in import_records(B + '/e_Mendeley_import.xml'):
    em_type[ekey(v['title'])] = v['type']
    note(ekey(v['title']), 'E>M(import)', csl_diff(cs.en_view_to_csl(en_orig[ekey(v['title'])]),
                                                    mendeley_after_import(v)))
step('back to EndNote, with the library', 'to-endnote', 'e_Zotero.docx', 'elib.xml', keep=('Found in', '  #', '      ',
                                                                                         'All match', 'differ'))
step('Mendeley Cite -> EndNote, with the library', 'to-endnote', 'e_Mendeley.docx', 'elib.xml')
step("EndNote -> Word's own", 'to-word', 'e.docx')
ew_type = {ekey(t): x for t, x in word_types(B + '/e_Word.docx').items()}
for w in works(B + '/e_Word.docx', 'word'):
    note(ekey(w.csl.get('title')), 'E>W>E', en_back(ekey(w.csl.get('title')), w.csl))
show_report(lambda T: '%s%s: Zotero %s | Mendeley import as %s | Word %s' % (
    T, ' (newer EndNote)' if T in NEWER else '', ez_type.get(T), em_type.get(T), ew_type.get(T)))


# ================================================================ 3. Mendeley's own types
print('\n== 3. Mendeley types (the CSL Mendeley Cite gives them) -> Zotero and EndNote')
P = [{'family': 'Rivera', 'given': 'Ana'}]
COMMON = {'abstract': 'Abstract', 'URL': 'https://example.org/m', 'accessed': {'date-parts': [[2026, 1, 9]]},
          'language': 'en', 'issued': {'date-parts': [[2020, 4, 2]]}}
MTYPES = [
    ('Bill', 'bill', dict(author=P, publisher='House of Probes', number='1234', **{'container-title': 'P.B.'})),
    ('Book', 'book', dict(author=P, publisher='Probe Press', **{'publisher-place': 'Sampleton', 'edition': '2',
                                                                'ISBN': '978-0-00-000001-7',
                                                                'collection-title': 'Probe Series'})),
    ('Book Section', 'chapter', dict(author=P, editor=[{'family': 'Lund', 'given': 'Eva'}], publisher='Probe Press',
                                     page='10-20', **{'container-title': 'Handbook of Probes'})),
    ('Case', 'legal_case', dict(publisher='Probe Supreme Court', volume='12', **{'container-title': 'Probe Reports'})),
    ('Computer Program', 'article', dict(author=P, publisher='Zenodo', number='1.4.0',
                                         DOI='10.5555/m.software')),
    ('Conference Proceedings', 'paper-conference', dict(author=P, page='33-40', publisher='Probe Society',
                                                        **{'container-title': 'Proceedings of the Probe Meeting'})),
    ('Encyclopedia Article', 'entry-encyclopedia', dict(author=P, volume='4', page='211-213',
                                                        **{'container-title': 'Encyclopedia of Probes'})),
    ('Generic', 'article', dict(author=P, publisher='Probe Data', DOI='10.5555/m.generic')),
    ('Generic preprint', 'article', dict(author=P, DOI='10.31219/osf.io/abcde',
                                         **{'container-title': 'OSF Preprints'})),
    ('Hearing', 'speech', dict(author=P, publisher='Probe Senate', number='12-34',
                               **{'container-title': 'Committee on Probes'})),
    ('Journal Article', 'article-journal', dict(author=P + [{'family': 'Berg', 'given': 'Jan',  # as Mendeley gives it
                                                                'non-dropping-particle': 'van den'}],
                                                volume='12', issue='3', page='45-67',
                                                **{'container-title': 'Journal of Probe Studies', 'ISSN': '1234-5679'})),
    ('Magazine Article', 'article-magazine', dict(author=P, issue='7', **{'container-title': 'Probe Monthly'})),
    ('Motion Picture', 'motion_picture', dict(author=[{'family': 'Reyes', 'given': 'Marta'}], publisher='Probe Pictures')),
    ('Newspaper Article', 'article-newspaper', dict(author=P, page='3', **{'container-title': 'The Daily Probe'})),
    ('Patent', 'patent', dict(author=P, publisher='Probe Patent Office', number='US 1234567')),
    ('Report', 'report', dict(author=P, publisher='Probe Agency', number='TR-0042', genre='Technical report')),
    ('Statute', 'legislation', dict(publisher='Probe Code', number='99-9999', volume='7')),
    ('Television Broadcast', 'broadcast', dict(author=[{'family': 'Reyes', 'given': 'Marta'}], publisher='Probe TV',
                                               number='12', **{'container-title': 'Night Shift'})),
    ('Thesis', 'thesis', dict(author=P, publisher='Probe University', genre='PhD thesis')),
    ('Web Page', 'webpage', dict(author=P, **{'container-title': 'Probe Stationers'})),
    ('Working Paper', 'report', dict(author=P, publisher='Probe University', number='WP-7',
                                     **{'container-title': 'Probe Working Papers'})),
    # what Mendeley made of records from EndNote XML (tools/mendeley_probe.py, December 2026)
    ('Film, a TV episode from EndNote', 'motion_picture', dict(author=[{'family': 'Reyes', 'given': 'Marta'}],
                                                               publisher='Probe TV', issue='12',
                                                               **{'container-title': 'Night Shift'})),
    ('Film in a series, no episode number', 'motion_picture', dict(author=[{'family': 'Reyes', 'given': 'Marta'}],
                                                                   **{'container-title': 'Probe Classics'})),
    ('Report, its number as ISBN', 'report', dict(author=P, publisher='Probe Agency', ISBN='TR-0042')),
    ('Book, its series number as issue', 'book', dict(author=P, publisher='Probe Press', issue='7',
                                                      **{'collection-title': 'Probe Series'})),
    ('Web Page, the website as abbreviation too', 'webpage', dict(author=P, **{'container-title': 'Zenodo',
                                                                               'container-title-short': 'Zenodo'})),
]
mitems = []
for i, (name, t, fields) in enumerate(MTYPES):
    d = dict(COMMON, type=t, title='Mendeley %s' % name, **fields)
    d.setdefault('container-title-short', '')       # Mendeley Cite gives every reference one, empty if none
    d['URL'] = 'https://example.org/m%02d' % i      # one each: the same link would make them one reference
    mitems.append(('m%02d-0000-4000-8000-000000000000' % i, d))
make_docx(B + '/m.docx', [mc_field('M%d' % i, [mi], '(Rivera, 2020)') for i, mi in enumerate(mitems)])
mcsl = {d['title']: cs.from_mendeley_csl(dict(d)) for _, d in mitems}
for _, d in mitems:                 # e.g. Mendeley's "publisher" of a bill, case, patent or statute
    m = mcsl[d['title']]
    moved = ['%s -> %s' % (k, ', '.join(k2 for k2 in m if k2 not in d and m[k2] == d[k]) or '-')
             for k in d if k not in m] + (['type %s -> %s' % (d['type'], m['type'])] if m['type'] != d['type'] else [])
    if moved:
        print('%s: read as %s' % (d['title'], '; '.join(moved)))
step('Mendeley Cite -> Zotero', 'to-zotero', 'm.docx')
for w in works(B + '/m_Zotero.docx', 'zotero'):
    note(w.csl['title'], 'M>Z(doc)', csl_diff(mcsl[w.csl['title']], w.csl))
mz = {}
for d in json.load(open(B + '/m_Zotero_import.json', encoding='utf-8')):
    mz[d['title']], after = zotero_after_import(d)
    note(d['title'], 'M>Z(import)', [x for x in csl_diff(mcsl[d['title']], after)])
step('Mendeley Cite -> EndNote', 'to-endnote', 'm.docx')
me = {}
for v in import_records(B + '/m_EndNote_import.xml'):
    me[v['title']] = v['type']
    note(v['title'], 'M>E(file)', csl_diff(mcsl[v['title']], cs.en_view_to_csl(v)))
# the second run, with the records as EndNote exports them: its check compares a Mendeley Generic (an EndNote
# Generic record) field by field as a Generic, not as a journal article
endnote_export(B + '/m_EndNote_import.xml', B + '/mlib.xml', first=300)
out = step('Mendeley Cite -> EndNote, with the records EndNote exported', 'to-endnote', 'm.docx', 'mlib.xml',
           keep=('Found in', '  #', 'All match', 'differ'))
print('  ' + ' | '.join(l.strip().split('), so')[0] + ')' for l in out.splitlines() if 'no author' in l)
      or '  (every reference has an author)')
step("Mendeley Cite -> Word's own", 'to-word', 'm.docx')
mw_type = word_types(B + '/m_Word.docx')
for w in works(B + '/m_Word.docx', 'word'):
    note(w.csl['title'], 'M>W', csl_diff(mcsl[w.csl['title']], w.csl))
show_report(lambda title: '%s (CSL %s): Zotero %s | EndNote %s | Word %s' % (
    title, mcsl[title]['type'], mz.get(title), me.get(title), mw_type.get(title)))


# ================================================================ 3b. every Citavi reference type
print('\n== 3b. Citavi reference types -> Zotero, EndNote, Mendeley Cite and Word')


def citavi_ref(i, rt, parent=None):
    """A Citavi Reference of type rt with every field filled in that Citeranto reads."""
    who = lambda k, last, first='': dict({'$id': '%s%d' % (k, i), 'LastName': last}, **({'FirstName': first} if first
                                                                                       else {}))
    r = {'$id': 'r%d' % i, '$type': 'SwissAcademic.Citavi.Reference, SwissAcademic.Citavi', 'Id': 'ref-%d' % i,
         'ReferenceType': rt, 'Authors': [who('a', 'Rivera', 'Ana')], 'Editors': [who('e', 'Lund', 'Eva')],
         'Collaborators': [who('c', 'Cole', 'Ben')], 'Organizations': [who('o', 'Probe Office')],
         'Title': 'Citavi %s' % rt, 'Subtitle': 'sub %s' % rt, 'TitleSupplement': 'Supplement %s' % rt,
         'Year': '2021', 'Date': '17.05.2021', 'AccessDate': '09.01.2026', 'Volume': '12', 'Number': 'N-42',
         'NumberOfVolumes': '4', 'Edition': '2', 'PageRange': {'$id': 'p%d' % i, 'OriginalString': '45-67'},
         'PageCount': '320', 'PlaceOfPublication': 'Place %s' % rt,
         'Publishers': [{'$id': 'pub%d' % i, 'Name': 'Publisher %s' % rt}], 'Isbn': '978-0-00-000000-2',
         'Doi': '10.5555/citavi.%d' % i, 'OnlineAddress': 'https://example.org/c%d' % i,
         'Abstract': 'Abstract %s' % rt, 'LanguageCode': 'en', 'SeriesTitle': {'$id': 's%d' % i, 'Name': 'Series %s' % rt},
         'Keywords': [{'$id': 'k%d' % i, 'Name': 'kw %s' % rt}], 'Notes': 'Notes %s' % rt,
         'StorageMedium': 'Medium %s' % rt}
    for k in range(1, 8):
        r['SpecificField%d' % k] = 'SF%d %s' % (k, rt)
    if rt in ('JournalArticle', 'NewspaperArticle'):
        r['Periodical'] = {'$id': 'per%d' % i, 'Name': 'Periodical %s' % rt, 'StandardAbbreviation': 'Per. %s' % rt,
                           'Issn': '1234-5679'}
    if parent:
        r['ParentReference'] = parent
    return r


CTYPES = sorted(cs.CITAVI_TYPES)
crefs = []
for i, rt in enumerate(CTYPES):
    parent = None
    if rt in ('Contribution', 'ContributionInLegalCommentary'):
        parent = citavi_ref(500 + i, 'BookEdited' if rt == 'Contribution' else 'LegalCommentary')
        parent['Title'] = 'Parent of %s' % rt
    crefs.append((rt, citavi_ref(i, rt, parent)))
for k, (name, ptype) in enumerate((('Contribution in proceedings', 'ConferenceProceedings'),
                                   ('Contribution in a special issue', 'SpecialIssue'))):
    parent = citavi_ref(600 + k, ptype)
    parent['Title'] = 'Parent of %s' % name
    if ptype == 'SpecialIssue':
        parent['Periodical'] = {'$id': 'per6%d' % k, 'Name': 'Periodical of the special issue', 'Issn': '1234-5679'}
    r = citavi_ref(700 + k, 'Contribution', parent)
    r['Title'] = 'Citavi %s' % name.replace(' ', '_')
    crefs.append((name, r))
make_docx(B + '/cit.docx', [citavi_field(i + 1, [r], '(Rivera 2021)') for i, (_, r) in enumerate(crefs)])


def ckey(title):
    m = re.search(r'Citavi (\w+)', cs.plain(title or ''))
    return m.group(1).replace('_', ' ') if m else cs.plain(title or '')


corig = {ckey(w.csl.get('title')): w.csl for w in works(B + '/cit.docx', 'citavi')}
print('  read from the document: %d of %d references' % (len(corig), len(crefs)))
step('Citavi -> Zotero', 'to-zotero', 'cit.docx')
for w in works(B + '/cit_Zotero.docx', 'zotero'):
    note(ckey(w.csl.get('title')), 'C>Z(doc)', csl_diff(corig[ckey(w.csl.get('title'))], w.csl))
cz_type = {}
for d in json.load(open(B + '/cit_Zotero_import.json', encoding='utf-8')):
    k = ckey(d.get('title'))
    cz_type[k], after = zotero_after_import(d)
    note(k, 'C>Z(import)', csl_diff(corig[k], after))
step('Citavi -> EndNote', 'to-endnote', 'cit.docx')
ce_type = {}
for v in import_records(B + '/cit_EndNote_import.xml'):
    k = ckey(v['title'])
    ce_type[k] = v['type']
    note(k, 'C>E(file)', csl_diff(corig[k], cs.en_view_to_csl(v)))
step('Citavi -> Mendeley Cite', 'to-mendeley', 'cit.docx', keep=('Written', 'Stop', 'Note: Mendeley drops'))
for w in works(B + '/cit_Mendeley.docx', 'mendeley-cite'):
    note(ckey(w.csl.get('title')), 'C>M(doc)', csl_diff(corig[ckey(w.csl.get('title'))], w.csl))
cm_type = {}
for v in import_records(B + '/cit_Mendeley_import.xml'):
    k = ckey(v['title'])
    cm_type[k] = v['type']
    note(k, 'C>M(import)', csl_diff(corig[k], mendeley_after_import(v)))
step("Citavi -> Word's own", 'to-word', 'cit.docx')
cw_type = {ckey(t): x for t, x in word_types(B + '/cit_Word.docx').items()}
for w in works(B + '/cit_Word.docx', 'word'):
    note(ckey(w.csl.get('title')), 'C>W', csl_diff(corig[ckey(w.csl.get('title'))], w.csl))
show_report(lambda k: '%s: CSL %s | Zotero %s | EndNote %s | Mendeley import as %s | Word %s' % (
    k, corig[k]['type'], cz_type.get(k), ce_type.get(k), cm_type.get(k), cw_type.get(k)))
# Citavi's keywords: EndNote's and Mendeley's Keywords; for Zotero, the --tags script (its import cannot carry tags)
kw_in = lambda path: sum(1 for r in ET.parse(B + path).getroot().iter('record') if r.find('keywords/keyword') is not None)
run('to-zotero', 'cit.docx', '--tags', '--out', 'cit_tags.docx')
tag_js = open(B + '/cit_Zotero_tags.js', encoding='utf-8').read()
print('  keywords (each reference has one): EndNote file %d, Mendeley file %d, Zotero tag script %d of %d' % (
    kw_in('/cit_EndNote_import.xml'), kw_in('/cit_Mendeley_import.xml'), tag_js.count('"kw '), len(crefs)))


# ================================================================ 4. which references are one
print('\n== 4. Which references are one')


class W:
    def __init__(self, csl, source):
        self.csl, self.source, self.uris, self.en, self.group, self.ident = csl, source, [], None, None, None

    def label(self):
        return self.csl.get('title', '?')


def it(t, title, year=None, md=None, fam=None, lit=None, **kw):
    d = {'type': t, 'title': title}
    if year:
        d['issued'] = {'date-parts': [[year] + list(md or [])]}
    if fam:
        d['author'] = [{'family': fam, 'given': 'A.'}]
    if lit:
        d['author'] = [{'literal': lit}]
    d.update({k.replace('_', '-'): x for k, x in kw.items()})
    return d


PAIRS = [
    ('the same e-mail cited through two reference managers', True,
     it('personal_communication', 'Re: meeting plan', 2023, (5, 4), 'Okafor'),
     it('personal_communication', 'Re: meeting plan', 2023, (5, 4), 'Okafor')),
    ('two e-mails of one subject and year, other days', False,
     it('personal_communication', 'Re: meeting plan', 2023, (5, 4), 'Okafor'),
     it('personal_communication', 'Re: meeting plan', 2023, (6, 12), 'Okafor')),
    ('two letters of one title and year, other months', False,
     it('personal_communication', 'Letter to the board', 2019, (3,), 'Haas'),
     it('personal_communication', 'Letter to the board', 2019, (9,), 'Haas')),
    ('an e-mail with its day, the same with only the year', True,
     it('personal_communication', 'Re: meeting plan', 2023, (5, 4), 'Okafor'),
     it('personal_communication', 'Re: meeting plan', 2023, None, 'Okafor')),
    ('two acts of one name, another code and number', False,
     it('legislation', 'Paper Act', 2014, container_title='Statutes of Ruritania', number='c 21'),
     it('legislation', 'Paper Act', 2014, container_title='Laws of Freedonia', number='No. 42')),
    ('two acts of one name, another number only', False,
     it('legislation', 'Paper Act', 2014, number='c 21'), it('legislation', 'Paper Act', 2014, number='No. 42')),
    ('one act, its number in one source only', True,
     it('legislation', 'Paper Act', 2014, number='c 21'), it('legislation', 'Paper Act', 2014)),
    ('a public law number written two ways', True,
     it('legislation', 'Sample Probe Act', 1985, number='Pub. L. 99-9999'),
     it('legislation', 'Sample Probe Act', 1985, number='99-9999')),
    ('two cases of one name, other courts, one without its reporter', False,
     it('legal_case', 'Smith v. Jones', 2010, authority='High Court of Ruritania',
        container_title='Ruritanian Reports', volume='12', page='100'),
     it('legal_case', 'Smith v. Jones', 2010, authority='Court of Appeal of Freedonia')),
    ('data set versions 1.0 and 2.0 without a DOI', False,
     it('dataset', 'Paper thickness at test tables', 2021, None, 'Varga', version='1.0'),
     it('dataset', 'Paper thickness at test tables', 2021, None, 'Varga', version='2.0')),
    ('data set versions "v1.0" and "1"', True,
     it('dataset', 'Paper thickness at test tables', 2021, None, 'Varga', version='v1.0'),
     it('dataset', 'Paper thickness at test tables', 2021, None, 'Varga', version='1')),
    ('reports R-1 and R-2', False,
     it('report', 'Office paper report', 2020, None, None, 'City Paper Office', number='R-1'),
     it('report', 'Office paper report', 2020, None, None, 'City Paper Office', number='R-2')),
    ('a patent number with and without its kind code', True,
     it('patent', 'Pencil with a cap', 2018, None, 'Rivera', number='US 1,234,567 B2'),
     it('patent', 'Pencil with a cap', 2018, None, 'Rivera', number='US1234567')),
    ('editions 2 and 3 of one year', False,
     it('book', 'Folding methods', 2018, None, 'Lund', edition='2'),
     it('book', 'Folding methods', 2018, None, 'Lund', edition='3')),
    ('edition "2" and "2nd"', True,
     it('book', 'Folding methods', 2018, None, 'Lund', edition='2'),
     it('book', 'Folding methods', 2018, None, 'Lund', edition='2nd')),
    ('volumes 1 and 2 of one handbook', False,
     it('book', 'Handbook of paper sizes', 2017, None, 'Park', volume='1'),
     it('book', 'Handbook of paper sizes', 2017, None, 'Park', volume='2')),
    ('"Introduction" by one editor in two books', False,
     it('chapter', 'Introduction', 2016, None, 'Moreau', container_title='Boxes of the city'),
     it('chapter', 'Introduction', 2016, None, 'Moreau', container_title='Letters of the city')),
    ('"Introduction" to two parts of one book', False,
     it('chapter', 'Introduction', 2016, None, 'Moreau', container_title='Boxes of the city', page='1-4'),
     it('chapter', 'Introduction', 2016, None, 'Moreau', container_title='Boxes of the city', page='101-104')),
    ('a journal article, its journal abbreviated in one source', True,
     it('article-journal', 'Card printing by hand', 2020, None, 'Ito', container_title='Journal of Card Printing',
        volume='3', page='10-20'),
     it('article-journal', 'Card printing by hand', 2020, None, 'Ito', container_title='J. Card Printing',
        volume='3', page='10-20')),
    ('two "Pilot" episodes of other series', False,
     it('broadcast', 'Pilot', 2019, None, 'Reyes', container_title='Night Shift'),
     it('broadcast', 'Pilot', 2019, None, 'Reyes', container_title='Day Shift')),
    ('episodes 1 and 2 of one title', False,
     it('broadcast', 'Homecoming', 2019, None, 'Reyes', container_title='Night Shift', number='1'),
     it('broadcast', 'Homecoming', 2019, None, 'Reyes', container_title='Night Shift', number='2')),
    ('two newspaper columns of one title, other days', False,
     it('article-newspaper', 'Letters to the editor', 2022, (1, 5), None, 'Daily Probe',
        container_title='Daily Probe'),
     it('article-newspaper', 'Letters to the editor', 2022, (2, 9), None, 'Daily Probe',
        container_title='Daily Probe')),
    ('a web page without date, through two reference managers', True,
     it('webpage', 'Probe Sticker Catalogue', None, None, None, 'Probe Stationers', URL='https://example.org/stickers'),
     it('webpage', 'Probe Sticker Catalogue', None, None, None, 'Probe Stationers',
        URL='http://www.example.org/stickers/')),
    ('a group author that EndNote read as a person', True,
     it('report', 'Office paper report', 2020, None, None, 'City Paper Office'),
     it('report', 'Office paper report', 2020, None, 'Office')),
    ('a data set that Mendeley keeps as Generic', True,
     it('dataset', 'Paper thickness at test tables', 2021, None, 'Varga', publisher='Probe Data'),
     it('article', 'Paper thickness at test tables', 2021, None, 'Varga', publisher='Probe Data')),
    ('a report that EndNote has as a web page', True,
     it('report', 'Office paper report', 2020, None, None, 'City Paper Office', URL='https://example.org/l'),
     it('webpage', 'Office paper report', 2020, None, None, 'City Paper Office', URL='https://example.org/l')),
    ('an act and a book named after it', False,
     it('legislation', 'Paper Act', 2014), it('book', 'Paper Act', 2014, None, 'Quist')),
    ('a TV episode and a film of one title', True,
     it('broadcast', 'Homecoming', 2019, None, 'Reyes', container_title='Night Shift'),
     it('motion_picture', 'Homecoming', 2019, None, 'Reyes')),
]
for what, want, a, b in PAIRS:
    got = len(cs.group_works([W(a, 'zotero'), W(b, 'endnote')])) == 1
    print('%-4s %-62s %s' % ('ok' if got == want else 'BAD', what, 'one' if got else 'two'))
three = [W(it('personal_communication', 'Re: meeting plan', 2023, (5, 4), 'Okafor'), 'zotero'),
         W(it('personal_communication', 'Re: meeting plan', 2023, None, 'Okafor'), 'endnote'),
         W(it('personal_communication', 'Re: meeting plan', 2023, (6, 12), 'Okafor'), 'mendeley-cite')]
n = len(cs.group_works(three))
print('%-4s %-62s %d' % ('ok' if n == 2 else 'BAD', 'May 4, no day, June 12: not one through the one without day', n))
same_lib = [W(it('article-journal', 'Card printing by hand', 2020, None, 'Ito', container_title='J. Card Printing'),
              'zotero'),
            W(it('paper-conference', 'Card printing by hand', 2020, None, 'Ito',
                 container_title='Proceedings of the Card Printing Meeting'), 'zotero')]
n = len(cs.group_works(same_lib))
print('%-4s %-62s %d' % ('ok' if n == 2 else 'BAD', 'journal and conference versions, both from one library', n))

LIB = [
    dict(it('personal_communication', 'Re: meeting plan', 2023, (6, 12), 'Okafor'), id='mail-june'),
    dict(it('personal_communication', 'Re: meeting plan', 2023, (5, 4), 'Okafor'), id='mail-may'),
    dict(it('book', 'Paper Act', 2014, None, 'Quist'), id='book-paper'),
    dict(it('dataset', 'Paper thickness at test tables', 2021, None, 'Varga', version='1.0'), id='data-v1'),
    dict(it('dataset', 'Paper thickness at test tables', 2021, None, 'Varga', version='2.0'), id='data-v2'),
    dict(it('broadcast', 'Pilot', 2019, None, 'Reyes', container_title='Day Shift'), id='pilot-day'),
    dict(it('chapter', 'Introduction', 2016, None, 'Moreau', container_title='Letters of the city'),
         id='intro-letters'),
    dict(it('webpage', 'Probe Sticker Catalogue', 2024, None, None, 'Probe Stationers', URL='https://example.org/stickers'),
         id='page'),
]
FIND = [
    ('the May e-mail', 'mail-may', it('personal_communication', 'Re: meeting plan', 2023, (5, 4), 'Okafor')),
    ('an act (the library has a book of its name only)', None, it('legislation', 'Paper Act', 2014)),
    ('data set version 2.0', 'data-v2', it('dataset', 'Paper thickness at test tables', 2021, None, 'Varga',
                                          version='2.0')),
    ('the data set without its version (two versions in the library)', None,
     it('dataset', 'Paper thickness at test tables', 2021, None, 'Varga')),
    ('the "Pilot" of another series', None, it('broadcast', 'Pilot', 2019, None, 'Reyes',
                                               container_title='Night Shift')),
    ('"Introduction" in another book', None, it('chapter', 'Introduction', 2016, None, 'Moreau',
                                                container_title='Boxes of the city')),
    ('a web page without date; the library has its year', 'page',
     it('webpage', 'Probe Sticker Catalogue', None, None, None, 'Probe Stationers', URL='https://www.example.org/stickers/')),
]
index = cs.Index([cs.Ref.from_csl(d, obj=d) for d in LIB])
for what, want, q in FIND:
    cands, how = index.find(cs.Group([W(q, 'zotero')]))
    best, _ = cs.pick(cands) if cands else (None, [])
    got = best.obj['id'] if best else None
    print('%-4s %-62s %s' % ('ok' if got == want else 'BAD', what, (got or 'not linked') + (' (%s)' % how
                                                                                         if got else '')))
# an EndNote library: a TV episode (Title = series, Episode Title = episode) found by the episode's title
tv = ('<record><rec-number>7</rec-number><ref-type name="Television Episode">66</ref-type><titles><title>Night Shift'
      '</title><secondary-title>Homecoming</secondary-title></titles><number>12</number><dates><year>2019</year>'
      '</dates></record>')
index = cs.Index([cs.Ref.from_en(cs.en_view_from_element(ET.fromstring(tv)))])
cands, how = index.find(cs.Group([W(it('broadcast', 'Homecoming', 2019, container_title='Night Shift',
                                       number='12'), 'zotero')]))
print('%-4s %-62s %s' % ('ok' if cands else 'BAD', 'a TV episode in EndNote, found by its episode title',
                         ('#%s (%s)' % (cands[0].rec, how)) if cands else 'not found'))


# ================================================================ 5. citations of several references
print('\n== 5. A citation of several references stays one citation')
CL = [dict(it('legislation', 'Sample Probe Act', 1985, (4, 2), number='99-9999', container_title='Probe Code'),
           _uri='http://zotero.org/users/4242/items/CLUSTER1'),
      dict(it('personal_communication', 'Re: pencils', 2023, (5, 4), 'Okafor', genre='Email'),
           _uri='http://zotero.org/users/4242/items/CLUSTER2'),
      dict(it('broadcast', 'Homecoming', 2019, (1, 11), 'Reyes', container_title='Night Shift', number='12'),
           _uri='http://zotero.org/users/4242/items/CLUSTER3')]
make_docx(B + '/c.docx', [zfield([(i + 1, dict(d), None) for i, d in enumerate(CL)], display='[1-3]')])


def clusters(path):
    return [(c.source, len(c.items)) for c in cs.Reader(cs.Docx(path)).cites]


def temporary(path):
    """EndNote's unformatted citations that to-endnote writes: the number of references in each."""
    import zipfile
    x = html.unescape(zipfile.ZipFile(path).read('word/document.xml').decode('utf-8'))
    return [c.count('#') for c in re.findall(r'\{[^{}]*#\d+[^{}]*\}', re.sub(r'<[^>]+>', '', x))]


run('to-endnote', 'c.docx')
endnote_export(B + '/c_EndNote_import.xml', B + '/clib.xml', first=300)
run('to-endnote', 'c.docx', 'clib.xml')
run('to-mendeley', 'c.docx')
run('to-zotero', 'c_Mendeley.docx')
run('to-endnote', 'c_Mendeley.docx', 'clib.xml')
make_docx(B + '/ce.docx', [en_field(list(ET.parse(B + '/clib.xml').getroot().iter('record')), '[1-3]')])
run('to-zotero', 'ce.docx')
run('to-mendeley', 'ce.docx')
for name in ('c', 'c_Mendeley', 'c_Mendeley_Zotero', 'ce', 'ce_Zotero', 'ce_Mendeley'):
    print('%-20s citations (manager, references): %s' % (name, clusters(B + '/%s.docx' % name)))
for name in ('c_EndNote', 'c_Mendeley_EndNote'):
    print('%-20s EndNote citations, references in each: %s' % (name, temporary(B + '/%s.docx' % name)))
print('Zotero import of the EndNote document:', [zotero_after_import(d)[0] for d in
                                                 json.load(open(B + '/ce_Zotero_import.json', encoding='utf-8'))])
# a Mendeley library with one of them twice (two ids): one is used, and the note says what to do after merging
twice = {k: x for k, x in CL[0].items() if k != '_uri'}
make_docx(B + '/mlib.docx', [mc_field('L1', [('0f1e2d3c-0000-4000-8000-000000000001', twice)], '(1985)'),
                             mc_field('L2', [('0f1e2d3c-0000-4000-8000-000000000002', twice)], '(1985)')])
code, out = run('to-mendeley', 'c.docx', 'mlib.docx', '--check')
print('\n'.join(l.strip()[:230] for l in out.splitlines() if 'more than once' in l or 'Linked to' in l))


# ================================================================ 6. the Mendeley probe
print('\n== 6. tools/mendeley_probe.py')
probe = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'tools', 'mendeley_probe.py')
r = subprocess.run([sys.executable, '-I', probe, 'write', B + '/probe'], capture_output=True, text=True)
print(hide_work(r.stdout).strip().splitlines()[-1])
recs = list(ET.parse(B + '/probe/citeranto_probe.xml').getroot().iter('record'))
print('EndNote XML records:', len(recs), '| types:', ', '.join(sorted({r.find('ref-type').get('name') for r in recs})))
# what Mendeley Cite would give for two of them
make_docx(B + '/probe.docx', [mc_field('P1', [('p1', {'type': 'legislation', 'title': 'ZZPROBE E13 Sample Probe Act',
                                                      'number': '99-9999', 'publisher': 'Probe Code',
                                                      'issued': {'date-parts': [[1985]]}})], '(1985)'),
                              mc_field('P2', [('p2', {'type': 'article', 'title': 'ZZPROBE E26 Re: meeting plan',
                                                      'author': [{'family': 'Rivera', 'given': 'Ana'}],
                                                      'issued': {'date-parts': [[2023]]}})], '(Rivera, 2023)')])
r = subprocess.run([sys.executable, '-I', probe, 'read', B + '/probe.docx'], capture_output=True, text=True,
                   cwd=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
out = r.stdout.splitlines()
print(out[0])
for i, line in enumerate(out):
    if line.startswith('== 13') or line.startswith('== 26'):
        print('\n'.join(out[i:i + 4]))


# ================================================================ 7. the EndNote and Zotero probe
print('\n== 7. tools/app_probe.py')
aprobe = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'tools', 'app_probe.py')
P7 = B + '/app'
r = subprocess.run([sys.executable, '-I', aprobe, 'write', P7], capture_output=True, text=True)
print(hide_work(r.stdout).strip().splitlines()[-1])
types_xml = list(ET.parse(P7 + '/zzprobe_endnote_types.xml').getroot().iter('record'))
print('type records:', len(types_xml), '| named:', ', '.join(r.find('ref-type').get('name') for r in types_xml
                                                              if r.find('ref-type').get('name')))
for doc_, cmd in (('zzprobe_zotero.docx', 'to-endnote'), ('zzprobe_endnote.docx', 'to-zotero')):
    r = subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL, cmd, doc_], capture_output=True, text=True, cwd=P7,
                       encoding='utf-8')
    print('%s %s: exit %d | %s' % (cmd, doc_, r.returncode, ' | '.join(
        l.strip()[:110] for l in r.stdout.splitlines() if l.startswith(('Written', 'Not written')))))
# EndNote as tests/simulate.py imitates it, the type records exported with the names EndNote would give them
endnote_export(P7 + '/zzprobe_zotero_EndNote_import.xml', P7 + '/export.xml', first=100)
x = open(P7 + '/export.xml', encoding='utf-8').read()
x = x.replace('</records>', ''.join('<record><rec-number>%d</rec-number><ref-type name="%s">%d</ref-type><titles><title>'
                                    'ZZPROBE %s</title></titles></record>' % (900 + i, n, num, code)
                                    for i, (code, n, num) in enumerate((('T17', 'Journal Article', 17),
                                                                        ('TN Podcast', 'Podcast', 64)))) + '</records>')
open(P7 + '/export.xml', 'w', encoding='utf-8').write(x)
subprocess.run([sys.executable, '-I', '-X', 'utf8', TOOL, 'to-endnote', 'zzprobe_zotero.docx', 'export.xml'],
               capture_output=True, cwd=P7)
r = subprocess.run([sys.executable, '-I', aprobe, 'read', 'export.xml', 'zzprobe_zotero_EndNote_import.xml',
                    'zzprobe_zotero_EndNote.docx'], capture_output=True, text=True, cwd=P7, encoding='utf-8')
out = r.stdout.splitlines()
print('\n'.join(l for l in out if not l.endswith('all kept')))
print('records all kept:', sum(1 for l in out if l.endswith('all kept')))
# Zotero: a CSV export as Zotero would write it if its import kept everything
items = json.load(open(P7 + '/zzprobe_endnote_Zotero_import.json', encoding='utf-8'))
import csv
cols, rows = ['Key', 'Item Type', 'Title', 'Extra'], []
for d in items:
    row = {'Key': 'K', 'Item Type': zotero_after_import(d)[0], 'Title': d['title'], 'Extra': d.get('note', '')}
    for k, v in d.items():
        if k not in ('title', 'note', 'id', 'type'):
            cols += [] if k in cols else [k]
            row[k] = '; '.join(cs.name_line(p) for p in v) if isinstance(v, list) else (
                str(cs.csl_date(v)[0]) if isinstance(v, dict) else v)
    rows.append(row)
with open(P7 + '/z.csv', 'w', encoding='utf-8-sig', newline='') as f:
    w = csv.DictWriter(f, fieldnames=cols)
    w.writeheader()
    w.writerows(rows)
r = subprocess.run([sys.executable, '-I', aprobe, 'read', 'z.csv', 'zzprobe_endnote_Zotero_import.json'],
                   capture_output=True, text=True, cwd=P7, encoding='utf-8')
out = r.stdout.splitlines()
print('\n'.join(l for l in out[:1] + [l for l in out if 'expected' in l or 'GONE' in l or 'NOT' in l]))
print('items all kept:', sum(1 for l in out if l.endswith('all kept')), '| errors:', r.stderr.strip()[-200:] or '-')

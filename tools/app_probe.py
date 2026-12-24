"""Find out what EndNote and Zotero keep of what Citeranto writes for them, reference type by reference type.

    python app_probe.py write [folder]   writes three files of made-up references, every title starting "ZZPROBE":
        zzprobe_zotero.docx        one Zotero citation of each Zotero item type, every field filled in
                                   ("ZZPROBE Z01 artwork" ...): convert it to EndNote
        zzprobe_endnote.docx       one EndNote citation of each EndNote reference type, every field filled in
                                   ("ZZPROBE N01 Aggregated Database" ...): convert it to Zotero
        zzprobe_endnote_types.xml  for EndNote's import: one record of each reference type number, 0 to 80
                                   ("ZZPROBE T00" ...), and one with each name of the seven newer EndNote types
                                   but the number of Generic ("ZZPROBE TN Podcast" ...)
    python app_probe.py read FILE ...    reads what came back, with the files Citeranto wrote, and prints, record by
                                   record, the type and where each value went:
        an EndNote XML export      with the _EndNote_import.xml it came from
        a Zotero CSV export        with the _Zotero_import.json it came from
        a Word file                the citations and the bibliography lines EndNote or Zotero wrote

EndNote, in a library of its own (your own library is not touched):
 1. py citeranto.py to-endnote zzprobe_zotero.docx
 2. EndNote: File > New, save as zzprobe.enl. File > Import > File: zzprobe_zotero_EndNote_import.xml (Import Option
    "EndNote generated XML", Duplicates "Import All"); then the same with zzprobe_endnote_types.xml.
 3. EndNote: File > Export, Save as type XML, all references: zzprobe_export.xml.
 4. py citeranto.py to-endnote zzprobe_zotero.docx zzprobe_export.xml
 5. Word: open zzprobe_zotero_EndNote.docx; EndNote > Update Citations and Bibliography (zzprobe.enl open); save.
 6. python app_probe.py read zzprobe_export.xml zzprobe_zotero_EndNote_import.xml zzprobe_zotero_EndNote.docx
Zotero:
 1. py citeranto.py to-zotero zzprobe_endnote.docx
 2. Zotero: click My Library; File > Import: zzprobe_endnote_Zotero_import.json (it goes into a new collection).
 3. py citeranto.py to-zotero zzprobe_endnote.docx      (now linked: zzprobe_endnote_Zotero_2.docx)
 4. Word: open zzprobe_endnote_Zotero_2.docx; Zotero > Refresh; save.
 5. Zotero: right-click the new collection > Export Collection..., Format CSV: zzprobe_zotero.csv
 6. python app_probe.py read zzprobe_zotero.csv zzprobe_endnote_Zotero_import.json zzprobe_endnote_Zotero_2.docx
Afterwards: EndNote: close zzprobe.enl, delete it and its zzprobe.Data folder. Zotero: right-click the collection >
Delete Collection and Items, then empty the Trash.

The references are made up (DOIs with the unregistered prefix 10.99999, links to example.org). Nothing is sent
anywhere."""
import csv
import html
import json
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import citeranto as cs  # noqa: E402

PROBE = re.compile(r'ZZPROBE ([A-Z]\d\d|TN [A-Za-z ]+)')     # also the codes of tools/mendeley_probe.py (E01, R01, B01)

# ---------------------------------------------------------------------------------------------- Word files
W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' \
       'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
PARTS = {
    '[Content_Types].xml':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.'
        'wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.'
        'wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.'
        'wordprocessingml.settings+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties'
        '+xml"/></Types>',
    '_rels/.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
        'officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/'
        'core-properties" Target="docProps/core.xml"/></Relationships>',
    'word/_rels/document.xml.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" '
        'Target="settings.xml"/></Relationships>',
    'word/styles.xml':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles %s><w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/>'
        '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/>'
        '</w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="character" w:default="1" '
        'w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/>'
        '<w:semiHidden/></w:style></w:styles>' % W_NS,
    'word/settings.xml':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings %s><w:defaultTabStop w:val="720"/>'
        '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" '
        'w:val="15"/></w:compat></w:settings>' % W_NS,
    'docProps/core.xml':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.'
        'openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">'
        '<dc:title>Citeranto probe (made-up references)</dc:title></cp:coreProperties>',
}


def esc(s):
    return html.escape(s, quote=False)


def para(text, field=''):
    if not field:
        return '<w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>' % esc(text)
    return '<w:p><w:r><w:t xml:space="preserve">%s </w:t></w:r>%s<w:r><w:t>.</w:t></w:r></w:p>' % (esc(text), field)


def field(instr, shown):
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">%s</w:instrText>'
            '</w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t xml:space="preserve">%s</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>') % (esc(instr), esc(shown))


def write_docx(path, title, paras):
    body = para(title) + ''.join(paras)
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document %s><w:body>%s<w:sectPr>'
           '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
           'w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>') % (W_NS, body)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, text in PARTS.items():
            z.writestr(name, text)
        z.writestr('word/document.xml', doc)


# ---------------------------------------------------------------------------------------------- the references
# one value per CSL variable; {c} is the probe code (Z05), so that each value can be traced
ZVALUES = {
    'container-title': 'Container {c}', 'collection-title': 'Series {c}', 'publisher': 'Publisher {c}',
    'publisher-place': 'Place {c}', 'volume': '12', 'issue': '3', 'page': '45-67', 'number': 'N-{c}-42',
    'edition': '2', 'number-of-pages': '320', 'number-of-volumes': '4', 'section': 'S-7', 'chapter-number': 'C-9',
    'collection-number': '9', 'part-number': '6', 'part-title': 'Part title {c}', 'genre': 'Genre {c}',
    'medium': 'Medium {c}', 'dimensions': '90 min', 'scale': '1:50000', 'ISBN': '978-0-00-000000-2',
    'ISSN': '1234-5679', 'archive': 'Archive {c}', 'archive_location': 'Box 3', 'call-number': 'CN 1.2',
    'source': 'Catalog {c}', 'language': 'en', 'event-title': 'Event {c}', 'event-place': 'Event place {c}',
    'authority': 'Authority {c}', 'references': 'References {c}', 'status': 'Status {c}', 'version': '1.2.3',
    'original-date': {'date-parts': [[1999]]}, 'original-publisher': 'Original publisher {c}',
    'original-publisher-place': 'Original place {c}', 'submitted': {'date-parts': [[2020, 1, 2]]},
    'PMID': '12345678', 'PMCID': 'PMC1234567', 'journalAbbreviation': 'J. Abbr. {c}'}


def zotero_items():
    """(code, Zotero item type, CSL item, item address): one of each Zotero item type, every field filled in."""
    out = []
    for i, zt in enumerate(sorted(cs.ZOTERO_VARS), 1):
        c = 'Z%02d' % i
        texts, people = cs.ZOTERO_VARS[zt].split('|')
        d = {'type': cs.ZOTERO_CSL_TYPE[zt], 'title': 'ZZPROBE %s %s' % (c, zt),
             'issued': {'date-parts': [[2021, 5, 17]]}, 'accessed': {'date-parts': [[2026, 1, 9]]},
             'URL': 'https://example.org/zzprobe/%s' % c.lower(), 'DOI': '10.99999/zzprobe.%s' % c.lower(),
             'abstract': 'Abstract %s' % c, 'title-short': 'ZZPROBE %s short' % c, 'note': 'Extra %s' % c}
        for v in texts.split():
            x = ZVALUES[v]
            d[v] = x.format(c=c) if isinstance(x, str) else x
        if 'journalAbbreviation' in d:
            d['container-title-short'] = d['journalAbbreviation']
        for role in people.split() or ['author']:
            d[role] = [{'family': 'Fam' + re.sub(r'[^A-Za-z]', '', role.title()), 'given': 'G.'}]
        out.append((c, zt, d, 'http://zotero.org/users/local/zzprobe/items/ZZPR%04d' % i))
    return out


# the seven reference types of newer EndNote versions; their numbers in EndNote XML are not documented
# (zzprobe_endnote_types.xml finds them out): Citeranto reads them by name
NEWER = ('Discussion Forum', 'Interview', 'Multimedia Application', 'Podcast', 'Press Release', 'Social Media',
         'Television Episode')
EN_VALUES = {'pub-location': 'Place {c}', 'publisher': 'Publisher {c}', 'volume': '12', 'num-vols': '4',
             'number': 'N-{c}-42', 'pages': '45-67', 'section': 'S-7', 'edition': '2nd', 'work-type': 'Work type {c}',
             'isbn': '978-0-00-000000-2', 'orig-pub': 'Original pub {c}', 'reviewed-item': 'Reviewed {c}',
             'call-num': 'CN 1.2', 'accession-num': 'ACC-{c}', 'label': 'Label {c}', 'reprint-edition': 'Reprint {c}',
             'secondary-volume': 'SV-1', 'issue': 'I-5', 'custom1': 'C1 {c}', 'custom2': 'C2 {c}',
             'custom3': 'C3 {c}', 'custom4': 'C4 {c}', 'custom5': 'C5 {c}', 'custom6': 'C6 {c}', 'custom7': 'C7 {c}',
             'remote-database-name': 'Database {c}', 'remote-database-provider': 'Provider {c}'}
EN_TITLES = {'secondary-title': 'Secondary {c}', 'tertiary-title': 'Tertiary {c}', 'alt-title': 'Alt {c}',
             'short-title': 'Short {c}', 'translated-title': 'Translated {c}'}
EN_ROLES = {'authors': 'Aut, A.', 'secondary-authors': 'Sec, B.', 'tertiary-authors': 'Ter, C.',
            'subsidiary-authors': 'Sub, D.', 'translated-authors': 'Tra, E.'}


def st(x):
    return '<style face="normal" font="default" size="100%%">%s</style>' % esc(x)


def endnote_records():
    """(code, EndNote type, record XML): one of each EndNote reference type, every field it has filled in."""
    out = []
    for i, T in enumerate(sorted(set(cs.EN_TYPE_NUM) | set(NEWER)), 1):
        c = 'N%02d' % i
        spec = cs.en_spec(T)
        has = lambda el: spec.get(el, '') is not None
        num = cs.EN_TYPE_NUM.get(T, 13)
        rec = ['<record><database name="zzprobe.enl" path="zzprobe.enl">zzprobe.enl</database><source-app '
               'name="EndNote" version="22">EndNote</source-app><rec-number>%d</rec-number><foreign-keys><key app="EN" '
               'db-id="zzprobe">%d</key></foreign-keys><ref-type name="%s">%d</ref-type>' % (9000 + i, 9000 + i, T,
                                                                                          num)]
        org = lambda r: str(spec.get(r) or '').startswith('org:')
        rec.append('<contributors>%s</contributors>' % ''.join(
            '<%s><author>%s</author></%s>' % (r, st('Office %s,' % c if org(r) else x), r)
            for r, x in EN_ROLES.items() if has(r)))
        titles = {k: x.format(c=c) for k, x in EN_TITLES.items() if has(k)}
        title = 'ZZPROBE %s %s' % (c, T)
        if T == 'Television Episode':        # its Title is the series, its Episode Title (Secondary Title) the episode
            title, titles['secondary-title'] = 'Series %s' % c, title
        rec.append('<titles><title>%s</title>%s</titles>' % (st(title), ''.join(
            '<%s>%s</%s>' % (k, st(x), k) for k, x in titles.items())))
        if T in ('Journal Article', 'Electronic Article', 'Magazine Article', 'Newspaper Article'):
            rec.append('<periodical><full-title>%s</full-title><abbr-1>%s</abbr-1></periodical>'
                       % (st(titles.get('secondary-title', 'Journal %s' % c)), st(titles.get('alt-title', 'J. %s' % c))))
        vals = dict(EN_VALUES)
        if T == 'Web Page':                  # its Volume and Number are the access year and date
            vals.update({'volume': '2026', 'number': 'January 9'})
        if spec.get('edition') == 'version':
            vals['edition'] = '2.1'
        for k, x in vals.items():
            if has(k):
                rec.append('<%s>%s</%s>' % (k, st(x.format(c=c)), k))
        rec.append('<keywords><keyword>%s</keyword></keywords>' % st('zzprobe keyword %s' % c))
        rec.append('<dates><year>%s</year>%s</dates>' % (st('2021'), '<pub-dates><date>%s</date></pub-dates>'
                                                         % st('May 17') if has('date') else ''))
        rec.append('<electronic-resource-num>%s</electronic-resource-num>' % st('10.99999/zzprobe.%s' % c.lower()))
        rec.append('<abstract>%s</abstract><notes>%s</notes><language>%s</language>'
                   % (st('Abstract %s' % c), st('Notes %s' % c), st('en')))
        rec.append('<urls><related-urls><url>%s</url></related-urls></urls>'
                   % st('https://example.org/zzprobe/%s' % c.lower()))
        if T != 'Web Page':
            rec.append('<access-date>%s</access-date>' % st('2026-01-09'))
        rec.append('</record>')
        out.append((c, T, ''.join(rec)))
    return out


def type_records():
    """Records for EndNote's import: one for each reference type number (no name), and one for each newer type
    name, given the number of Generic (13): does EndNote go by the number or by the name?"""
    rec = ('<record><ref-type%s>%d</ref-type><contributors><authors><author>Rivera, Ana</author></authors>'
           '</contributors><titles><title>%s</title></titles><dates><year>2020</year></dates></record>')
    out = [rec % ('', n, 'ZZPROBE T%02d' % n) for n in range(81)]
    out += [rec % (' name="%s"' % esc(T), 13, 'ZZPROBE TN %s' % T) for T in NEWER]
    return '<?xml version="1.0" encoding="UTF-8"?><xml><records>%s</records></xml>' % ''.join(out)


def write(folder):
    os.makedirs(folder, exist_ok=True)
    z = zotero_items()
    paras = []
    for c, zt, d, uri in z:
        obj = {'citationID': 'zzprobe%s' % c, 'properties': {'formattedCitation': '(%s)' % c, 'plainCitation':
                                                             '(%s)' % c, 'noteIndex': 0},
               'citationItems': [{'id': 9000 + int(c[1:]), 'uris': [uri], 'itemData': dict(d, id=9000 + int(c[1:]))}],
               'schema': 'https://github.com/citation-style-language/schema/raw/master/csl-citation.json'}
        paras.append(para('A Zotero %s' % zt, field(' ADDIN ZOTERO_ITEM CSL_CITATION ' + json.dumps(obj), '(%s)' % c)))
    write_docx(os.path.join(folder, 'zzprobe_zotero.docx'), 'Citeranto probe: one Zotero citation of each Zotero '
               'item type (made-up references).', paras)
    e = endnote_records()
    paras = []
    for c, T, x in e:
        r = ET.fromstring(x)
        first = (r.findtext('contributors/authors/author/style') or 'Office %s' % c).split(',')[0]
        cite = '<EndNote><Cite><Author>%s</Author><Year>2021</Year><RecNum>%s</RecNum><DisplayText>(%s)</DisplayText>' \
               '%s</Cite></EndNote>' % (esc(first), r.findtext('rec-number'), c, x)
        paras.append(para('An EndNote %s' % T, field(' ADDIN EN.CITE ' + cite, '(%s)' % c)))
    write_docx(os.path.join(folder, 'zzprobe_endnote.docx'), 'Citeranto probe: one EndNote citation of each EndNote '
               'reference type (made-up references).', paras)
    with open(os.path.join(folder, 'zzprobe_endnote_types.xml'), 'w', encoding='utf-8') as f:
        f.write(type_records())
    for name in ('zzprobe_zotero.docx', 'zzprobe_endnote.docx', 'zzprobe_endnote_types.xml'):
        print('Written:', os.path.join(folder, name))
    print('%d Zotero item types (ZZPROBE Z01 ... Z%02d), %d EndNote reference types (N01 ... N%02d), and reference '
          'type numbers 0 to 80 (T00 ... T80) and %d type names (TN ...).' % (len(z), len(z), len(e), len(e),
                                                                              len(NEWER)))


# ---------------------------------------------------------------------------------------------- reading back
def norm(x):
    return re.sub(r'[\s.,;:()\[\]"\'-]+', ' ', cs.fold(cs.plain(str(x)))).strip()


def code_of(text):
    m = PROBE.search(cs.plain(text or ''))
    return m.group(1).strip() if m else None


def record_values(rec):
    """An EndNote XML record as [(field, text)]: people one by one, titles, dates, links, the other fields."""
    out = []
    parent = {c: p for p in rec.iter() for c in p}
    for el in rec.iter():
        if el.tag in ('style', 'record', 'xml', 'records') or len([c for c in el if c.tag != 'style']):
            continue
        if el.tag in ('ref-type', 'rec-number', 'database', 'source-app', 'key', 'research-notes'):
            continue
        text = cs.clean(''.join(el.itertext()))
        if not text:
            continue
        path = el.tag
        p = parent.get(el)
        while p is not None and p.tag not in ('record',):
            if p.tag not in ('style',):
                path = p.tag + '/' + path
            p = parent.get(p)
        path = re.sub(r'^(contributors|titles|dates|urls)/', '', path).replace('related-urls/', '')
        out.append((path, text))
    return out


def trace(sent, got, skip=()):
    """For each (field, value) sent: where in got ([(field, value)]) the value is. Returns lines."""
    lines, lost = [], []
    for f, x in sent:
        if f in skip or not norm(x):
            continue
        n = norm(x)
        exact = sorted({g for g, y in got if norm(y) == n})
        near = sorted({g for g, y in got if len(n) >= 6 and n in norm(y)}) if not exact else []
        where = exact or near
        if not where:
            lost.append(f)
        elif f not in where:
            lines.append('%s -> %s%s' % (f, ' & '.join(where), '' if exact else ' (in a longer text)'))
    if lost:
        lines.append('NOT KEPT: ' + ', '.join(lost))
    return lines


def read_endnote(export, sent_xml):
    recs = list(ET.parse(export).getroot().iter('record'))
    got = {}
    for r in recs:
        t = ' '.join(cs.clean(''.join(r.find(k).itertext())) for k in ('titles/title', 'titles/secondary-title')
                     if r.find(k) is not None)
        c = code_of(t)
        if c:
            got.setdefault(c, []).append(r)
    rt = lambda r: (r.find('ref-type').get('name'), r.find('ref-type').text) if r.find('ref-type') is not None \
        else ('?', '?')
    types = sorted(c for c in got if c.startswith('T'))
    if types:
        print('== EndNote reference type numbers (zzprobe_endnote_types.xml), as EndNote exported them')
        for c in types:
            for r in got[c]:
                name, num = rt(r)
                sent = c[3:] if c.startswith('TN ') else 'number %s' % c[1:]
                print('   %-28s -> %s (%s)' % (sent, name, num))
    if sent_xml:
        print('== EndNote: what came back of %s' % os.path.basename(sent_xml))
        sent = {code_of(cs.clean(''.join(r.find('titles/title').itertext()))): r
                for r in ET.parse(sent_xml).getroot().iter('record') if r.find('titles/title') is not None}
        for c in sorted(k for k in sent if k):
            s = sent[c]
            if c not in got:
                print('%s %s: NOT IN THE EXPORT' % (c, rt(s)[0]))
                continue
            g = got[c][0]
            head = '%s %s' % (c, rt(s)[0]) + ('' if rt(s) == rt(g) else ' -> EXPORTED AS %s (%s)' % rt(g))
            if len(got[c]) > 1:
                head += ' (%d records)' % len(got[c])
            same_notes = cs.clean(''.join(s.find('research-notes').itertext()) if s.find('research-notes') is not None
                                  else '') == cs.clean(''.join(g.find('research-notes').itertext())
                                                       if g.find('research-notes') is not None else '')
            lines = trace(record_values(s), record_values(g)) + ([] if same_notes else ['Research Notes changed'])
            print(head + (':' if lines else ': all kept'))
            for x in lines:
                print('   ' + x)


def csl_values(d):
    """A CSL item as [(variable, value)] (people one by one, dates as the year), and its Extra lines as
    [(variable, value, line)]."""
    out = []
    for k, x in d.items():
        if k in ('id', 'type', 'note'):
            continue
        if k in cs.CSL_NAME_VARS:
            out += [(k, cs.name_line(p)) for p in cs.csl_names(d, k)]
        elif k in cs.CSL_DATES:
            y = cs.csl_date(x)
            if y[0]:
                out.append((k, str(y[0])))
        else:
            out.append((k, cs.clean(str(x))))
    lines = []
    for line in (d.get('note') or '').split('\n'):
        m = re.match(r'([A-Za-z][\w -]*?):\s*(.+)$', line.strip())
        if m and not line.startswith('[citeranto:'):
            lines.append((m.group(1), m.group(2), line.strip()))
    return out, lines


def read_zotero(csv_path, sent_json):
    with open(csv_path, encoding='utf-8-sig', newline='') as f:
        rows = list(csv.DictReader(f))
    got = {}
    for row in rows:
        c = code_of(row.get('Title') or '')
        if c:
            got[c] = row
    print('== Zotero: %d ZZPROBE items in %s' % (len(got), os.path.basename(csv_path)))
    if not sent_json:
        for c in sorted(got):
            print('   %s: %s' % (c, got[c].get('Item Type')))
        return
    with open(sent_json, encoding='utf-8') as f:
        sent = {code_of(d.get('title')): d for d in json.load(f)}
    where = {}                   # CSL variable -> {CSV column: number of items}
    for c in sorted(k for k in sent if k):
        d = sent[c]
        lines_type = re.findall(r'^type:\s*(\S+)', d.get('note') or '', re.M)
        want = lines_type[-1] if lines_type and lines_type[-1] in cs.ZOTERO_VARS else cs.zotero_import_type(d)
        if c not in got:
            print('%s %s: NOT IN THE EXPORT' % (c, want))
            continue
        row = got[c]
        cols = [(k, v) for k, v in row.items() if k and v and k not in ('Key', 'Date Added', 'Date Modified',
                                                                       'Extra')]
        extra = norm(row.get('Extra') or '')
        fields, lines = csl_values(d)
        lost, moved, dropped = [], [], []
        for f, x in fields:
            n = norm(x)
            hits = [k for k, v in cols if norm(v) == n or (len(n) >= 6 and n in norm(v))]
            if not hits and (n == extra or (len(n) >= 6 and n in extra)):
                hits = ['Extra']
            if not hits:
                lost.append(f)
            for k in hits:
                where.setdefault(f, {})
                where[f][k] = where[f].get(k, 0) + 1
        for f, x, line in lines:
            if norm(line) in extra:
                continue                                   # kept in Extra, as sent
            n = norm(x)
            hits = [k for k, v in cols if norm(v) == n or (len(n) >= 6 and n in norm(v))]
            if hits:
                moved.append('%s -> %s' % (f, ' & '.join(hits)))
                for k in hits:
                    where.setdefault('Extra "%s:"' % f, {})
                    where['Extra "%s:"' % f][k] = where['Extra "%s:"' % f].get(k, 0) + 1
            else:
                dropped.append(f)
        out = (['NOT KEPT: ' + ', '.join(lost)] if lost else []) + (
            ['Extra lines Zotero made fields: ' + '; '.join(moved)] if moved else []) + (
            ['Extra lines GONE: ' + ', '.join(dropped)] if dropped else [])
        print('%s %s%s%s' % (c, row.get('Item Type'), '' if row.get('Item Type') == want else
                             ' (Citeranto expected %s)' % want, ':' if out else ': all kept'))
        for x in out:
            print('   ' + x)
    print('== Zotero: the CSV column each value was found in (variable: column (items))')
    for f in sorted(where):
        print('   %-24s %s' % (f, ', '.join('%s (%d)' % kv for kv in sorted(where[f].items(), key=lambda kv: -kv[1]))))


def read_docx(path):
    doc = cs.Docx(path)
    reader = cs.Reader(doc)
    kinds = {}
    for c in reader.cites:
        kinds[c.source] = kinds.get(c.source, 0) + 1
    text = '\n'.join(cs.visible_text(p) for p in re.findall(r'<w:p\b.*?</w:p>', doc.read('word/document.xml'), re.S))
    temp = re.findall(r'\{[^{}]*#\d+[^{}]*\}', text)
    print('== %s: citations %s; temporary EndNote citations left: %d; bibliography: %s' % (
        os.path.basename(path), ', '.join('%s %d' % kv for kv in sorted(kinds.items())) or 'none', len(temp),
        ', '.join(b.source for b in reader.bibs) or 'none'))
    for line in text.split('\n'):
        c = code_of(line)
        if c and not line.startswith(('A Zotero ', 'An EndNote ')):
            print('   ' + cs.short(cs.clean(line), 230))


def read(paths):
    xmls, jsons, csvs, docs = [], [], [], []
    for p in paths:
        ext = os.path.splitext(p)[1].lower()
        {'.xml': xmls, '.json': jsons, '.csv': csvs, '.docx': docs, '.docm': docs}.get(ext, []).append(p)
    ours = [p for p in xmls if 'name="Citeranto"' in open(p, encoding='utf-8', errors='replace').read(4000)]
    exports = [p for p in xmls if p not in ours]
    for p in exports:
        read_endnote(p, ours[0] if ours else None)
    for p in csvs:
        read_zotero(p, jsons[0] if jsons else None)
    for p in docs:
        read_docx(p)


if __name__ == '__main__':
    if len(sys.argv) >= 2 and sys.argv[1] == 'write':
        write(sys.argv[2] if len(sys.argv) > 2 else '.')
    elif len(sys.argv) >= 3 and sys.argv[1] == 'read':
        read(sys.argv[2:])
    else:
        print(__doc__)

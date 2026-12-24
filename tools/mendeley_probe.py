"""Find out what Mendeley Reference Manager keeps when it imports EndNote XML, RIS and BibTeX.

    python mendeley_probe.py write [folder]    writes citeranto_probe.xml, .ris and .bib: the same made-up
                                               references in each format; every title starts with "ZZPROBE E01"
                                               (E = EndNote XML, R = RIS, B = BibTeX; 01 = the case)
    python mendeley_probe.py read probe.docx   reads a Word file in which they were all inserted with Mendeley
                                               Cite, and prints field by field what each format brought through

Cases 13 and up are rarer reference types (laws, a court case, a patent, a film and a TV episode, a talk, an e-mail,
a map ...), in EndNote XML only: which Mendeley type each EndNote type becomes, and which fields it keeps.

What one run with Mendeley Reference Manager showed (December 2026) is in citeranto.py, at mendeley_view.

1. Mendeley Reference Manager: + Add references > Import library > EndNote XML: citeranto_probe.xml; then the same with
   RIS (citeranto_probe.ris) and BibTeX (citeranto_probe.bib).
2. Word: a new document; References > Mendeley Cite; search ZZPROBE; tick every reference; Insert citation.
   Save it as probe.docx.
3. Run "read" on probe.docx.
4. In Mendeley: search ZZPROBE, select all, Delete; then empty the Trash.

The references are made up (DOIs with the unregistered prefix 10.99999), so Mendeley's catalog cannot fill in or
change anything. Nothing here is sent anywhere."""
import html
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

FMTS = (('E', 'EndNote XML'), ('R', 'RIS'), ('B', 'BibTeX'))
A1 = [('Rivera', 'Ana'), ('van den Burg', 'Jan')]
ED = [('Lindqvist', 'Eva'), ('Moreau', 'Luc')]
ACC = '2026-11-02'

# case: (what it tests, fields). Field names are CSL's; "editor_as" says how the editors are written.
CASES = [
    ('01', 'journal article: italics as <i>, access date, full date, abbreviation, short title', dict(
        type='article-journal', author=A1, title='Card printing in <i>two colours</i> by hand',
        container='Journal of Probe Studies', abbr='J. Probe Stud.', volume='12', issue='3', page='45-67',
        issued='2021-05-17', DOI=True, ISSN='1234-5678', URL=True, accessed=ACC, language='en',
        keyword='zzprobe keyword', short='ZZPROBE %s01 short title')),
    ('02', 'web page without author: website, date, access date', dict(
        type='webpage', title='Probe Sticker Catalogue', container='Probe Stationers', URL=True,
        issued='2026-03-04', accessed=ACC)),
    ('03', 'dataset as Dataset: repository, DOI, version, access date', dict(
        type='dataset', author=[('Okafor', 'Chidi')], title='Paper thickness at test tables',
        publisher='Zenodo', DOI=True, version='2.1', issued='2025', accessed=ACC)),
    ('04', 'dataset as a web page: the repository as website, the DOI as link', dict(
        type='webpage', author=[('Okafor', 'Chidi')], title='Paper thickness, second release',
        container='Zenodo', URL='doi', issued='2025')),
    ('05', 'software as Computer Program: version, publisher', dict(
        type='software', author=[('Mori', 'Ken')], title='probetool: a command-line checker', version='1.4.0',
        publisher='Zenodo', DOI=True, URL=True, issued='2026')),
    ('06', 'edited book as Edited Book: editors, series, edition, ISBN', dict(
        type='book', editor=ED, editor_as='authors', title='Envelopes of the world', publisher='Probe Press',
        place='Sampleton', ISBN='978-0-00-000006-0', series='Probe Series in Stationery', series_number='7',
        edition='2nd', issued='2016')),
    ('07', 'edited book as Book with the editors as editors', dict(
        type='book', editor=ED, editor_as='editors', title='Envelopes, a second volume',
        publisher='Probe Press', place='Sampleton', ISBN='978-0-00-000007-0', series='Probe Series in Stationery',
        issued='2017')),
    ('08', 'thesis: university, thesis type, place', dict(
        type='thesis', author=[('Haddad', 'Lina')], title='Paper clips, pins and other small things',
        publisher='Probe University', genre='PhD dissertation', place='Probe City', URL=True, issued='2020')),
    ('09', 'report: institution, report number, report type, place', dict(
        type='report', author=[('Novik', 'Petr')], title='Report on office paper',
        publisher='Probe Agency', number='TR-0042', genre='Technical report', place='Probe City', URL=True,
        issued='2019')),
    ('10', 'book section: editors, book, pages, edition, ISBN; italics as the format\'s own markup', dict(
        type='chapter', author=[('Tanaka', 'Yui')], editor=ED, editor_as='editors',
        title='Uses of <i>coloured paper</i> in city offices', container='Handbook of Probe Methods',
        publisher='Probe Press', place='Sampleton', page='101-120', edition='3rd', ISBN='978-0-00-000010-0', DOI=True,
        issued='2018', native_italics=True)),
    ('11', 'Short Title of exactly 50 characters (kept?)', dict(
        type='article-journal', author=[('Silva', 'Rui')], title='A study with a fifty character short title',
        container='Journal of Probe Studies', issued='2022', short='ZZPROBE %s11 ' + 'x' * 38)),
    ('12', 'Short Title of 51 characters (is the reference dropped?)', dict(
        type='article-journal', author=[('Silva', 'Rui')], title='A study with a fifty-one character short title',
        container='Journal of Probe Studies', issued='2022', short='ZZPROBE %s12 ' + 'x' * 39)),
]

# Rarer types, EndNote XML only: (case, what it tests, EndNote type, its number, EndNote fields, what was sent as CSL)
P1 = [('Rivera', 'Ana')]
RARE = [
    ('13', 'Statute: code, title number, act number, section, date', 'Statute', 31, dict(
        title='Sample Probe Act', **{'secondary-title': 'Probe Code', 'volume': '7', 'number': '99-9999',
                                    'section': '201', 'year': '1985', 'date': 'April 2'}),
     dict(**{'container-title': 'Probe Code', 'volume': '7', 'number': '99-9999', 'section': '201',
             'issued': '1985-04-02'})),
    ('14', 'Case: court, reporter, volume, first page, date decided', 'Case', 7, dict(
        title='Rivera v. Probe Board', publisher='Probe Supreme Court', volume='12', pages='345',
        **{'secondary-title': 'Probe Reports', 'year': '1990', 'date': 'April 3'}),
     dict(**{'authority': 'Probe Supreme Court', 'container-title': 'Probe Reports', 'volume': '12', 'page': '345',
             'issued': '1990-04-03'})),
    ('15', 'Bill: number, code, legislative body, session', 'Bill', 4, dict(
        title='Probe Stationery Bill', number='1234', edition='12th', **{'secondary-title': 'P.B.',
        'tertiary-title': 'House of Probes', 'year': '2001'}),
     dict(**{'number': '1234', 'container-title': 'P.B.', 'authority': 'House of Probes', 'issued': '2001'})),
    ('16', 'Hearing: committee, legislative body, number, publisher, place', 'Hearing', 14, dict(
        title='Review of probe stationery', number='12-34', publisher='Probe Printing Office',
        **{'secondary-title': 'Committee on Probes', 'tertiary-title': 'Probe Senate', 'pub-location': 'Probe City',
           'year': '2005'}),
     dict(**{'number': '12-34', 'publisher': 'Probe Printing Office', 'container-title': 'Committee on Probes',
             'authority': 'Probe Senate', 'publisher-place': 'Probe City', 'issued': '2005'})),
    ('17', 'Patent: inventors, number, issuing office, date', 'Patent', 25, dict(
        authors=P1, title='Pencil with a probe cap', number='US 1234567', publisher='Probe Patent Office',
        **{'pub-location': 'Probe City', 'year': '2018', 'date': 'March 6'}),
     dict(author=P1, number='US 1234567', publisher='Probe Patent Office', issued='2018-03-06')),
    ('18', 'Film or Broadcast: a film (director, distributor, medium)', 'Film or Broadcast', 21, dict(
        authors=[('Reyes', 'Marta')], title='Paper boats', publisher='Probe Pictures',
        **{'work-type': 'Film', 'pub-location': 'Probe City', 'year': '2019'}),
     dict(director=[('Reyes', 'Marta')], publisher='Probe Pictures', medium='Film', issued='2019')),
    ('19', 'Film or Broadcast: a TV episode (series, episode number, network, date)', 'Film or Broadcast', 21, dict(
        authors=[('Reyes', 'Marta')], title='Homecoming', number='12', publisher='Probe TV',
        **{'secondary-title': 'Night Shift', 'work-type': 'Television broadcast', 'year': '2019',
           'date': 'January 11'}),
     dict(**{'director': [('Reyes', 'Marta')], 'container-title': 'Night Shift', 'number': '12',
             'publisher': 'Probe TV', 'issued': '2019-01-11'})),
    ('20', 'Encyclopedia: an entry (what Citeranto writes for dictionary entries too)', 'Encyclopedia', 53, dict(
        authors=P1, title='Paper clip', publisher='Probe Press', volume='4', pages='211-213',
        **{'secondary-title': 'Encyclopedia of Probes', 'pub-location': 'Sampleton', 'year': '2017'}),
     dict(author=P1, **{'container-title': 'Encyclopedia of Probes', 'publisher': 'Probe Press', 'volume': '4',
                        'page': '211-213', 'issued': '2017'})),
    ('21', 'Conference Proceedings: a paper (proceedings, pages, publisher)', 'Conference Proceedings', 10, dict(
        authors=P1, title='Counting stickers in large boxes', pages='33-40', publisher='Probe Society',
        **{'secondary-title': 'Proceedings of the Probe Meeting', 'pub-location': 'Probe City', 'year': '2021'}),
     dict(author=P1, **{'container-title': 'Proceedings of the Probe Meeting', 'page': '33-40',
                        'publisher': 'Probe Society', 'issued': '2021'})),
    ('22', 'Conference Proceedings: a talk (what Citeranto writes for a presentation)', 'Conference Proceedings',
     10, dict(authors=P1, title='Stickers and stamps (talk)', **{'secondary-title': 'Annual Probe Meeting',
                                                             'pub-location': 'Probe City', 'year': '2022',
                                                             'date': 'June 3'}),
     dict(author=P1, **{'container-title': 'Annual Probe Meeting', 'publisher-place': 'Probe City',
                        'issued': '2022-06-03'})),
    ('23', 'Magazine Article: magazine, issue, pages, full date', 'Magazine Article', 19, dict(
        authors=P1, title='Why the pencils got shorter', number='7', pages='20-25', volume='88',
        **{'secondary-title': 'Probe Monthly', 'year': '2020', 'date': 'July 1'}),
     dict(author=P1, **{'container-title': 'Probe Monthly', 'issue': '7', 'page': '20-25', 'volume': '88',
                        'issued': '2020-07-01'})),
    ('24', 'Newspaper Article: newspaper, section, page, full date', 'Newspaper Article', 23, dict(
        authors=P1, title='City counts its pencils', section='B', pages='3',
        **{'secondary-title': 'The Daily Probe', 'pub-location': 'Probe City', 'year': '2023', 'date': 'May 4'}),
     dict(author=P1, **{'container-title': 'The Daily Probe', 'section': 'B', 'page': '3',
                        'issued': '2023-05-04'})),
    ('25', 'Generic: a preprint (repository as Secondary Title, DOI)', 'Generic', 13, dict(
        authors=P1, title='Stickers at work: a preprint', doi=True, **{'secondary-title': 'probeRxiv', 'year': '2024'}),
     dict(author=P1, **{'container-title': 'probeRxiv', 'DOI': True, 'issued': '2024'})),
    ('26', 'Generic: an e-mail (what Citeranto writes for personal communications)', 'Generic', 13, dict(
        authors=P1, title='Re: meeting plan', **{'work-type': 'Email', 'year': '2023', 'date': 'May 4'}),
     dict(author=P1, genre='Email', issued='2023-05-04')),
    ('27', 'Personal Communication (EndNote\'s own type): recipient, type, date', 'Personal Communication', 26,
     dict(authors=P1, title='Letter about pencils', **{'secondary-authors': [('Okafor', 'Chidi')],
                                                     'work-type': 'Letter', 'year': '2021', 'date': 'March 2'}),
     dict(author=P1, recipient=[('Okafor', 'Chidi')], genre='Letter', issued='2021-03-02')),
    ('28', 'Map: cartographer, scale, publisher', 'Map', 20, dict(
        authors=P1, title='Street map of Probe City', publisher='Probe Maps', **{
            'custom1': '1:50000', 'work-type': 'Map', 'year': '2016'}),
     dict(author=P1, scale='1:50000', publisher='Probe Maps', genre='Map', issued='2016')),
    ('29', 'Music: composer, album, label', 'Music', 61, dict(
        authors=P1, title='Song for pencils', publisher='Probe Records', **{
            'secondary-title': 'Paper Pieces', 'year': '2012'}),
     dict(composer=P1, **{'container-title': 'Paper Pieces', 'publisher': 'Probe Records', 'issued': '2012'})),
    ('30', 'Manuscript: type, place', 'Manuscript', 36, dict(
        authors=P1, title='Notes on pencils', **{'work-type': 'Unpublished manuscript', 'pub-location': 'Probe City',
                                               'year': '2010'}),
     dict(author=P1, genre='Unpublished manuscript', issued='2010')),
    ('31', 'Dictionary: an entry', 'Dictionary', 52, dict(
        title='Pencil', publisher='Probe Press', **{'secondary-title': 'Probe Dictionary', 'year': '2005'}),
     dict(**{'container-title': 'Probe Dictionary', 'publisher': 'Probe Press', 'issued': '2015'})),
    ('32', 'Conference Paper: a talk, conference name, place', 'Conference Paper', 47, dict(
        authors=P1, title='Stickers and stamps, again', **{'secondary-title': 'Annual Probe Meeting',
                                                        'pub-location': 'Probe City', 'year': '2023'}),
     dict(author=P1, **{'event-title': 'Annual Probe Meeting', 'event-place': 'Probe City', 'issued': '2023'})),
    ('33', 'Unpublished Work: institution, type', 'Unpublished Work', 34, dict(
        authors=P1, title='Pencil report draft', publisher='Probe University', **{'work-type': 'Working paper',
                                                                                 'year': '2019'}),
     dict(author=P1, publisher='Probe University', genre='Working paper', issued='2019')),
    ('34', 'Audiovisual Material: a video', 'Audiovisual Material', 3, dict(
        authors=P1, title='How pencils are made', publisher='Probe Video', **{'year': '2020'}),
     dict(author=P1, publisher='Probe Video', issued='2020')),
    ('35', 'Artwork: artist, medium', 'Artwork', 2, dict(
        authors=P1, title='Pencil on paper', **{'work-type': 'Oil on canvas', 'year': '1999'}),
     dict(author=P1, medium='Oil on canvas', issued='1999')),
]


def code(f, n):
    return 'ZZPROBE %s%s' % (f, n)


def doi(f, n):
    return '10.99999/zzprobe.%s%s' % (f.lower(), n)


def url(f, n, d):
    return 'https://doi.org/' + doi(f, n) if d.get('URL') == 'doi' else 'https://example.org/zzprobe/%s%s' % (
        f.lower(), n)


def title(f, n, d, markup):
    t = '%s %s' % (code(f, n), d['title'])
    if d.get('native_italics') and markup != 'html':
        t = re.sub(r'<i>(.*?)</i>', {'endnote': '\x00\\1\x01', 'latex': r'\\textit{\1}'}[markup], t)
    return t


def ymd(s):
    p = s.split('-')
    return p + [''] * (3 - len(p))


def short(f, n, d):
    return d['short'] % f if d.get('short') else ''


# ---------------------------------------------------------------------------------------------- EndNote XML
EN_TYPE = {'article-journal': ('Journal Article', 17), 'webpage': ('Web Page', 12), 'dataset': ('Dataset', 59),
           'software': ('Computer Program', 9), 'thesis': ('Thesis', 32), 'report': ('Report', 27),
           'chapter': ('Book Section', 5)}


def endnote(n, d):
    f = 'E'
    if d['type'] == 'book':
        rt = ('Edited Book', 28) if d.get('editor_as') == 'authors' else ('Book', 6)
    else:
        rt = EN_TYPE[d['type']]
    e = lambda s: html.escape(s, quote=False)
    out = ['<record><ref-type name="%s">%d</ref-type><contributors>' % rt]
    authors = d.get('author') or (d.get('editor') if d.get('editor_as') == 'authors' else [])
    if authors:
        out.append('<authors>%s</authors>' % ''.join('<author>%s, %s</author>' % (e(a), e(b)) for a, b in authors))
    if d.get('editor') and d.get('editor_as') == 'editors':
        out.append('<secondary-authors>%s</secondary-authors>' % ''.join(
            '<author>%s, %s</author>' % (e(a), e(b)) for a, b in d['editor']))
    out.append('</contributors><titles>')
    t = e(title(f, n, d, 'endnote'))
    if d.get('native_italics'):
        t = re.sub('\x00(.*?)\x01', '</style><style face="italic" font="default" size="100%">\\1</style>'
                   '<style face="normal" font="default" size="100%">', t)
        t = '<style face="normal" font="default" size="100%">' + t + '</style>'
    out.append('<title>%s</title>' % t)
    if d.get('container'):
        out.append('<secondary-title>%s</secondary-title>' % e(d['container']))
    if d.get('abbr'):
        out.append('<alt-title>%s</alt-title>' % e(d['abbr']))
    if d.get('series'):
        out.append('<tertiary-title>%s</tertiary-title>' % e(d['series']))
    if short(f, n, d):
        out.append('<short-title>%s</short-title>' % e(short(f, n, d)))
    out.append('</titles>')
    if d['type'] == 'article-journal':
        out.append('<periodical><full-title>%s</full-title>%s</periodical>' % (
            e(d['container']), '<abbr-1>%s</abbr-1>' % e(d['abbr']) if d.get('abbr') else ''))
    for k, el in (('page', 'pages'), ('volume', 'volume'), ('issue', 'number'), ('edition', 'edition')):
        if d.get(k):
            out.append('<%s>%s</%s>' % (el, e(d[k]), el))
    if d.get('version'):
        out.append('<edition>%s</edition>' % e(d['version']))
    if d.get('series_number'):
        out.append('<number>%s</number>' % e(d['series_number']))
    if d.get('keyword'):
        out.append('<keywords><keyword>%s</keyword></keywords>' % e(d['keyword']))
    y, m, dd = ymd(d['issued'])
    out.append('<dates><year>%s</year>%s</dates>' % (y, '<pub-dates><date>%s</date></pub-dates>' % (
        d['issued'] if n == '01' else '%s %d' % (('January February March April May June July August September '
                                                  'October November December').split()[int(m) - 1], int(dd)))
                                                     if m else ''))
    if d.get('place'):
        out.append('<pub-location>%s</pub-location>' % e(d['place']))
    if d.get('publisher'):
        out.append('<publisher>%s</publisher>' % e(d['publisher']))
    if d.get('ISSN') or d.get('ISBN') or d.get('number'):
        out.append('<isbn>%s</isbn>' % e(d.get('ISSN') or d.get('ISBN') or d.get('number')))
    if d.get('genre'):
        out.append('<work-type>%s</work-type>' % e(d['genre']))
    if d.get('DOI'):
        out.append('<electronic-resource-num>%s</electronic-resource-num>' % doi(f, n))
    if d.get('language'):
        out.append('<language>%s</language>' % e(d['language']))
    if d.get('URL'):
        out.append('<urls><related-urls><url>%s</url></related-urls></urls>' % e(url(f, n, d)))
    if d.get('accessed'):
        out.append('<access-date>%s</access-date>' % d['accessed'])
    out.append('</record>')
    return ''.join(out)


# ---------------------------------------------------------------------------------------------- RIS
RIS_TYPE = {'article-journal': 'JOUR', 'webpage': 'ELEC', 'dataset': 'DATA', 'software': 'COMP', 'thesis': 'THES',
            'report': 'RPRT', 'chapter': 'CHAP'}


def ris(n, d):
    f = 'R'
    ty = ('EDBOOK' if d.get('editor_as') == 'authors' else 'BOOK') if d['type'] == 'book' else RIS_TYPE[d['type']]
    out = [('TY', ty)]
    for a, b in d.get('author') or (d.get('editor') if d.get('editor_as') == 'authors' else []):
        out.append(('AU', '%s, %s' % (a, b)))
    if d.get('editor') and d.get('editor_as') == 'editors':
        tag = 'ED' if d['type'] == 'book' else 'A2'
        out += [(tag, '%s, %s' % (a, b)) for a, b in d['editor']]
    out.append(('TI', title(f, n, d, 'html')))
    if d.get('container'):
        out.append(('T2', d['container']))
    if d.get('abbr'):
        out.append(('J2', d['abbr']))
    if d.get('series'):
        out.append(('T3', d['series']))
    for k, tag in (('volume', 'VL'), ('issue', 'IS'), ('edition', 'ET'), ('version', 'ET'), ('publisher', 'PB'),
                   ('place', 'CY'), ('genre', 'M3'), ('language', 'LA'), ('keyword', 'KW')):
        if d.get(k):
            out.append((tag, d[k]))
    if d.get('series_number'):
        out.append(('IS', d['series_number']))
    if d.get('page'):
        a, _, b = d['page'].partition('-')
        out += [('SP', a)] + ([('EP', b)] if b else [])
    y, m, dd = ymd(d['issued'])
    out.append(('PY', y))
    if m:
        out.append(('DA', '%s/%s/%s' % (y, m, dd)))
    if d.get('ISSN') or d.get('ISBN') or d.get('number'):
        out.append(('SN', d.get('ISSN') or d.get('ISBN') or d.get('number')))
    if d.get('DOI'):
        out.append(('DO', doi(f, n)))
    if d.get('URL'):
        out.append(('UR', url(f, n, d)))
    if d.get('accessed'):
        out.append(('Y2', d['accessed'].replace('-', '/')))
    if short(f, n, d):
        out.append(('ST', short(f, n, d)))
    out.append(('ER', ''))
    return '\r\n'.join('%s  - %s' % kv for kv in out)


# ---------------------------------------------------------------------------------------------- BibTeX
BIB_TYPE = {'article-journal': 'article', 'webpage': 'online', 'dataset': 'dataset', 'software': 'software',
            'thesis': 'phdthesis', 'report': 'techreport', 'chapter': 'incollection'}


def bibtex(n, d):
    f = 'B'
    kind = ('book' if d.get('editor_as') == 'authors' else 'collection') if d['type'] == 'book' else \
        BIB_TYPE[d['type']]
    names = lambda ps: ' and '.join('%s, %s' % (a, b) for a, b in ps)
    out = []
    if d.get('author'):
        out.append(('author', names(d['author'])))
    if d.get('editor'):
        out.append(('editor', names(d['editor'])))
    out.append(('title', title(f, n, d, 'latex')))
    if d.get('container'):
        out.append(({'article-journal': 'journal', 'chapter': 'booktitle'}.get(d['type'], 'organization'),
                    d['container']))
    if d.get('abbr'):
        out.append(('shortjournal', d['abbr']))
    if d.get('series'):
        out.append(('series', d['series']))
    for k, field in (('volume', 'volume'), ('issue', 'number'), ('series_number', 'number'), ('edition', 'edition'),
                     ('version', 'version'), ('place', 'address'), ('genre', 'type'), ('language', 'language'),
                     ('keyword', 'keywords'), ('ISSN', 'issn'), ('ISBN', 'isbn'), ('number', 'number')):
        if d.get(k):
            out.append((field, d[k]))
    if d.get('publisher'):
        out.append(({'thesis': 'school', 'report': 'institution'}.get(d['type'], 'publisher'), d['publisher']))
    if d.get('page'):
        out.append(('pages', d['page'].replace('-', '--')))
    y, m, dd = ymd(d['issued'])
    out.append(('year', y))
    if m:
        out += [('month', str(int(m))), ('date', d['issued'])]
    if d.get('DOI'):
        out.append(('doi', doi(f, n)))
    if d.get('URL'):
        out.append(('url', url(f, n, d)))
    if d.get('accessed'):
        out.append(('urldate', d['accessed']))
    if short(f, n, d):
        out.append(('shorttitle', short(f, n, d)))
    return '@%s{zzprobe%s%s,\n%s\n}' % (kind, f, n, ',\n'.join('  %s = {%s}' % kv for kv in out))


def endnote_rare(n, typ, num, fields):
    """An EndNote XML record of a rarer type, its fields as given."""
    f = 'E'
    e = lambda s: html.escape(s, quote=False)
    names = lambda ps: ''.join('<author>%s, %s</author>' % (e(a), e(b)) for a, b in ps)
    out = ['<record><ref-type name="%s">%d</ref-type><contributors>' % (typ, num)]
    for role in ('authors', 'secondary-authors'):
        if fields.get(role):
            out.append('<%s>%s</%s>' % (role, names(fields[role]), role))
    out.append('</contributors><titles><title>%s %s</title>' % (code(f, n), e(fields['title'])))
    for k in ('secondary-title', 'tertiary-title'):
        if fields.get(k):
            out.append('<%s>%s</%s>' % (k, e(fields[k]), k))
    out.append('</titles>')
    if typ in ('Magazine Article', 'Newspaper Article'):
        out.append('<periodical><full-title>%s</full-title></periodical>' % e(fields['secondary-title']))
    for k in ('pages', 'volume', 'number', 'edition', 'section', 'custom1'):
        if fields.get(k):
            out.append('<%s>%s</%s>' % (k, e(fields[k]), k))
    out.append('<dates><year>%s</year>%s</dates>' % (fields['year'], '<pub-dates><date>%s</date></pub-dates>' % (
        fields['date']) if fields.get('date') else ''))
    for k in ('pub-location', 'publisher', 'work-type'):
        if fields.get(k):
            out.append('<%s>%s</%s>' % (k, e(fields[k]), k))
    if fields.get('doi'):
        out.append('<electronic-resource-num>%s</electronic-resource-num>' % doi(f, n))
    out.append('</record>')
    return ''.join(out)


def write(folder):
    os.makedirs(folder, exist_ok=True)
    xml = '<?xml version="1.0" encoding="UTF-8"?><xml><records>%s</records></xml>' % ''.join(
        [endnote(n, d) for n, _, d in CASES] + [endnote_rare(n, t, k, fl) for n, _, t, k, fl, _ in RARE])
    files = (('citeranto_probe.xml', xml), ('citeranto_probe.ris', '\r\n'.join(ris(n, d) for n, _, d in CASES) + '\r\n'),
             ('citeranto_probe.bib', '\n\n'.join(bibtex(n, d) for n, _, d in CASES) + '\n'))
    for name, text in files:
        with open(os.path.join(folder, name), 'w', encoding='utf-8', newline='') as fh:
            fh.write(text)
        print('Written:', os.path.join(folder, name))
    print('%d references in each, titles starting "ZZPROBE E01" ... "ZZPROBE B%s"; %d more rarer types in the EndNote '
          'XML file only ("ZZPROBE E%s" ... "ZZPROBE E%s").' % (len(CASES), CASES[-1][0], len(RARE), RARE[0][0],
                                                               RARE[-1][0]))


# ---------------------------------------------------------------------------------------------- read
SENT = {'title-short': 'short', 'container-title': 'container', 'container-title-short': 'abbr',
        'publisher-place': 'place', 'collection-title': 'series', 'page': 'page'}


def show_value(k, v):
    if isinstance(v, dict) and 'date-parts' in v:
        return '-'.join(str(x) for x in v['date-parts'][0])
    if isinstance(v, list):
        return '; '.join('%s, %s' % p if isinstance(p, tuple) else
                         ' '.join(x for x in (p.get('non-dropping-particle'), p.get('family')) if x) +
                         (', ' + p['given'] if p.get('given') else '') or p.get('literal', '') for p in v)
    return str(v)


def read(path):
    import citeranto as cs
    doc = cs.Docx(path)
    found, texts = {}, {}
    for part, _ in doc.story_parts():
        x = doc.read(part)
        for s in cs.scan_sdts(x):
            if not s[2].upper().startswith('MENDELEY_CITATION'):
                continue
            obj = cs.mendeley_tag_obj(s[2]) or {}
            for ci in obj.get('citationItems') or []:
                d = ci.get('itemData') or {}
                m = re.search(r'ZZPROBE ([ERB])(\d\d)', re.sub(r'<[^>]+>', '', d.get('title') or ''))
                if m:
                    found[m.groups()] = d
    bib = ''
    for part, _ in doc.story_parts():
        x = doc.read(part)
        for s in cs.scan_sdts(x):
            if s[2] == 'MENDELEY_BIBLIOGRAPHY':
                bib += x[s[3]:s[4]]
    for m in re.finditer(r'<w:p\b.*?</w:p>', bib, re.S):
        t = cs.clean(cs.visible_text(m.group(0)))
        c = re.search(r'ZZPROBE ([ERB])(\d\d)', t)
        if c:
            italic = [cs.clean(cs.visible_text(r)) for r in re.findall(r'<w:r\b(?:(?!</w:r>).)*?<w:i/>(?:(?!</w:r>).)*'
                                                                       r'</w:r>', m.group(0), re.S)]
            texts[c.groups()] = (t, [i for i in italic if i])
    print('Mendeley Cite references found: %d of %d' % (len(found), len(CASES) * len(FMTS) + len(RARE)))
    for n, what, sent in CASES:
        print('\n== %s %s' % (n, what))
        keys = []
        for f, _ in FMTS:
            for k in found.get((f, n), {}):
                if k not in keys and k not in ('id',):
                    keys.append(k)
        print('   %-22s %-28s | %s' % ('field', 'sent', ' | '.join('%-28s' % name for _, name in FMTS)))
        missing = [name for f, name in FMTS if (f, n) not in found]
        if missing:
            print('   NOT IN MENDELEY: %s' % ', '.join(missing))
        for k in keys:
            s = sent.get(SENT.get(k, k))
            s = show_value(k, s) if s is not None and not isinstance(s, bool) else ''
            row = []
            for f, _ in FMTS:
                v = found.get((f, n), {}).get(k)
                row.append('%-28s' % (show_value(k, v)[:28] if v not in (None, '', []) else '-'))
            print('   %-22s %-28s | %s' % (k, s[:28], ' | '.join(row)))
        for f, name in FMTS:
            if (f, n) in texts:
                t, it = texts[(f, n)]
                print('   %s bibliography: %s%s' % (f, t[:150], ('  [italic: %s]' % ', '.join(it)) if it else ''))
    for n, what, typ, _, _, sent in RARE:
        print('\n== %s %s' % (n, what))
        d = found.get(('E', n))
        if d is None:
            print('   NOT IN MENDELEY')
            continue
        print('   EndNote %s -> Mendeley Cite type %s' % (typ, d.get('type')))
        for k in sorted(set(sent) | set(d) - {'id', 'type', 'title'}):
            s = sent.get(k)
            s = show_value(k, s) if s is not None and not isinstance(s, bool) else ('(a DOI)' if s else '')
            v = d.get(k)
            print('   %-22s %-30s | %s' % (k, s[:30], show_value(k, v)[:40] if v not in (None, '', []) else '-'))
        if ('E', n) in texts:
            t, it = texts[('E', n)]
            print('   bibliography: %s%s' % (t[:150], ('  [italic: %s]' % ', '.join(it)) if it else ''))


if __name__ == '__main__':
    if len(sys.argv) >= 2 and sys.argv[1] == 'write':
        write(sys.argv[2] if len(sys.argv) > 2 else '.')
    elif len(sys.argv) == 3 and sys.argv[1] == 'read':
        read(sys.argv[2])
    else:
        print(__doc__)

"""Print the ZOTERO_VARS table for citeranto.py from Zotero's schema.json
(https://github.com/zotero/zotero-schema). Usage: python zotero_fields.py schema.json"""
import json, sys

COMMON = {'DOI', 'URL', 'abstract', 'accessed', 'citation-key', 'issued', 'license', 'note', 'title',
          'title-short'}
s = json.load(open(sys.argv[1], encoding='utf-8'))
csl = s['csl']
names = csl['names']
out = {}
for t in s['itemTypes']:
    zt = t['itemType']
    if zt in ('annotation', 'attachment', 'note'):
        continue
    fields = {f['field'] for f in t['fields']}
    base = {f['baseField']: f['field'] for f in t['fields'] if f.get('baseField')}
    ok = set()
    for var, flist in csl['fields']['text'].items():
        if var != 'shortTitle' and any(f in fields or f in base for f in flist):
            ok.add(var)
    for var, f in csl['fields']['date'].items():
        if f in fields or f in base:
            ok.add(var)
    who = {names[c['creatorType']] for c in t['creatorTypes'] if c['creatorType'] in names}
    if any(c.get('primary') and c['creatorType'] not in names for c in t['creatorTypes']):
        who.add('author')
    out[zt] = ' '.join(sorted(ok - COMMON)) + ' | ' + ' '.join(sorted(who - {'contributor'}))
print('# Zotero item type -> "CSL variables | CSL name variables" it can store, besides %s and contributor.'
      % ' '.join(sorted(COMMON)))
print('# Generated from Zotero schema.json version %s by tools/zotero_fields.py.' % s.get('version'))
print('ZOTERO_VARS = {')
for zt in sorted(out):
    print('    %r: %r,' % (zt, out[zt]))
print('}')
print('ZOTERO_TYPE_OF_CSL = {   # the Zotero item type Zotero\'s CSL import makes of each CSL type')
types = sorted(csl['types'].items())
line = '    '
for k, v in types:
    item = '%r: %r, ' % (k, v[0])
    if len(line) + len(item) > 112:
        print(line.rstrip())
        line = '    '
    line += item
print(line.rstrip())
print('}')
print('ZOTERO_CSL_TYPE = {   # the CSL type of each Zotero item type')
pairs = sorted((z, k) for k, v in csl['types'].items() for z in v)
line = '    '
for z, k in pairs:
    item = '%r: %r, ' % (z, k)
    if len(line) + len(item) > 112:
        print(line.rstrip())
        line = '    '
    line += item
print(line.rstrip())
print('}')

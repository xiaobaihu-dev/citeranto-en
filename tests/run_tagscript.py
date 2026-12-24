"""The tag script that to-zotero --tags writes, run with Node.js against a stand-in for Zotero's API
(run_reverse.py makes the script)."""
import os, sys, json, subprocess, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import WORK
B = os.path.join(WORK, 'reverse')
if not shutil.which('node'):
    print('SKIP: Node.js is not installed')
    sys.exit(0)
if not os.path.isfile(B + '/en_Zotero_tags.js'):
    print('SKIP: run run_reverse.py first')
    sys.exit(0)
js = open(B + '/en_Zotero_tags.js', encoding='utf-8').read()
# run the script against a mock of Zotero's API
mock = r'''
const store = [];
global.Zotero = {
  Libraries: { getAll: () => [{libraryID: 1}] },
  Search: function () { this.cond = null; this.addCondition = (f, op, v) => { this.cond = [f, op, v]; };
    this.search = async () => store.filter(i => i.libraryID === this.libraryID && (i.extra || '').includes(this.cond[2])).map(i => i.id); },
  Items: { getAsync: async ids => store.filter(i => ids.includes(i.id)) },
  URI: { getURIItem: async uri => store.find(i => i.uri === uri) || false },
};
function mk(id, extra, uri) { return { id, libraryID: 1, extra, uri, tags: new Set(['old']), saved: 0,
  getField(f) { return f === 'extra' ? this.extra : ''; },
  addTag(t) { if (this.tags.has(t)) return false; this.tags.add(t); return true; },
  async saveTx() { this.saved++; } }; }
const markers = MARKERS;
markers.forEach((m, i) => store.push(mk(i + 1, 'x\n[citeranto:' + m + '] Imported by Citeranto', null)));
(async () => {
  const run = new Function('return (async () => {' + SCRIPT + '})()');
  console.log(await run()); console.log(await run());
  for (const i of store) console.log(i.id, [...i.tags].sort().join(' | '), 'saved', i.saved);
})();
'''
markers = [k[7:] for k in json.loads(js.split('const tags = ')[1].split(';\nlet tagged')[0]) if k.startswith('marker:')]
open(B + '/mock.js', 'w').write(mock.replace('MARKERS', json.dumps(markers)).replace('SCRIPT', json.dumps(
    js.split('*/', 1)[1])))
m = subprocess.run(['node', B + '/mock.js'], capture_output=True, text=True, encoding='utf-8', errors='replace')
print('node:', (m.stdout + m.stderr).strip())


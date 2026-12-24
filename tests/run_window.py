"""The window: as soon as a Word file is chosen it says what the file holds (the line under "Word file" and the
box at the bottom), switches to the conversion that fits, greys out the Zotero options for files without Zotero
citations, and opens with a file given to it (one dropped onto citeranto.exe). Notes show only while the mouse is
over a (?) or an option, like tooltips on a web page. Needs tkinter and, on Linux, Xvfb."""
import os, re, sys, time, shutil, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK, hide_work

if not sys.platform.startswith('linux') or not shutil.which('Xvfb'):
    print('SKIP: needs Linux with Xvfb (a virtual screen), so that no real window opens')
    sys.exit()
try:
    import tkinter as tk
    from tkinter import ttk
except ImportError:
    print('SKIP: this Python has no tkinter')
    sys.exit()
LOOK, SRC = os.path.join(WORK, 'look'), os.path.join(WORK, 'sources')
if not os.path.isfile(os.path.join(LOOK, 'draft_EndNote.docx')):          # made by run_look.py
    subprocess.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'run_look.py')],
                   capture_output=True)
B = os.path.join(WORK, 'window')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)
for name in ('endnote.docx', 'draft_EndNote.docx', 'mixed.docx'):
    shutil.copy(os.path.join(LOOK, name), B)
for name in ('citavi.docx', 'gdocs.docx', 'word.docx', 'word_side.docx'):
    shutil.copy(os.path.join(SRC, name), B)
shutil.copy(os.path.join(LOOK, 'mixed.docx'), os.path.join(B, 'zotero.docx'))      # placeholder, replaced below
from harness import make_docx, zfield
make_docx(os.path.join(B, 'zotero.docx'), [zfield([(1, {'type': 'book', 'title': 'Pencils', 'author': [
    {'family': 'Smith', 'given': 'Jane'}], 'issued': {'date-parts': [[2020]]}, '_uri': 'http://zotero.org/users/1/items/B'},
    None)], display='(Smith, 2020)')])

if not os.environ.get('CS_WINDOW_CHILD'):
    # Drive the window in a child process: some Tk builds crash on a virtual screen before showing anything
    # (an Xlib/xcb problem of that build, not of this program); that is reported as a skip.
    r = subprocess.run([sys.executable, '-u', os.path.abspath(__file__)], capture_output=True, text=True,
                       encoding='utf-8', errors='replace', env=dict(os.environ, CS_WINDOW_CHILD='1'), timeout=600)
    if not r.stdout.strip() and (r.returncode < 0 or r.returncode == 134 or 'xcb' in r.stderr):
        print('SKIP: Tk crashed on the virtual screen before the window opened (a problem of this Tk build)')
    else:
        print(r.stdout + r.stderr, end='')
    sys.exit()
n = next(i for i in range(90, 140) if not os.path.exists('/tmp/.X11-unix/X%d' % i))
xvfb = subprocess.Popen(['Xvfb', ':%d' % n, '-screen', '0', '1280x1000x24', '-nolisten', 'tcp'],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
for _ in range(600):
    if os.path.exists('/tmp/.X11-unix/X%d' % n):
        break
    time.sleep(0.05)
os.environ['DISPLAY'] = ':%d' % n
err = None
for _ in range(100):                     # wait until the virtual screen accepts windows
    try:
        tk.Tk().destroy()
        err = None
        break
    except tk.TclError as e:
        err = e
        time.sleep(0.1)
if err:
    print('SKIP: Tk cannot start here (%s)' % str(err).strip().splitlines()[0])
    xvfb.terminate()
    sys.exit()
import citeranto as cs


def kids(w):
    out = []
    for c in w.winfo_children():
        out += [c] + kids(c)
    return out


def find(root, kind, start):
    return [w for w in kids(root) if isinstance(w, kind) and str(w.cget('text')).startswith(start)][0]


def session(steps, initial=None):
    """Open the window, run steps(root, ui) inside it, close it."""
    orig = tk.Tk

    def patched():
        root = orig()

        def go():
            entry = [w for w in kids(root) if isinstance(w, ttk.Entry)][0]
            info = [w for w in entry.master.winfo_children() if isinstance(w, ttk.Label)
                    and w.grid_info().get('row') == 1][0]
            ui = {'entry': entry, 'info': info,
                  'out': [w for w in kids(root) if isinstance(w, tk.Text)][0],
                  'zot': find(root, ttk.Label, 'For Zotero citations'),
                  'notes': find(root, ttk.Checkbutton, 'Zotero notes'),
                  'status': find(root, ttk.Label, '')}
            ui['status'] = [w for w in kids(root) if isinstance(w, ttk.Label) and
                            any(isinstance(b, ttk.Button) and str(b.cget('text')) == 'Run'
                                for b in w.master.winfo_children())][0]
            try:
                steps(root, ui)
            finally:
                root.destroy()
        root.after(200, go)
        return root
    tk.Tk = patched
    try:
        if not cs.gui(initial):
            print('The window did not open.')
    finally:
        tk.Tk = orig


def settle(root, ui, timeout=20):
    """Let the window check the file: wait until the line under "Word file" has stayed the same for 0.6 s."""
    t0 = last_change = time.time()
    last = None
    while time.time() - t0 < timeout:
        root.update()
        t = str(ui['info'].cget('text'))
        if t != last:
            last, last_change = t, time.time()
        if time.time() - t0 > 1.0 and t and not t.startswith('Checking') and time.time() - last_change > 0.6:
            return
        time.sleep(0.02)
    print('(still checking after %d s)' % timeout)


def show(root, ui, title):
    mode = [w for w in kids(root) if isinstance(w, ttk.Radiobutton) and w.instate(['selected'])
            and str(w.cget('text')).startswith(('Convert', 'Compare', 'Show'))][0]
    colour = {v: k for k, v in cs.GUI_COLOURS.items()}.get(str(ui['info'].cget('foreground')), '?')
    print('---', title)
    print('task:   ', str(mode.cget('text')).split('  -  ')[0])
    print('line:   [%s] %s' % (colour, hide_work(str(ui['info'].cget('text')))))
    print('Zotero options:', 'greyed out' if ui['notes'].instate(['disabled']) else 'on', '|',
          str(ui['zot'].cget('text')))
    box = ui['out'].get('1.0', 'end').strip().splitlines()
    print('box:    ' + ('\n        '.join(hide_work(x)[:150] for x in box[:4]) if box else '(empty)'))
    print('status: ' + str(ui['status'].cget('text')))
    mark = [w for w in ui['entry'].master.winfo_children() if isinstance(w, ttk.Label) and w.winfo_manager()
            and w.grid_info().get('row') == 2 and str(w.cget('text')) == '(?)']
    second = [w for w in ui['entry'].master.winfo_children() if isinstance(w, ttk.Label)
              and w.grid_info().get('row') == 2]          # none when the task needs no second file
    print('second file: %s%s' % (str(second[0].cget('text')) if second else '-',
                                 ' | (?) ' + str(mark[0].tip_text)[:90] if mark else ''))


def hover(root, widget, wait=0.8):
    """Move the mouse over a widget: the text of the note that pops up, or None; then move it away."""
    widget.event_generate('<Enter>', x=2, y=2)
    t0 = time.time()
    while time.time() - t0 < wait:
        root.update()
        time.sleep(0.02)
    pops = [w for w in kids(root) if isinstance(w, tk.Toplevel) and w.winfo_exists()]
    text = None
    for w in pops:
        labels = [c for c in w.winfo_children() if isinstance(c, tk.Label)]
        if labels:
            # the note's text; the lines it is shown in depend on the fonts (wrap_text), so only check that it is all there
            shown = str(labels[0].cget('text'))
            text = getattr(labels[0], 'tip_text', shown)
            if re.sub(r'\s', '', shown) != re.sub(r'\s', '', text):
                text = 'SHOWN TEXT DIFFERS: ' + shown
    widget.event_generate('<Leave>', x=-5, y=-5)
    root.update()
    left = [w for w in kids(root) if isinstance(w, tk.Toplevel) and w.winfo_exists()]
    return text, len(left)


def choose(root, ui, path):
    ui['entry'].delete(0, 'end')
    ui['entry'].insert(0, path)
    settle(root, ui)


def steps(root, ui):
    root.update()
    show(root, ui, 'opened, no file yet')
    choose(root, ui, os.path.join(B, 'endnote.docx'))
    show(root, ui, 'an EndNote file while "Convert to EndNote" is chosen')
    choose(root, ui, os.path.join(B, 'zotero.docx'))
    show(root, ui, 'then a Zotero file')
    choose(root, ui, os.path.join(B, 'citavi.docx'))
    show(root, ui, 'a Citavi file')
    find(root, ttk.Radiobutton, 'Convert to Zotero').invoke()
    settle(root, ui)
    show(root, ui, 'the same file after clicking "Convert to Zotero" (no switching back)')
    choose(root, ui, os.path.join(B, 'draft_EndNote.docx'))
    show(root, ui, 'a file written by Convert to EndNote, not yet formatted by EndNote')
    choose(root, ui, os.path.join(B, 'gdocs.docx'))
    show(root, ui, 'a file downloaded from Google Docs')
    choose(root, ui, '"%s"' % os.path.join(B, 'word.docx'))
    show(root, ui, 'a path pasted with quotes (Windows "Copy as path"): Word\'s own citations')
    choose(root, ui, os.path.join(B, 'missing.docx'))
    show(root, ui, 'a file that does not exist')
    choose(root, ui, os.path.join(B, 'zotero.docx'))
    find(root, ttk.Checkbutton, 'Check only').invoke()
    find(root, ttk.Button, 'Run').invoke()
    t0 = time.time()
    while time.time() - t0 < 60 and str(ui['status'].cget('text')) == 'Working…':
        root.update()
        time.sleep(0.05)
    root.update()
    show(root, ui, 'Run (check only) on the Zotero file: the box shows the run')
    find(root, ttk.Radiobutton, 'Convert to Mendeley').invoke()
    settle(root, ui)
    show(root, ui, '"Convert to Mendeley" with the same file')
    print('--- notes that show only under the mouse')
    for start in ('Mendeley\'s, linked', 'this document\'s, not linked'):
        b = find(root, ttk.Radiobutton, start)
        text, left = hover(root, b)
        print('%s: %s | gone after the mouse left: %s' % (start, (text or 'NO NOTE')[:110].replace('\n', ' / '),
                                                           'yes' if not left else 'no'))
    b = find(root, ttk.Checkbutton, 'Titles: italics')
    text, left = hover(root, b)
    print('%s [%s]: %s | gone: %s' % (str(b.cget('text'))[:40], 'ticked' if b.instate(['selected']) else 'not ticked',
                                     (text or 'NO NOTE')[:110].replace('\n', ' / '), 'yes' if not left else 'no'))
    marks = [w for w in kids(root) if isinstance(w, ttk.Label) and str(w.cget('text')) == '(?)' and w.winfo_ismapped()]
    print('(?) marks shown for this task: %d' % len(marks))
    text, left = hover(root, marks[-1])
    print('last (?): %s | gone: %s' % ((text or 'NO NOTE')[:100], 'yes' if not left else 'no'))
    text, left = hover(root, find(root, ttk.Radiobutton, 'Convert to Zotero'))
    print('"Convert to Zotero": %s' % (text or 'NO NOTE')[:100])
    find(root, ttk.Radiobutton, 'this document\'s, not linked').invoke()
    find(root, ttk.Button, 'Run').invoke()
    t0 = time.time()
    while time.time() - t0 < 60 and str(ui['status'].cget('text')) == 'Working…':
        root.update()
        time.sleep(0.05)
    root.update()
    box = ui['out'].get('1.0', 'end')
    print('Run with "this document\'s, not linked" (check only): %s' % (
        'keeps the document\'s data' if 'keep-document-data' in box or 'Check only' in box else box[-300:]))
    find(root, ttk.Radiobutton, 'Mendeley\'s, linked').invoke()
    choose(root, ui, os.path.join(B, 'endnote.docx'))
    show(root, ui, 'an EndNote file while "Convert to Mendeley" is chosen (it stays chosen)')
    find(root, ttk.Radiobutton, 'Convert to EndNote').invoke()
    choose(root, ui, os.path.join(B, 'zotero.docx'))
    find(root, ttk.Checkbutton, 'Check only').invoke()       # off again: the first EndNote run writes its import file
    find(root, ttk.Button, 'Run').invoke()
    t0 = time.time()
    while time.time() - t0 < 60 and str(ui['status'].cget('text')) == 'Working…':
        root.update()
        time.sleep(0.05)
    root.update()
    print('status after the first run of "Convert to EndNote": ' + str(ui['status'].cget('text')))
    print('--- Convert to Word\'s own citations')
    find(root, ttk.Radiobutton, 'Convert to Word').invoke()
    choose(root, ui, os.path.join(B, 'zotero.docx'))
    show(root, ui, '"Convert to Word\'s own citations" with a Zotero file')
    root.update()
    print('options shown:', [str(w.cget('text'))[:40] for w in kids(root) if isinstance(w, ttk.Checkbutton)
                             and w.winfo_ismapped()])
    text, left = hover(root, find(root, ttk.Radiobutton, 'Convert to Word'))
    print('its note: %s ... | gone: %s' % ((text or 'NO NOTE')[:150].replace('\n', ' / '), 'yes' if not left else 'no'))
    print('--- a Word file with uncited sources in its source list')
    find(root, ttk.Radiobutton, 'Convert to Zotero').invoke()
    choose(root, ui, os.path.join(B, 'word.docx'))
    root.update()
    b = find(root, ttk.Checkbutton, 'Uncited sources')
    print('option: shown %s, ticked %s' % (bool(b.winfo_ismapped()), b.instate(['selected'])))
    text, left = hover(root, b)
    print('its note: %s ... | gone: %s' % ((text or 'NO NOTE')[:120].replace('\n', ' / '), 'yes' if not left else 'no'))
    b.invoke()
    find(root, ttk.Checkbutton, 'Check only').invoke()
    find(root, ttk.Button, 'Run').invoke()
    t0 = time.time()
    while time.time() - t0 < 60 and str(ui['status'].cget('text')) == 'Working…':
        root.update()
        time.sleep(0.05)
    root.update()
    box = ui['out'].get('1.0', 'end')
    print('run with it unticked:', 'the uncited source is left out' if 'left out, as asked' in box else box[-300:])
    choose(root, ui, os.path.join(B, 'zotero.docx'))
    root.update()
    print('a file without them: option shown', bool(b.winfo_ismapped()))
    print('--- a Word file with Word citations side by side')
    choose(root, ui, os.path.join(B, 'word.docx'))
    root.update()
    j = find(root, ttk.Checkbutton, 'Join Word citations')
    print('a Word file without them: option shown', bool(j.winfo_ismapped()))
    choose(root, ui, os.path.join(B, 'word_side.docx'))
    root.update()
    print('option: shown %s, ticked %s' % (bool(j.winfo_ismapped()), j.instate(['selected'])))
    text, left = hover(root, j)
    print('its note: %s ... | gone: %s' % ((text or 'NO NOTE')[:120].replace('\n', ' / '), 'yes' if not left else 'no'))
    for ticked in (True, False):
        if not ticked:
            j.invoke()
        find(root, ttk.Button, 'Run').invoke()
        t0 = time.time()
        while time.time() - t0 < 60 and str(ui['status'].cget('text')) == 'Working…':
            root.update()
            time.sleep(0.05)
        root.update()
        box = ui['out'].get('1.0', 'end')
        got = re.search(r'\d+ citations \(Word \d+\)', box)
        print('run with it %s: %s, side-by-side note %s' % ('ticked' if ticked else 'unticked', got.group(0) if got
                                                           else box[-300:], 'side by side' in box))
    find(root, ttk.Radiobutton, 'Convert to Word').invoke()
    root.update()
    print('with "Convert to Word\'s own citations": option shown', bool(j.winfo_ismapped()))


session(steps)


def opened_with(root, ui):
    settle(root, ui)
    print('Word file box:', hide_work(ui['entry'].get()))
    show(root, ui, 'opened with a file (dropped onto citeranto.exe)')


session(opened_with, initial=os.path.join(B, 'mixed.docx'))

# "Convert to Zotero" with Zotero's database: the first run writes the import file, and the line at the bottom says
# to import it and run again; after the import (here: the references added to a stand-in database, the import
# marker in Extra, as Zotero's import does), the second run links the citations
import json, sqlite3
DB = os.path.join(B, 'Zotero data', 'zotero.sqlite')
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
INSERT INTO settings VALUES ('account', 'localUserKey', 'AbCd1234');
INSERT INTO libraries VALUES (1, 'user', 1, 1);
INSERT INTO itemTypesCombined VALUES (1, 'document', 1, 0);
INSERT INTO fieldsCombined VALUES (1, 'title', '', 0, 0), (2, 'date', '', 0, 0), (3, 'extra', '', 0, 0);
''')
con.commit()
con.close()
shutil.copy(os.path.join(B, 'endnote.docx'), os.path.join(B, 'tolink.docx'))


def zotero_link(root, ui):
    os.environ['CITERANTO_ZOTERO_DB'] = DB
    try:
        find(root, ttk.Radiobutton, 'Convert to Zotero').invoke()
        choose(root, ui, os.path.join(B, 'tolink.docx'))
        for turn in ('first run', 'run again after the import'):
            find(root, ttk.Button, 'Run').invoke()
            t0 = time.time()
            while time.time() - t0 < 60 and str(ui['status'].cget('text')) == 'Working…':
                root.update()
                time.sleep(0.05)
            root.update()
            box = ui['out'].get('1.0', 'end')
            print('"Convert to Zotero", %s: %s | %s' % (turn, ui['status'].cget('text'), next(
                (l.strip() for l in box.splitlines() if l.startswith('Linked to Zotero items')), '')))
            if turn == 'first run':          # Zotero imports the file: an item for each reference, Extra as given
                con = sqlite3.connect(DB)
                for n, d in enumerate(json.load(open(os.path.join(B, 'tolink_Zotero_import.json'),
                                                     encoding='utf-8')), 1):
                    con.execute('INSERT INTO items VALUES (?, 1, 1, ?)', (n, 'LINK%04d' % n))
                    for fid, v in ((1, d['title']), (2, str(d['issued']['date-parts'][0][0])), (3, d['note'])):
                        con.execute('INSERT OR IGNORE INTO itemDataValues (value) VALUES (?)', (v,))
                        vid = con.execute('SELECT valueID FROM itemDataValues WHERE value = ?', (v,)).fetchone()[0]
                        con.execute('INSERT INTO itemData VALUES (?, ?, ?)', (n, fid, vid))
                con.commit()
                con.close()
        find(root, ttk.Radiobutton, 'Convert to Mendeley').invoke()     # no Mendeley Cite file to link with
        settle(root, ui)
        find(root, ttk.Button, 'Run').invoke()
        t0 = time.time()
        while time.time() - t0 < 60 and str(ui['status'].cget('text')) == 'Working…':
            root.update()
            time.sleep(0.05)
        root.update()
        print('"Convert to Mendeley" without a file to link with: %s' % ui['status'].cget('text'))
    finally:
        os.environ['CITERANTO_ZOTERO_DB'] = 'none'


session(zotero_link)
xvfb.terminate()

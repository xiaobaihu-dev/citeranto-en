"""citeranto.exe on Windows itself: it must start start_citeranto.pyw from its own folder with pythonw (through
the "pyw" launcher or pythonw), pass on a dropped Word file, and exit. A stand-in start_citeranto.pyw writes
down how it was started, so no window opens."""
import os, sys, json, time, shutil, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import TOOL, WORK

EXE = os.path.join(os.path.dirname(TOOL), 'citeranto.exe')
if os.name != 'nt':
    print('SKIP: needs Windows (run_exe.py tests the same program elsewhere)')
    sys.exit()
if not (shutil.which('pyw') or shutil.which('pythonw')):
    print('SKIP: neither the "pyw" launcher nor pythonw is on PATH (citeranto.exe would show a message and wait)')
    sys.exit()
B = os.path.join(WORK, 'exe win 转换')
shutil.rmtree(B, ignore_errors=True)
os.makedirs(B)
shutil.copy(EXE, B)
log = os.path.join(B, 'started.json')
with open(os.path.join(B, 'start_citeranto.pyw'), 'w', encoding='utf-8') as f:
    f.write('import json, os, sys\n'
            'here = os.path.dirname(os.path.abspath(__file__))\n'
            'with open(os.path.join(here, "started.json"), "w", encoding="utf-8") as f:\n'
            '    json.dump({"args": sys.argv[1:], "cwd": os.getcwd(), "exe": sys.executable}, f)\n'
            'import time\n'
            'time.sleep(8)          # keep running, as the window would: citeranto.exe waits 5 s to see that\n')
doc = os.path.join(B, 'My paper 论文 (2).docx')
open(doc, 'wb').close()
r = subprocess.run([os.path.join(B, 'citeranto.exe'), doc], timeout=120)
print('citeranto.exe exit code', r.returncode)
for _ in range(300):
    if os.path.isfile(log):
        break
    time.sleep(0.1)
print('the window script started:', os.path.isfile(log))
if os.path.isfile(log):
    time.sleep(0.5)
    got = json.load(open(log, encoding='utf-8'))
    print('the dropped Word file was passed on:', got['args'] == [doc])
    print('it ran in the folder of citeranto.exe:', os.path.normcase(got['cwd']) == os.path.normcase(B))
    print('with pythonw (no console window):', os.path.basename(got['exe']).lower().startswith('pythonw'))

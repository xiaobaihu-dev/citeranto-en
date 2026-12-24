"""Double-click this file to open the Citeranto window. Keep it in the same folder as citeranto.py.
On Windows a .pyw file opens without a console window; citeranto.exe starts this file and shows the icon.
A Word file given as the first argument (dropped onto citeranto.exe) is opened in the window."""
import os
import sys
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
TOLD_USER = 3        # exit code after a message: citeranto.exe then does not try another way to start


def tell(message):
    if os.name == 'nt':
        import ctypes
        ctypes.windll.user32.MessageBoxW(None, message, 'Citeranto', 0x10)
    else:
        print(message)


if sys.stderr is None:                      # pythonw has no console to write to
    sys.stderr = open(os.devnull, 'w')
if not os.path.isfile(os.path.join(HERE, 'citeranto.py')):
    tell('citeranto.py is not in the folder of this file:\n%s\n\nPut both files in the same folder.' % HERE)
    sys.exit(TOLD_USER)
sys.path.insert(0, HERE)
try:
    import citeranto
    if not citeranto.gui(sys.argv[1] if len(sys.argv) > 1 and os.path.isfile(sys.argv[1]) else None):
        tell('The window could not open: this Python has no tkinter (Tk), or there is no screen.\n\n'
             'Install Python from python.org (keep "tcl/tk and IDLE" ticked), or run "py citeranto.py --console".')
        sys.exit(TOLD_USER)
except Exception:
    tell('Citeranto could not start:\n\n' + traceback.format_exc())
    sys.exit(TOLD_USER)

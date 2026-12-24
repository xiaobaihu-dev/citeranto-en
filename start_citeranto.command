#!/bin/sh
# macOS: double-click to open the Citeranto window. Keep this file next to citeranto.py.
# The first time, macOS may refuse to open it: right-click it, choose Open, then Open again.
cd "$(dirname "$0")" || exit 1
exec python3 citeranto.py

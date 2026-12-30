#!/bin/bash
# Double-click once on a new Mac. Installs what Black Horse Print needs, then tests it.
cd "$(dirname "$0")" || exit 1
say() { printf '\n== %s\n' "$1"; }
stop() { printf '\n%s\n' "$1"; read -r -p "Press Return to close." _; exit 1; }
BREW="$(command -v brew || ls /opt/homebrew/bin/brew /usr/local/bin/brew 2>/dev/null | head -1)"
[ -x "$BREW" ] || stop "Homebrew is not installed. Open https://brew.sh , follow the one-line install there, then double-click this file again."
say "Installing Python and the PDF libraries (a few minutes the first time)"
"$BREW" install python@3.12 pango || stop "Could not install Python or Pango. Copy the messages above and send them to the person who looks after your computer."
if ! [ -d "/Applications/LibreOffice.app" ] && ! command -v soffice >/dev/null; then
  say "Installing LibreOffice"
  "$BREW" install --cask libreoffice || stop "Could not install LibreOffice. Install it from https://www.libreoffice.org/download and run this file again."
fi
PY="$("$BREW" --prefix)/bin/python3.12"
say "Setting up the tool"
"$PY" -m venv .venv && .venv/bin/pip install --quiet --upgrade pip && .venv/bin/pip install --quiet -r requirements.txt || stop "Set-up failed. Copy the messages above and send them to the person who looks after your computer."
say "Testing"
.venv/bin/python bhprint.py --selftest || stop "The self-test did not pass. Copy the messages above and send them to the person who looks after your computer."
printf '\nAll set. From now on, double-click "Black Horse Print.command" to start.\n'
read -r -p "Press Return to close." _

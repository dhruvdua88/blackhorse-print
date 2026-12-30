#!/bin/bash
# Double-click to start Black Horse Print (macOS). Opens a page in your browser; close the page to stop.
cd "$(dirname "$0")" || exit 1
if [ ! -x .venv/bin/python ]; then
  echo "Black Horse Print is not set up on this Mac yet (the .venv folder is missing). See README.md, 'Install'."
  read -r -p "Press Return to close." _; exit 1
fi
exec .venv/bin/python bh_ui.py

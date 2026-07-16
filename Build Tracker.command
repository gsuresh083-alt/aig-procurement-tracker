#!/bin/bash
# Double-click this file (from Finder) to rebuild Procurement_Tracker.html
# from the newest .xlsx in this folder. A Terminal window will open,
# run the build, and wait for a keypress before closing.

cd "$(dirname "$0")" || exit 1
export PATH="/usr/local/bin:/opt/homebrew/bin:$PATH"

echo "============================================================"
echo "  Building Procurement Tracker from DashBoard.xlsx"
echo "============================================================"

if ! command -v node >/dev/null 2>&1; then
  echo "  ✗ Node.js was not found on PATH."
  echo "    Install it from https://nodejs.org and try again."
  echo ""
  read -n 1 -s -r -p "Press any key to close…"
  exit 1
fi

if [ ! -d node_modules ]; then
  echo "  First run: installing the build tool (one time)…"
  npm install || { echo "  ✗ npm install failed."; read -n 1 -s -r -p "Press any key to close…"; exit 1; }
fi

node --max-old-space-size=4096 build.js
STATUS=$?

echo ""
if [ $STATUS -eq 0 ]; then
  echo "  ✔ Done. Email the file:  Procurement_Tracker.html"
else
  echo "  ✗ Build failed (see messages above)."
fi
echo ""
read -n 1 -s -r -p "Press any key to close this window…"

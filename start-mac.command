#!/bin/bash
cd "$(dirname "$0")/web"
echo "Starting OneHive at http://localhost:5173  (close this window to stop)"
(sleep 1 && open "http://localhost:5173") &
if command -v python3 >/dev/null; then python3 -m http.server 5173
elif command -v npx >/dev/null; then npx --yes serve -l 5173
else echo "Install Python 3 (https://www.python.org/downloads/) and try again."; read -r; fi

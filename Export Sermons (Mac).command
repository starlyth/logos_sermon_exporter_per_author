#!/bin/bash
# Double-click to run the Logos Sermon Exporter on a Mac.
cd "$(dirname "$0")"
if command -v python3 >/dev/null 2>&1; then
  python3 logos_sermon_export.py "$@"
else
  echo "Python 3 is not installed. Opening python.org - install it, then double-click this file again."
  open "https://www.python.org/downloads/macos/"
  read -p "Press Enter to close..."
fi

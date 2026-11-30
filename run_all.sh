#!/bin/sh
# Runs the full pipeline, then rebuilds the report and slides.
#
# The Python environment lives OUTSIDE the project folder, in ~/.venvs/mis330-pokeapi.
# This folder may sit in iCloud Drive (e.g. ~/Documents). iCloud offloads the thousands
# of small files inside a venv to the cloud, and Python then hangs on import while it
# waits for them. Keeping the venv out of iCloud avoids that. It is rebuilt automatically
# if it is missing or broken.
set -e
cd "$(dirname "$0")"
VENV="$HOME/.venvs/mis330-pokeapi"
P="$VENV/bin/python"
if ! "$P" -c "import requests, pandas, matplotlib, docx, pptx" 2>/dev/null; then
  echo "Setting up Python environment in $VENV (one time) ..."
  rm -rf "$VENV"
  mkdir -p "$HOME/.venvs"
  python3 -m venv "$VENV"
  "$P" -m pip install -q -r requirements.txt
fi
$P data_collection.py
$P data_cleansing.py
$P data_loading.py
$P data_analysis.py
$P data_visualization.py
$P build_documents.py

#!/bin/sh
# FDD Agent 2.0: start the page (macOS: double-click; or run it from a terminal in this folder).
cd "$(dirname "$0")" || exit 1
exec python3 -m streamlit run fdd_app.py

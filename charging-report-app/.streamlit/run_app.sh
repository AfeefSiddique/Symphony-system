#!/usr/bin/env bash
# Starts the web app using the libraries in .venv. Run ./setup.sh first.
cd "$(dirname "$0")"
if [ ! -x ".venv/bin/python" ]; then
    echo "The virtual environment was not found. Run ./setup.sh first."
    exit 1
fi
exec .venv/bin/python -m streamlit run app.py

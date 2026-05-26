#!/usr/bin/env bash
# Compilazione su Linux/macOS (per testing)
set -e
python3 -m pip install -r requirements.txt
pyinstaller --onefile \
    --name "GestionaleCalze" \
    --add-data "templates:templates" \
    --add-data "static:static" \
    --noconfirm \
    app.py
echo "Eseguibile creato in dist/GestionaleCalze"

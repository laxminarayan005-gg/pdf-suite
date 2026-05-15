#!/bin/bash
echo "Installing dependencies..."
pip3 install pikepdf pyinstaller pillow pdfplumber pandas openpyxl gspread google-auth-oauthlib

echo ""
echo "Building .app..."
pyinstaller \
  --onefile \
  --windowed \
  --name "PDF Suite" \
  --add-data "credentials.json:." \
  pdf_unlocker.py

echo ""
echo "Done! Find PDF Suite.app inside the 'dist' folder."

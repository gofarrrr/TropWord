#!/bin/sh
# Buduje fx5-lo.docx: surowy .docx z gen_fx5.py -> LibreOffice (headless) -> .docx. Uruchamiac z dowolnego katalogu.
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"
SOFFICE=/Applications/LibreOffice.app/Contents/MacOS/soffice
TMP="$(mktemp -d)"
python3 -I "$HERE/gen_fx5.py" "$TMP/fx5-src.docx"
"$SOFFICE" -env:UserInstallation="file://$TMP/profile" --headless --convert-to 'docx:MS Word 2007 XML' --outdir "$TMP/out" "$TMP/fx5-src.docx" >/dev/null 2>&1
cp "$TMP/out/fx5-src.docx" "$HERE/../fx5-lo.docx"
"$SOFFICE" --version

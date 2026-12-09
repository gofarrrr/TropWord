#!/bin/sh
# Buduje fikstury "zapisane prawdziwym edytorem": surowy .docx z gen_src.py -> LibreOffice (headless) -> .docx
# Uzycie: sh build_fixtures.sh   (uruchamiac w katalogu fx/)
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"
SOFFICE=/Applications/LibreOffice.app/Contents/MacOS/soffice
PROFILE="$HERE/lo-profile"
mkdir -p "$HERE/src" "$HERE/lo-tmp"
for k in umowa recenzja p3000; do
  python3 "$HERE/gen_src.py" "$k" "$HERE/src/$k-src.docx"
  "$SOFFICE" -env:UserInstallation="file://$PROFILE" --headless --convert-to 'docx:MS Word 2007 XML' --outdir "$HERE/lo-tmp" "$HERE/src/$k-src.docx" >/dev/null 2>&1
  mv "$HERE/lo-tmp/$k-src.docx" "$HERE/$k-lo.docx"
done
"$SOFFICE" --version > "$HERE/LO-VERSION.txt"; sw_vers >> "$HERE/LO-VERSION.txt"; date -u +%Y-%m-%dT%H:%M:%SZ >> "$HERE/LO-VERSION.txt"
ls -la "$HERE"/*-lo.docx

#!/bin/sh
# Build a Debian package of the GUI program:  tools/mkdeb.sh  (or make deb)
#   build/mkcalc_<version>_<arch>.deb   Run make first (it needs Lazarus, BGRABitmap and BGRAControls).
set -e
cd "$(dirname "$0")/.."
[ -x build/mkcalc ] || { echo "build first: make"; exit 1; }
VERSION=$(sed -n "s/^ *VERSION = '\(.*\)';/\1/p" gui/uVersion.pas | head -1)
ARCH=$(dpkg --print-architecture)
STAGE=build/deb-stage
OUT=build/mkcalc_${VERSION}_${ARCH}.deb
[ -d "$STAGE" ] && rm -r "$STAGE"
make install DESTDIR="$STAGE" PREFIX=/usr > /dev/null
# no debug symbols
strip --strip-unneeded "$STAGE/usr/bin/mkcalc"
cat > "$STAGE/usr/share/doc/mkcalc/copyright" <<EOT
Format: https://www.debian.org/doc/packaging-manuals/copyright-format/1.0/
Upstream-Name: mkcalc
Source: https://github.com/mythicalkingdom/mkcalc

Files: *
Copyright: 2026 The mkcalc authors
License: GPL-3
 This program is free software: you can redistribute it and/or modify it under the terms of the GNU General
 Public License version 3 as published by the Free Software Foundation.
 .
 On Debian systems the full text of the GNU General Public License version 3 is in
 /usr/share/common-licenses/GPL-3.
EOT
rm -f "$STAGE/usr/share/doc/mkcalc/LICENSE"
MAINT="${DEBFULLNAME:-mkcalc} <${DEBEMAIL:-noreply@users.noreply.github.com}>"
cat > "$STAGE/usr/share/doc/mkcalc/changelog" <<EOT
mkcalc ($VERSION) unstable; urgency=low

  * Release $VERSION.

 -- $MAINT  $(date -R)
EOT
gzip -9n "$STAGE/usr/share/doc/mkcalc/changelog"
SIZE=$(du -sk "$STAGE" | cut -f1)
mkdir -p "$STAGE/DEBIAN"
cat > "$STAGE/DEBIAN/control" <<EOT
Package: mkcalc
Version: $VERSION
Section: math
Priority: optional
Architecture: $ARCH
Depends: libc6, libgtk2.0-0t64 | libgtk2.0-0
Recommends: libsqlite3-0, libpq5, libmariadb3, libsecret-1-0, libhunspell-1.7-0, hunspell-en-us
Suggests: python3, fonts-crosextra-carlito, fonts-liberation, fonts-noto-core, fonts-dejavu-core
Installed-Size: $SIZE
Maintainer: $MAINT
Homepage: https://github.com/mythicalkingdom/mkcalc
Description: Spreadsheet in OpenDocument format
 mkcalc is a spreadsheet that loads and saves OpenDocument spreadsheets
 (.ods), reads and writes Excel workbooks (.xlsx), CSV and tab separated
 text. It uses OpenFormula, has several sheets, styles, undo and redo, and
 shares its calculation engine with mkspread, the terminal spreadsheet.
EOT
find "$STAGE" -type d -exec chmod 755 {} +
find "$STAGE/usr/share" -type f -exec chmod 644 {} +
chmod 755 "$STAGE/usr/share/mkcalc/helpers/example.py"
fakeroot dpkg-deb --build --root-owner-group "$STAGE" "$OUT" > /dev/null
rm -r "$STAGE"
# keep the packages of the last 3 versions here (of this architecture), remove older ones
ls build/mkcalc_*_"$ARCH".deb | sort -V | head -n -3 | while read -r old; do
  [ "$old" = "$OUT" ] || { rm -f -- "$old"; echo "removed $old"; }
done
echo "$OUT"
dpkg-deb --info "$OUT" | grep -E "Package|Version|Architecture|Depends|Installed"

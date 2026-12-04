#!/usr/bin/env bash
# macOS: wrap dist/PDF2Excel.app in a drag-to-Applications disk image.
set -euo pipefail
cd "$(dirname "$0")/.."
VERSION="${APP_VERSION:-1.0.0}"
STAGE="$(mktemp -d)"
cp -R dist/PDF2Excel.app "$STAGE/"
ln -s /Applications "$STAGE/Applications"
hdiutil create -volname "PDF to Excel" -srcfolder "$STAGE" -ov -format UDZO \
  "dist/PDF2Excel-Mac-${MAC_ARCH:-AppleChip}.dmg"
rm -rf "$STAGE"

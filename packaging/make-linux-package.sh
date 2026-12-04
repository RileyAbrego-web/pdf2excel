#!/usr/bin/env bash
# Linux: tarball with the binary, a .desktop launcher and an install script.
set -euo pipefail
cd "$(dirname "$0")/.."
VERSION="${APP_VERSION:-1.0.0}"
PKG="dist/PDF2Excel-Linux"
rm -rf "$PKG" && mkdir -p "$PKG"
cp dist/PDF2Excel "$PKG/pdf2excel"
cat > "$PKG/pdf2excel.desktop" <<'DESK'
[Desktop Entry]
Type=Application
Name=PDF to Excel
Comment=Convert PDF files to Excel spreadsheets
Exec=pdf2excel %F
Terminal=false
MimeType=application/pdf;
Categories=Office;Utility;
DESK
cat > "$PKG/install.sh" <<'INST'
#!/usr/bin/env bash
# Installs for the current user (no sudo needed).
set -e
cd "$(dirname "$0")"
mkdir -p ~/.local/bin ~/.local/share/applications
install -m 755 pdf2excel ~/.local/bin/pdf2excel
install -m 644 pdf2excel.desktop ~/.local/share/applications/pdf2excel.desktop
echo "Installed. Launch 'PDF to Excel' from your app menu, or run: pdf2excel file.pdf"
INST
chmod +x "$PKG/install.sh"
tar -C dist -czf "$PKG.tar.gz" "$(basename "$PKG")"
echo "Built $PKG.tar.gz"

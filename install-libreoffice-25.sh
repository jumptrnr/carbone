#!/bin/bash
# Downgrade LibreOffice to 25.2.4.1 — the last version before Document
# Foundation added a Launch Constraint to the bundled Python that blocks
# Carbone from spawning it directly.
#
# See: AMFI "Launch Constraint Violation" when Carbone tries to start
# LibreOfficePython from node/zsh in LibreOffice 25.2.4.2+.

set -euo pipefail

VERSION="25.2.4.1"
ARCH="aarch64"  # this machine is arm64
DMG_NAME="LibreOffice_${VERSION}_MacOS_${ARCH}.dmg"
DMG_URL="https://downloadarchive.documentfoundation.org/libreoffice/old/${VERSION}/mac/${ARCH}/${DMG_NAME}"
DMG_PATH="/tmp/${DMG_NAME}"
MOUNT_POINT="/Volumes/LibreOffice_${VERSION}_install"

echo "==> Killing any running soffice / LibreOfficePython processes"
pkill -9 -f soffice 2>/dev/null || true
pkill -9 -f LibreOfficePython 2>/dev/null || true

echo "==> Removing existing /Applications/LibreOffice.app (sudo)"
if [ -d /Applications/LibreOffice.app ]; then
  sudo rm -rf /Applications/LibreOffice.app
fi

echo "==> Downloading ${DMG_NAME}"
if [ ! -f "${DMG_PATH}" ]; then
  curl -L --fail -o "${DMG_PATH}" "${DMG_URL}"
else
  echo "    (already downloaded at ${DMG_PATH})"
fi

echo "==> Mounting DMG"
# Detach first if a stale mount exists
hdiutil detach "${MOUNT_POINT}" 2>/dev/null || true
hdiutil attach "${DMG_PATH}" -mountpoint "${MOUNT_POINT}" -nobrowse -quiet

echo "==> Copying LibreOffice.app to /Applications (ditto preserves signature metadata)"
sudo ditto "${MOUNT_POINT}/LibreOffice.app" /Applications/LibreOffice.app

echo "==> Unmounting DMG"
hdiutil detach "${MOUNT_POINT}" -quiet

echo "==> Clearing any quarantine xattrs"
sudo xattr -dr com.apple.quarantine /Applications/LibreOffice.app 2>/dev/null || true

echo
echo "==> Verification"
echo "--- codesign ---"
codesign -dv /Applications/LibreOffice.app 2>&1 | grep -E "Authority|Identifier|Version" || true
echo "--- spctl ---"
spctl --assess --type execute /Applications/LibreOffice.app && echo "    accepted" || echo "    NOT accepted"
echo "--- soffice --version ---"
/Applications/LibreOffice.app/Contents/MacOS/soffice --version
echo "--- bundled python (should print version, not hang) ---"
/Applications/LibreOffice.app/Contents/Resources/python --version

echo
echo "==> Done. Carbone should now work."

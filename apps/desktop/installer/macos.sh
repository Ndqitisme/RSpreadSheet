#!/usr/bin/env bash
# Puts the release executables of RSpreadsheet Desktop into RSpreadsheet.app and a .dmg. Runs on macOS.
#
#   bash apps/desktop/installer/macos.sh <output folder> <executable for arm64> <executable for x86_64>
#
# The signature is ad hoc: it lets the application run on Apple silicon, but does not name a developer,
# so macOS asks the user to allow the first start (see README.md).
set -euo pipefail
export MACOSX_DEPLOYMENT_TARGET="${MACOSX_DEPLOYMENT_TARGET:-12.0}"

if [ $# -lt 2 ]; then
  echo "Usage: macos.sh <output folder> <executable>..." >&2
  exit 2
fi
out=$1
shift
assets="$(cd "$(dirname "$0")/../assets" && pwd)"
mkdir -p "$out"
app="$out/RSpreadsheet.app"
rm -rf "$app"
mkdir -p "$app/Contents/MacOS" "$app/Contents/Resources"
exe="$app/Contents/MacOS/rspreadsheet"
lipo -create "$@" -output "$exe"
chmod +x "$exe"
cp "$assets/rspreadsheet.icns" "$app/Contents/Resources/"

if ! "$exe" --check-env | grep -q '"uiAssets": "embedded"'; then
  echo "The executable has no user interface of its own. Run 'pnpm -r run build', then build the release again." >&2
  exit 1
fi
if otool -L "$exe" | grep -v ':$' | grep -vE '^\s+(/usr/lib/|/System/Library/)'; then
  echo "The executable needs a library that macOS does not include." >&2
  exit 1
fi
version="$("$exe" --version | awk '{ print $2 }')"

# CFBundleShortVersionString takes numbers only. CFBundleLocalizations gives the system's own dialogs the
# language of the user.
cat > "$app/Contents/Info.plist" <<PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleIdentifier</key><string>io.github.ndqitisme.rspreadsheet</string>
  <key>CFBundleName</key><string>RSpreadsheet</string>
  <key>CFBundleDisplayName</key><string>RSpreadsheet</string>
  <key>CFBundleExecutable</key><string>rspreadsheet</string>
  <key>CFBundleIconFile</key><string>rspreadsheet</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleInfoDictionaryVersion</key><string>6.0</string>
  <key>CFBundleShortVersionString</key><string>${version%%-*}</string>
  <key>CFBundleVersion</key><string>${version%%-*}</string>
  <key>CFBundleGetInfoString</key><string>RSpreadsheet $version</string>
  <key>LSMinimumSystemVersion</key><string>$MACOSX_DEPLOYMENT_TARGET</string>
  <key>LSApplicationCategoryType</key><string>public.app-category.productivity</string>
  <key>NSPrincipalClass</key><string>NSApplication</string>
  <key>NSHighResolutionCapable</key><true/>
  <key>NSSupportsAutomaticGraphicsSwitching</key><true/>
  <key>CFBundleDevelopmentRegion</key><string>en</string>
  <key>CFBundleLocalizations</key>
  <array>
$(for tag in en vi zh-Hans zh-Hant ja ko es fr de pt-BR ru it ar hi id tr th pl uk nl bn ur fa ms fil ro cs el sv hu he da; do
  echo "    <string>$tag</string>"
done)
  </array>
  <key>CFBundleDocumentTypes</key>
  <array>
    <dict>
      <key>CFBundleTypeName</key><string>Spreadsheet</string>
      <key>CFBundleTypeRole</key><string>Editor</string>
      <key>LSHandlerRank</key><string>Alternate</string>
      <key>LSItemContentTypes</key>
      <array>
        <string>org.openxmlformats.spreadsheetml.sheet</string>
        <string>com.microsoft.excel.xls</string>
        <string>public.comma-separated-values-text</string>
        <string>public.tab-separated-values-text</string>
      </array>
    </dict>
  </array>
</dict>
</plist>
PLIST
plutil -lint "$app/Contents/Info.plist"
codesign --force --sign - "$app"
codesign --verify --strict "$app"

stage="$(mktemp -d)"
trap 'rm -rf "$stage"' EXIT
cp -R "$app" "$stage/"
ln -s /Applications "$stage/Applications"
dmg="$out/RSpreadsheet-$version-macos.dmg"
hdiutil create -volname RSpreadsheet -srcfolder "$stage" -format UDZO -ov "$dmg"
echo "$dmg ($(lipo -archs "$exe"), $(du -h "$dmg" | cut -f1))"

#!/usr/bin/env bash
# Wraps the desktop app in a macOS .app bundle.
# Usage: packaging/macos/build-app.sh <publish-dir> <version> <output-dir>
set -euo pipefail

publish_dir=$1
version=${2#v}
out_dir=$3
app="$out_dir/PSTConverter.app"
repo=$(cd "$(dirname "$0")/../.." && pwd)

rm -rf "$app"
install -d "$app/Contents/MacOS"
install -m755 "$publish_dir/PSTConverterDesktop" "$app/Contents/MacOS/PSTConverterDesktop"
install -d "$app/Contents/Resources"
install -m644 "$repo/packaging/icons/pstconverter.icns" "$app/Contents/Resources/pstconverter.icns"

cat > "$app/Contents/Info.plist" <<PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleName</key><string>PSTConverter</string>
  <key>CFBundleDisplayName</key><string>PSTConverter</string>
  <key>CFBundleIdentifier</key><string>io.github.harontaiko.pstconverter</string>
  <key>CFBundleExecutable</key><string>PSTConverterDesktop</string>
  <key>CFBundleIconFile</key><string>pstconverter</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleShortVersionString</key><string>${version%%-*}</string>
  <key>CFBundleVersion</key><string>$version</string>
  <key>LSMinimumSystemVersion</key><string>12.0</string>
  <key>NSHighResolutionCapable</key><true/>
</dict>
</plist>
PLIST

if command -v codesign >/dev/null; then
  codesign --force --deep --sign - "$app"
fi

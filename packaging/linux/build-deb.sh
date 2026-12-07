#!/usr/bin/env bash
# Packages both apps as a .deb.
# Usage: packaging/linux/build-deb.sh <publish-dir> <version> <amd64|arm64> <output-dir>
set -euo pipefail

publish_dir=$1
version=${2#v}
arch=$3
out_dir=$4
repo=$(cd "$(dirname "$0")/../.." && pwd)

case "$arch" in
  amd64 | arm64) ;;
  *) echo "Architecture must be amd64 or arm64, not '$arch'." >&2; exit 1 ;;
esac

root=$(mktemp -d)
trap 'rm -rf "$root"' EXIT

install -Dm755 "$publish_dir/PSTConverter" "$root/usr/lib/pstconverter/PSTConverter"
install -Dm755 "$publish_dir/PSTConverterDesktop" "$root/usr/lib/pstconverter/PSTConverterDesktop"
mkdir -p "$root/usr/bin"
ln -s ../lib/pstconverter/PSTConverter "$root/usr/bin/pstconverter"
ln -s ../lib/pstconverter/PSTConverterDesktop "$root/usr/bin/pstconverter-desktop"
install -Dm644 "$repo/packaging/linux/pstconverter.desktop" "$root/usr/share/applications/pstconverter.desktop"
for size in 16 32 48 64 128 256; do
  install -Dm644 "$repo/packaging/icons/pstconverter-$size.png" "$root/usr/share/icons/hicolor/${size}x${size}/apps/pstconverter.png"
done
install -Dm644 "$repo/README.md" "$root/usr/share/doc/pstconverter/README.md"
install -Dm644 "$repo/LICENSE" "$root/usr/share/doc/pstconverter/copyright"

mkdir -p "$root/DEBIAN"
cat > "$root/DEBIAN/control" <<CONTROL
Package: pstconverter
Version: $version
Architecture: $arch
Maintainer: PSTConverter maintainers <noreply@github.com>
Section: mail
Priority: optional
Depends: libc6, libgcc-s1 | libgcc1, libstdc++6, zlib1g, libicu78 | libicu77 | libicu76 | libicu74 | libicu72 | libicu71 | libicu70 | libicu67 | libicu66, libx11-6, libice6, libsm6, libfontconfig1
Installed-Size: $(du -sk "$root/usr" | cut -f1)
Homepage: https://github.com/harontaiko/PSTConverter
Description: Convert folders of .eml and .msg files to an Outlook .pst
 PSTConverter reads every .eml and .msg file in a folder, optionally with
 its subfolders, and writes them into a single Outlook .pst file. It
 includes a command line (pstconverter) and a desktop app.
CONTROL

find "$root" -type d -exec chmod 755 {} +

mkdir -p "$out_dir"
dpkg-deb --root-owner-group --build "$root" "$out_dir/pstconverter_${version}_${arch}.deb"

#!/bin/sh
# Compila o ExSQL em modo Release e gera o aplicativo em um .dmg, em dist/.
# Só funciona no macOS, com lazbuild no PATH e o pacote dcpcrypt registrado.
# Ainda não foi validado em um Mac. O aplicativo sai sem assinatura da Apple.
# Uso: scripts/package-macos.sh
set -eu
root=$(cd "$(dirname "$0")/.." && pwd)
cd "$root"

number() { sed -n "s/.*<$1 Value=\"\([0-9]*\)\".*/\1/p" exsql.lpi | head -n 1; }
version="$(number MajorVersionNr).$(number MinorVersionNr).$(v=$(number RevisionNr); echo "${v:-0}")"
arch=$(uname -m)

lazbuild -B --ws=cocoa --bm=Release exsql.lpi > build.log 2>&1 || { grep -E 'Error:|Fatal:' build.log; exit 1; }
rm -f build.log

stage=$(mktemp -d)
trap 'rm -rf "$stage"' EXIT
app="$stage/ExSQL.app/Contents"
mkdir -p "$app/MacOS" "$app/Resources" dist
cp ExSQL "$app/MacOS/ExSQL"
cp LICENSE THIRD_PARTY.md "$app/Resources/"
mkdir "$stage/exsql.iconset"
for size in 16 32 128 256; do
  sips -z $size $size images/exsql500.png --out "$stage/exsql.iconset/icon_${size}x${size}.png" > /dev/null
done
iconutil -c icns "$stage/exsql.iconset" -o "$app/Resources/exsql.icns"
rm -rf "$stage/exsql.iconset"
cat > "$app/Info.plist" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleName</key><string>ExSQL</string>
  <key>CFBundleIdentifier</key><string>io.github.assisdantas.ExSQL</string>
  <key>CFBundleExecutable</key><string>ExSQL</string>
  <key>CFBundleIconFile</key><string>exsql</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleShortVersionString</key><string>$version</string>
  <key>CFBundleVersion</key><string>$version</string>
  <key>NSHighResolutionCapable</key><true/>
  <key>NSHumanReadableCopyright</key><string>Copyright (C) 2025-2026 Assis Dantas. GPL 3.0 ou posterior</string>
</dict>
</plist>
EOF
# Assinatura local: sem ela, os Macs com Apple Silicon não abrem o programa.
codesign --force --deep --sign - "$stage/ExSQL.app"
ln -s /Applications "$stage/Applications"
hdiutil create -quiet -volname ExSQL -srcfolder "$stage" -ov -format UDZO "dist/ExSQL-$version-$arch.dmg"
shasum -a 256 "dist/ExSQL-$version-$arch.dmg"

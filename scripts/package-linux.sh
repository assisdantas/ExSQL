#!/bin/sh
# Compila o ExSQL em modo Release e gera o pacote .deb em dist/.
# Exige lazbuild, dpkg-deb e o pacote dcpcrypt registrado no Lazarus.
# Uso: scripts/package-linux.sh
set -eu
root=$(cd "$(dirname "$0")/.." && pwd)
cd "$root"

number() { sed -n "s/.*<$1 Value=\"\([0-9]*\)\".*/\1/p" exsql.lpi | head -n 1; }
version="$(number MajorVersionNr).$(number MinorVersionNr).$(v=$(number RevisionNr); echo "${v:-0}")"
arch=$(dpkg --print-architecture)

lazbuild -B --ws=gtk2 --bm=Release exsql.lpi > build.log 2>&1 || { grep -E 'Error:|Fatal:' build.log; exit 1; }
rm -f build.log

package=$(mktemp -d)
trap 'rm -rf "$package"' EXIT
chmod 755 "$package"
install -Dm755 ExSQL "$package/usr/bin/exsql"
install -Dm644 installer/linux/exsql.desktop "$package/usr/share/applications/exsql.desktop"
install -Dm644 images/exsql.svg "$package/usr/share/icons/hicolor/scalable/apps/exsql.svg"
install -Dm644 images/exsql500.png "$package/usr/share/pixmaps/exsql.png"
install -Dm644 THIRD_PARTY.md "$package/usr/share/doc/exsql/THIRD_PARTY.md"
cat > "$package/usr/share/doc/exsql/copyright" <<EOF
Format: https://www.debian.org/doc/packaging-manuals/copyright-format/1.0/
Upstream-Name: ExSQL
Source: https://github.com/assisdantas/ExSQL

Files: *
Copyright: 2025-2026 Assis Dantas
License: GPL-3.0-or-later
 On Debian systems, the full text of the GNU General Public License
 version 3 can be found in "/usr/share/common-licenses/GPL-3".
 .
 Third-party components are listed in THIRD_PARTY.md.
EOF
mkdir -p "$package/DEBIAN" dist
cat > "$package/DEBIAN/control" <<EOF
Package: exsql
Version: $version
Architecture: $arch
Maintainer: Assis Dantas <assisdantas@users.noreply.github.com>
Section: database
Priority: optional
Installed-Size: $(du -sk "$package/usr" | cut -f1)
Homepage: https://github.com/assisdantas/ExSQL
Depends: libc6, libgtk2.0-0t64 | libgtk2.0-0, libsqlite3-0, libsecret-1-0
Recommends: gnome-keyring | org.freedesktop.secrets
Suggests: libpq5, unixodbc
Description: Small graphical SQL client
 Runs queries and scripts, browses objects and exports results from
 PostgreSQL, MySQL, MariaDB, Firebird, SQL Server, Oracle, SQLite and ODBC.
 Each server needs its own client library. Interface in Brazilian Portuguese.
EOF
dpkg-deb --root-owner-group --build "$package" "dist/exsql_${version}_${arch}.deb" > /dev/null
( cd dist && sha256sum "exsql_${version}_${arch}.deb" )

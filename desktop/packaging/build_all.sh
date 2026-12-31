#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"
DIST_DIR="${ROOT_DIR}/dist/installers"
WORK_DIR="$(mktemp -d)"
ICON_WORK_DIR="${WORK_DIR}/icons"
VERSION="1.13.4"
BUILD_TS="${BUILD_TS:-$(date -u +%s)}"
BUILD_COMMIT="$(git -C "${ROOT_DIR}" rev-parse --short HEAD 2>/dev/null || echo 'release')"

cleanup() {
  rm -rf "${WORK_DIR}"
  rm -rf "${ROOT_DIR}/desktop/embedded_web"
  rm -f "${ROOT_DIR}/desktop/rsrc_windows_amd64.syso"
}
trap cleanup EXIT

echo "==> [AirOffice v${VERSION}] Preparing native local desktop packaging workspace (ts=${BUILD_TS}, commit=${BUILD_COMMIT})..."
rm -rf "${DIST_DIR}"
mkdir -p "${DIST_DIR}" "${ICON_WORK_DIR}"

# 0. Build Multi-Resolution Windows .ico, macOS Retina .icns & Win32 HiDPI Resource (.syso)
echo "  -> Generating native Windows .ico & macOS Retina AppIcon.icns..."
python3 "${ROOT_DIR}/desktop/packaging/gen_icons_and_universal.py" \
  --icons "${ROOT_DIR}/web/assets/icon.svg" "${ICON_WORK_DIR}"

cp "${ROOT_DIR}/desktop/packaging/airoffice.rc" "${ICON_WORK_DIR}/airoffice.rc"
cp "${ROOT_DIR}/desktop/packaging/airoffice.manifest" "${ICON_WORK_DIR}/airoffice.manifest"
(
  cd "${ICON_WORK_DIR}"
  x86_64-w64-mingw32-windres -i airoffice.rc -O coff -o "${ROOT_DIR}/desktop/rsrc_windows_amd64.syso"
)

rm -rf "${ROOT_DIR}/desktop/embedded_web"
cp -r "${ROOT_DIR}/web" "${ROOT_DIR}/desktop/embedded_web"

build_go_bin() {
  local goos="$1"
  local goarch="$2"
  local ldflags="$3"
  local out="$4"
  local meta_flags="-X main.AppVersion=${VERSION} -X main.BuildTimestampStr=${BUILD_TS} -X main.BuildCommit=${BUILD_COMMIT}"
  echo "  -> Compiling native offline desktop binary (${goos}/${goarch})..."
  (cd "${ROOT_DIR}/desktop" && CGO_ENABLED=0 GOOS="${goos}" GOARCH="${goarch}" go build -trimpath -ldflags="${ldflags} ${meta_flags}" -o "${out}" .)
}

# 1. Linux Native Desktop Binaries + Self-Check + .deb Installers + Portable .tar.gz
LINUX_AMD64_BIN="${WORK_DIR}/airoffice-linux-amd64"
LINUX_ARM64_BIN="${WORK_DIR}/airoffice-linux-arm64"
build_go_bin linux amd64 "-s -w" "${LINUX_AMD64_BIN}"
build_go_bin linux arm64 "-s -w" "${LINUX_ARM64_BIN}"

chmod +x "${LINUX_AMD64_BIN}"
"${LINUX_AMD64_BIN}" --headless-check

make_deb() {
  local arch="$1"
  local bin_src="$2"
  local deb_root="${WORK_DIR}/deb_${arch}"
  mkdir -p "${deb_root}/DEBIAN" \
           "${deb_root}/usr/bin" \
           "${deb_root}/usr/share/applications" \
           "${deb_root}/usr/share/icons/hicolor/scalable/apps" \
           "${deb_root}/usr/share/icons/hicolor/256x256/apps"

  cp "${bin_src}" "${deb_root}/usr/bin/airoffice"
  chmod 0755 "${deb_root}/usr/bin/airoffice"
  cp "${ROOT_DIR}/web/assets/icon.svg" "${deb_root}/usr/share/icons/hicolor/scalable/apps/airoffice.svg"
  cp "${ICON_WORK_DIR}/icon_256.png" "${deb_root}/usr/share/icons/hicolor/256x256/apps/airoffice.png"

  cat > "${deb_root}/usr/share/applications/airoffice.desktop" <<EOF
[Desktop Entry]
Name=AirOffice (轻氧办公)
Comment=Native Offline Featherlight Office Suite (AirDoc, AirMD, AirJSON, AirSheet, AirSlide & AirPDF)
Exec=/usr/bin/airoffice %F
Icon=airoffice
Terminal=false
Type=Application
Categories=Office;WordProcessor;Spreadsheet;Presentation;Viewer;
MimeType=application/vnd.openxmlformats-officedocument.wordprocessingml.document;application/msword;application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;application/vnd.ms-excel;application/vnd.openxmlformats-officedocument.presentationml.presentation;application/vnd.ms-powerpoint;application/pdf;text/markdown;text/csv;application/json;application/xml;text/yaml;text/rtf;text/plain;
EOF

  cat > "${deb_root}/DEBIAN/control" <<EOF
Package: airoffice
Version: ${VERSION}
Section: editors
Priority: optional
Architecture: ${arch}
Maintainer: AirOffice Open Craft <craft@airoffice.app>
Description: AirOffice (轻氧办公) - Native Offline Zero-Ad Office Suite
 Featherlight (~3MB) native offline desktop Office suite for AirDoc (DOCX/MD),
 AirSheet (XLSX/CSV), AirSlide (PPTX), and AirPDF (Zero-Paywall PDF).
EOF

  cat > "${deb_root}/DEBIAN/postinst" <<'EOF'
#!/bin/sh
set -e
if command -v update-desktop-database >/dev/null 2>&1; then
  update-desktop-database /usr/share/applications >/dev/null 2>&1 || true
fi
if [ -n "${SUDO_USER:-}" ] && [ "${SUDO_USER}" != "root" ]; then
  su -s /bin/sh "${SUDO_USER}" -c '/usr/bin/airoffice --register-default-apps >/dev/null 2>&1 || true' || true
fi
exit 0
EOF
  chmod 0755 "${deb_root}/DEBIAN/postinst"

  dpkg-deb --build --root-owner-group "${deb_root}" "${DIST_DIR}/AirOffice-${VERSION}-Linux-${arch}.deb" >/dev/null
}

make_deb amd64 "${LINUX_AMD64_BIN}"
make_deb arm64 "${LINUX_ARM64_BIN}"

PORTABLE_LINUX_DIR="${WORK_DIR}/AirOffice-${VERSION}-Linux-x86_64"
mkdir -p "${PORTABLE_LINUX_DIR}"
cp "${LINUX_AMD64_BIN}" "${PORTABLE_LINUX_DIR}/airoffice"
cp "${ICON_WORK_DIR}/icon_256.png" "${PORTABLE_LINUX_DIR}/icon.png"
cp "${ROOT_DIR}/README.md" "${PORTABLE_LINUX_DIR}/README.md"
tar -C "${WORK_DIR}" -czf "${DIST_DIR}/AirOffice-${VERSION}-Linux-x86_64-Portable.tar.gz" "AirOffice-${VERSION}-Linux-x86_64"

# 2. Windows Native Win32/WebView2 GUI Executables + NSIS Setup Wizard (.exe)
WIN_X64_BIN="${DIST_DIR}/AirOffice-Portable-${VERSION}-Windows-x64.exe"
WIN_ARM64_BIN="${DIST_DIR}/AirOffice-Portable-${VERSION}-Windows-arm64.exe"
build_go_bin windows amd64 "-s -w -H=windowsgui" "${WIN_X64_BIN}"
build_go_bin windows arm64 "-s -w -H=windowsgui" "${WIN_ARM64_BIN}"

cp "${WIN_X64_BIN}" "${WORK_DIR}/AirOffice.exe"
echo "  -> Packaging Windows Native GUI Setup Wizard (.exe via NSIS LZMA)..."
makensis -V2 \
  -DAPP_VERSION="${VERSION}" \
  -DICO_FILE="${ICON_WORK_DIR}/AirOffice.ico" \
  -DOUT_FILE="${DIST_DIR}/AirOffice-Setup-${VERSION}-Windows-x64.exe" \
  -DBIN_FILE="${WORK_DIR}/AirOffice.exe" \
  -DREADME_FILE="${ROOT_DIR}/README.md" \
  "${ROOT_DIR}/desktop/packaging/windows_installer.nsi"

# 3. macOS Native Cocoa/WKWebView .app Bundles & HFS+ Hybrid .dmg Installers
MAC_ARM64_RAW="${WORK_DIR}/airoffice-darwin-arm64"
MAC_AMD64_RAW="${WORK_DIR}/airoffice-darwin-amd64"
MAC_UNIV_RAW="${WORK_DIR}/airoffice-darwin-universal"

build_go_bin darwin arm64 "-s -w" "${MAC_ARM64_RAW}"
build_go_bin darwin amd64 "-s -w" "${MAC_AMD64_RAW}"

echo "  -> Assembling macOS Universal Fat Binary (Apple Silicon arm64 + Intel x86_64)..."
python3 "${ROOT_DIR}/desktop/packaging/gen_icons_and_universal.py" \
  --lipo "${MAC_ARM64_RAW}" "${MAC_AMD64_RAW}" "${MAC_UNIV_RAW}"

package_macos_dmg() {
  local bin_src="$1"
  local label="$2"
  local out_dmg="${DIST_DIR}/AirOffice-Installer-${VERSION}-macOS-${label}.dmg"
  local stage_dir="${WORK_DIR}/dmg_${label}"
  local app_dir="${stage_dir}/AirOffice.app/Contents"
  mkdir -p "${app_dir}/MacOS" "${app_dir}/Resources"

  cp "${bin_src}" "${app_dir}/MacOS/AirOffice"
  chmod 0755 "${app_dir}/MacOS/AirOffice"
  cp "${ICON_WORK_DIR}/AppIcon.icns" "${app_dir}/Resources/AppIcon.icns"
  printf "APPL????" > "${app_dir}/PkgInfo"

  cat > "${app_dir}/Info.plist" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleDisplayName</key><string>AirOffice (轻氧办公)</string>
  <key>CFBundleExecutable</key><string>AirOffice</string>
  <key>CFBundleIconFile</key><string>AppIcon</string>
  <key>CFBundleIdentifier</key><string>app.airoffice.desktop</string>
  <key>CFBundleName</key><string>AirOffice</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleShortVersionString</key><string>${VERSION}</string>
  <key>CFBundleVersion</key><string>${VERSION}</string>
  <key>LSMinimumSystemVersion</key><string>11.0</string>
  <key>NSHighResolutionCapable</key><true/>
  <key>NSSupportsAutomaticGraphicsSwitching</key><true/>
  <key>NSAppTransportSecurity</key>
  <dict>
    <key>NSAllowsLocalNetworking</key><true/>
    <key>NSAllowsArbitraryLoads</key><true/>
  </dict>
  <key>CFBundleDocumentTypes</key>
  <array>
    <dict>
      <key>CFBundleTypeName</key><string>Office &amp; Markdown Documents</string>
      <key>CFBundleTypeRole</key><string>Editor</string>
      <key>LSHandlerRank</key><string>Owner</string>
      <key>LSItemContentTypes</key>
      <array>
        <string>org.openxmlformats.wordprocessingml.document</string>
        <string>com.microsoft.word.doc</string>
        <string>org.openxmlformats.wordprocessingml.document.macroenabled</string>
        <string>org.openxmlformats.spreadsheetml.sheet</string>
        <string>com.microsoft.excel.xls</string>
        <string>org.openxmlformats.spreadsheetml.sheet.macroenabled</string>
        <string>org.openxmlformats.presentationml.presentation</string>
        <string>com.microsoft.powerpoint.ppt</string>
        <string>org.openxmlformats.presentationml.presentation.macroenabled</string>
        <string>com.adobe.pdf</string>
        <string>net.daringfireball.markdown</string>
        <string>public.comma-separated-values-text</string>
        <string>public.tab-separated-values-text</string>
        <string>public.json</string>
        <string>public.yaml</string>
        <string>public.xml</string>
        <string>public.sql</string>
        <string>public.toml</string>
        <string>public.rtf</string>
        <string>org.oasis-open.opendocument.text</string>
        <string>org.oasis-open.opendocument.spreadsheet</string>
        <string>org.oasis-open.opendocument.presentation</string>
      </array>
      <key>CFBundleTypeExtensions</key>
      <array>
        <string>docx</string>
        <string>doc</string>
        <string>docm</string>
        <string>xlsx</string>
        <string>xls</string>
        <string>xlsm</string>
        <string>csv</string>
        <string>tsv</string>
        <string>pptx</string>
        <string>ppt</string>
        <string>pptm</string>
        <string>pdf</string>
        <string>md</string>
        <string>markdown</string>
        <string>json</string>
        <string>jsonc</string>
        <string>jsonl</string>
        <string>yaml</string>
        <string>yml</string>
        <string>xml</string>
        <string>sql</string>
        <string>toml</string>
        <string>rtf</string>
        <string>odt</string>
        <string>ods</string>
        <string>odp</string>
      </array>
    </dict>
    <dict>
      <key>CFBundleTypeName</key><string>Plain Text &amp; Configuration Files</string>
      <key>CFBundleTypeRole</key><string>Editor</string>
      <key>LSHandlerRank</key><string>Alternate</string>
      <key>LSItemContentTypes</key>
      <array>
        <string>public.plain-text</string>
        <string>public.text</string>
        <string>public.html</string>
      </array>
      <key>CFBundleTypeExtensions</key>
      <array>
        <string>conf</string>
        <string>cfg</string>
        <string>ini</string>
        <string>env</string>
        <string>properties</string>
        <string>html</string>
        <string>htm</string>
        <string>txt</string>
        <string>log</string>
      </array>
    </dict>
  </array>
  <key>UTImportedTypeDeclarations</key>
  <array>
    <dict>
      <key>UTTypeIdentifier</key><string>net.daringfireball.markdown</string>
      <key>UTTypeDescription</key><string>Markdown Document</string>
      <key>UTTypeConformsTo</key><array><string>public.plain-text</string></array>
      <key>UTTypeTagSpecification</key>
      <dict>
        <key>public.filename-extension</key><array><string>md</string><string>markdown</string></array>
        <key>public.mime-type</key><array><string>text/markdown</string></array>
      </dict>
    </dict>
    <dict>
      <key>UTTypeIdentifier</key><string>public.yaml</string>
      <key>UTTypeDescription</key><string>YAML Configuration</string>
      <key>UTTypeConformsTo</key><array><string>public.plain-text</string></array>
      <key>UTTypeTagSpecification</key>
      <dict>
        <key>public.filename-extension</key><array><string>yaml</string><string>yml</string></array>
      </dict>
    </dict>
    <dict>
      <key>UTTypeIdentifier</key><string>public.sql</string>
      <key>UTTypeDescription</key><string>SQL Script</string>
      <key>UTTypeConformsTo</key><array><string>public.plain-text</string></array>
      <key>UTTypeTagSpecification</key>
      <dict>
        <key>public.filename-extension</key><array><string>sql</string></array>
      </dict>
    </dict>
    <dict>
      <key>UTTypeIdentifier</key><string>public.toml</string>
      <key>UTTypeDescription</key><string>TOML Configuration</string>
      <key>UTTypeConformsTo</key><array><string>public.plain-text</string></array>
      <key>UTTypeTagSpecification</key>
      <dict>
        <key>public.filename-extension</key><array><string>toml</string></array>
      </dict>
    </dict>
    <dict>
      <key>UTTypeIdentifier</key><string>org.oasis-open.opendocument.text</string>
      <key>UTTypeDescription</key><string>OpenDocument Text</string>
      <key>UTTypeConformsTo</key><array><string>public.data</string></array>
      <key>UTTypeTagSpecification</key>
      <dict>
        <key>public.filename-extension</key><array><string>odt</string></array>
      </dict>
    </dict>
    <dict>
      <key>UTTypeIdentifier</key><string>org.oasis-open.opendocument.spreadsheet</string>
      <key>UTTypeDescription</key><string>OpenDocument Spreadsheet</string>
      <key>UTTypeConformsTo</key><array><string>public.data</string></array>
      <key>UTTypeTagSpecification</key>
      <dict>
        <key>public.filename-extension</key><array><string>ods</string></array>
      </dict>
    </dict>
    <dict>
      <key>UTTypeIdentifier</key><string>org.oasis-open.opendocument.presentation</string>
      <key>UTTypeDescription</key><string>OpenDocument Presentation</string>
      <key>UTTypeConformsTo</key><array><string>public.data</string></array>
      <key>UTTypeTagSpecification</key>
      <dict>
        <key>public.filename-extension</key><array><string>odp</string></array>
      </dict>
    </dict>
  </array>
</dict>
</plist>
EOF

  cp "${ROOT_DIR}/desktop/packaging/Install-macOS.command" "${stage_dir}/Install-macOS.command"
  chmod 0755 "${stage_dir}/Install-macOS.command"

  # Also package Finder-native .zip bundle (never grayed-out by Chrome DMG download hold!)
  (
    cd "${stage_dir}"
    zip -qry "${DIST_DIR}/AirOffice-Mac-${VERSION}-${label}.zip" "AirOffice.app" "Install-macOS.command"
  )

  ln -s /Applications "${stage_dir}/Applications"
  echo "  -> Creating Apple UDIF UDZO Compressed HFS+ Disk Image (${label} .dmg)..."
  local raw_hfs="${WORK_DIR}/raw_${label}.img"
  genisoimage -quiet -V "AirOffice" -D -R -hfs -part -o "${raw_hfs}" "${stage_dir}" 2>/dev/null
  python3 "${ROOT_DIR}/desktop/packaging/gen_icons_and_universal.py" --udzo "${raw_hfs}" "${out_dmg}"
  rm -f "${raw_hfs}"
}

package_macos_dmg "${MAC_UNIV_RAW}" "Universal"
package_macos_dmg "${MAC_ARM64_RAW}" "AppleSilicon-arm64"
package_macos_dmg "${MAC_AMD64_RAW}" "Intel-x64"

cp "${ROOT_DIR}/desktop/packaging/Install-macOS.command" "${DIST_DIR}/Install-macOS.command"
chmod 0755 "${DIST_DIR}/Install-macOS.command"

# 4. Zero-Install Single-File Offline Backup HTML
echo "  -> Building Standalone Offline Single-File Backup (.html)..."
node "${ROOT_DIR}/desktop/packaging/bundle_singlefile.mjs" "${DIST_DIR}/AirOffice-${VERSION}-Offline-Portable-SingleFile.html"

# 5. Generate SHA-256 Checksums
(cd "${DIST_DIR}" && sha256sum AirOffice-* Install-macOS.command > SHA256SUMS.txt)

echo "==> All AirOffice v${VERSION} local native installers (.exe & .dmg) built successfully in ${DIST_DIR}:"
ls -lh "${DIST_DIR}"

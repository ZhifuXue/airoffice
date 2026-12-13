#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"
DIST_DIR="${ROOT_DIR}/dist/installers"
WORK_DIR="$(mktemp -d)"
VERSION="1.0.0"

cleanup() {
  rm -rf "${WORK_DIR}"
  rm -rf "${ROOT_DIR}/desktop/embedded_web"
}
trap cleanup EXIT

echo "==> [Plume Studio v${VERSION}] Preparing multi-platform build workspace..."
rm -rf "${DIST_DIR}"
mkdir -p "${DIST_DIR}"

cp -r "${ROOT_DIR}/web" "${ROOT_DIR}/desktop/embedded_web"

build_go_bin() {
  local goos="$1"
  local goarch="$2"
  local ldflags="$3"
  local out="$4"
  echo "  -> Compiling native binary (${goos}/${goarch})..."
  (cd "${ROOT_DIR}/desktop" && CGO_ENABLED=0 GOOS="${goos}" GOARCH="${goarch}" go build -trimpath -ldflags="${ldflags}" -o "${out}" .)
}

# 1. Linux Binaries + Self-Check + .deb Installers + Portable .tar.gz
LINUX_AMD64_BIN="${WORK_DIR}/plume-studio-linux-amd64"
LINUX_ARM64_BIN="${WORK_DIR}/plume-studio-linux-arm64"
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
           "${deb_root}/usr/share/icons/hicolor/scalable/apps"

  cp "${bin_src}" "${deb_root}/usr/bin/plume-studio"
  chmod 0755 "${deb_root}/usr/bin/plume-studio"
  cp "${ROOT_DIR}/web/assets/icon.svg" "${deb_root}/usr/share/icons/hicolor/scalable/apps/plume-studio.svg"

  cat > "${deb_root}/usr/share/applications/plume-studio.desktop" <<EOF
[Desktop Entry]
Name=Plume Studio (轻羽)
Comment=Featherlight Zero-Ad Creative Workspace (Prose, Grid, Stage & Folio)
Exec=/usr/bin/plume-studio
Icon=plume-studio
Terminal=false
Type=Application
Categories=Office;WordProcessor;Spreadsheet;Presentation;Viewer;
EOF

  cat > "${deb_root}/DEBIAN/control" <<EOF
Package: plume-studio
Version: ${VERSION}
Section: editors
Priority: optional
Architecture: ${arch}
Maintainer: Plume Studio Craft <craft@plume.studio>
Description: Plume Studio (轻羽) - Featherlight Zero-Ad Creative Suite
 Ultra-lightweight (~7MB) native workspace for Prose (DOCX/MD), Grid (XLSX/CSV),
 Stage (PPTX), and Folio (Zero-Paywall PDF).
EOF

  dpkg-deb --build --root-owner-group "${deb_root}" "${DIST_DIR}/Plume-Studio-${VERSION}-Linux-${arch}.deb" >/dev/null
}

make_deb amd64 "${LINUX_AMD64_BIN}"
make_deb arm64 "${LINUX_ARM64_BIN}"

PORTABLE_LINUX_DIR="${WORK_DIR}/Plume-Studio-${VERSION}-Linux-x86_64"
mkdir -p "${PORTABLE_LINUX_DIR}"
cp "${LINUX_AMD64_BIN}" "${PORTABLE_LINUX_DIR}/plume-studio"
cp "${ROOT_DIR}/web/assets/icon.svg" "${PORTABLE_LINUX_DIR}/icon.svg"
cp "${ROOT_DIR}/README.md" "${PORTABLE_LINUX_DIR}/README.md"
tar -C "${WORK_DIR}" -czf "${DIST_DIR}/Plume-Studio-${VERSION}-Linux-x86_64-Portable.tar.gz" "Plume-Studio-${VERSION}-Linux-x86_64"

# 2. Windows Native GUI Executables + NSIS Setup.exe Wizard
WIN_X64_BIN="${DIST_DIR}/Plume-Studio-${VERSION}-Windows-x64-Portable.exe"
WIN_ARM64_BIN="${DIST_DIR}/Plume-Studio-${VERSION}-Windows-arm64-Portable.exe"
build_go_bin windows amd64 "-s -w -H=windowsgui" "${WIN_X64_BIN}"
build_go_bin windows arm64 "-s -w -H=windowsgui" "${WIN_ARM64_BIN}"

cp "${WIN_X64_BIN}" "${WORK_DIR}/PlumeStudio.exe"
echo "  -> Packaging Windows GUI Setup Wizard (.exe via NSIS)..."
makensis -V2 \
  -DOUT_FILE="${DIST_DIR}/Plume-Studio-${VERSION}-Windows-x64-Setup.exe" \
  -DBIN_FILE="${WORK_DIR}/PlumeStudio.exe" \
  -DREADME_FILE="${ROOT_DIR}/README.md" \
  "${ROOT_DIR}/desktop/packaging/windows_installer.nsi"

# 3. macOS Native .app Bundles & .dmg Disk Images (Apple Silicon arm64 & Intel x64)
make_macos_dmg() {
  local goarch="$1"
  local label="$2"
  local stage_dir="${WORK_DIR}/dmg_${label}"
  local app_dir="${stage_dir}/Plume Studio.app/Contents"
  mkdir -p "${app_dir}/MacOS" "${app_dir}/Resources"

  build_go_bin darwin "${goarch}" "-s -w" "${app_dir}/MacOS/PlumeStudio"
  chmod 0755 "${app_dir}/MacOS/PlumeStudio"
  cp "${ROOT_DIR}/web/assets/icon.svg" "${app_dir}/Resources/AppIcon.svg"

  cat > "${app_dir}/Info.plist" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleDisplayName</key><string>Plume Studio (轻羽)</string>
  <key>CFBundleExecutable</key><string>PlumeStudio</string>
  <key>CFBundleIdentifier</key><string>studio.plume.desktop</string>
  <key>CFBundleName</key><string>Plume Studio</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleShortVersionString</key><string>${VERSION}</string>
  <key>CFBundleVersion</key><string>${VERSION}</string>
  <key>NSHighResolutionCapable</key><true/>
</dict>
</plist>
EOF

  ln -s /Applications "${stage_dir}/Applications"
  echo "  -> Creating macOS Disk Image (${label} .dmg)..."
  genisoimage -quiet -V "Plume Studio" -D -R -apple -no-pad -o "${DIST_DIR}/Plume-Studio-${VERSION}-macOS-${label}.dmg" "${stage_dir}"
}

make_macos_dmg arm64 "AppleSilicon-arm64"
make_macos_dmg amd64 "Intel-x64"

# 4. Universal Offline Zero-Install Single-File HTML & Installable PWA Web Bundle
echo "  -> Building Universal Offline Single-File HTML & PWA Bundle..."
node "${ROOT_DIR}/desktop/packaging/bundle_singlefile.mjs" "${DIST_DIR}/Plume-Studio-${VERSION}-Universal-Offline-SingleFile.html"
(cd "${ROOT_DIR}/web" && zip -qr "${DIST_DIR}/Plume-Studio-${VERSION}-PWA-Web-Bundle.zip" .)

# 5. Generate SHA-256 Checksums
(cd "${DIST_DIR}" && sha256sum Plume-Studio-* > SHA256SUMS.txt)

echo "==> All 10 platform installers & packages built successfully in ${DIST_DIR}:"
ls -lh "${DIST_DIR}"

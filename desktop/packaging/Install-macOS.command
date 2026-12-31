#!/bin/bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
APP_SRC="$SCRIPT_DIR/AirOffice.app"
APP_DST="/Applications/AirOffice.app"
SILENT=0
CUSTOM_PKG=""

while [ $# -gt 0 ]; do
  case "$1" in
    --silent|-s)
      SILENT=1
      shift
      ;;
    --pkg|--zip)
      CUSTOM_PKG="${2:-}"
      shift 2
      ;;
    *)
      shift
      ;;
  esac
done

echo "============================================================="
echo "  AirOffice (轻氧办公) — macOS 一键安装与免签解禁脚本"
echo "============================================================="

STAGE_DIR=""
MOUNT_PT=""
cleanup() {
  if [ -n "$MOUNT_PT" ] && [ -d "$MOUNT_PT" ]; then
    hdiutil detach "$MOUNT_PT" -quiet 2>/dev/null || true
  fi
  if [ -n "$STAGE_DIR" ] && [ -d "$STAGE_DIR" ]; then
    rm -rf "$STAGE_DIR"
  fi
}
trap cleanup EXIT

pick_anywhere() {
  local pat="$1"
  local r
  r="$(mdfind "kMDItemFSName == \"$pat\"c" 2>/dev/null | grep -vE '^/Applications/AirOffice\.app$|/\.Trash/' || true)"
  if [ -z "$r" ]; then
    r="$(find "$SCRIPT_DIR" "$PWD" "$HOME/Downloads" "$HOME/Desktop" "$HOME/Documents" "$HOME" -maxdepth 4 \
      \( -name Library -o -name .Trash -o -name '.[!.]*' -o -name node_modules \) -prune \
      -o -iname "$pat" -print 2>/dev/null | grep -vE '^/Applications/AirOffice\.app$|/\.Trash/' || true)"
  fi
  printf '%s\n' "$r" | sort -u | while IFS= read -r f; do
    [ -n "$f" ] && [ -e "$f" ] && stat -f '%m %N' "$f"
  done | sort -rn | head -n 1 | cut -d' ' -f2-
}

if [ -n "$CUSTOM_PKG" ] && [ -f "$CUSTOM_PKG" ]; then
  STAGE_DIR="$(mktemp -d /tmp/airoffice-macos-install.XXXXXX)"
  ditto -x -k "$CUSTOM_PKG" "$STAGE_DIR"
  APP_SRC="$STAGE_DIR/AirOffice.app"
elif [ ! -d "$APP_SRC" ]; then
  ARCH="$(uname -m)"
  if [ "$ARCH" = "arm64" ]; then
    CAND_ZIP="$(pick_anywhere 'AirOffice*arm64*.zip')"
  else
    CAND_ZIP="$(pick_anywhere 'AirOffice*Intel*.zip')"
  fi
  [ -n "${CAND_ZIP:-}" ] || CAND_ZIP="$(pick_anywhere 'AirOffice*Mac*.zip')"
  CAND_DMG="$(pick_anywhere 'AirOffice*macOS*.dmg')"
  FOUND_APP="$(pick_anywhere 'AirOffice*.app')"

  if [ -n "${FOUND_APP:-}" ] && [ -d "$FOUND_APP" ] && { [ -z "${CAND_ZIP:-}" ] || [ "$FOUND_APP" -nt "$CAND_ZIP" ]; }; then
    echo "0) 检测到已解压的应用：$FOUND_APP"
    APP_SRC="$FOUND_APP"
  elif [ -n "${CAND_ZIP:-}" ] && [ -f "$CAND_ZIP" ]; then
    STAGE_DIR="$(mktemp -d /tmp/airoffice-macos-install.XXXXXX)"
    echo "0) 检测到安装包：$CAND_ZIP — 正在解压..."
    ditto -x -k "$CAND_ZIP" "$STAGE_DIR"
    APP_SRC="$STAGE_DIR/AirOffice.app"
  elif [ -n "${CAND_DMG:-}" ] && [ -f "$CAND_DMG" ]; then
    MOUNT_PT="$(mktemp -d /tmp/airoffice-dmg-mount.XXXXXX)"
    echo "0) 检测到磁盘镜像：$CAND_DMG — 正在挂载..."
    hdiutil attach "$CAND_DMG" -nobrowse -quiet -mountpoint "$MOUNT_PT"
    APP_SRC="$MOUNT_PT/AirOffice.app"
  elif [ -d "$APP_DST" ]; then
    APP_SRC="$APP_DST"
  else
    STAGE_DIR="$(mktemp -d /tmp/airoffice-macos-install.XXXXXX)"
    PKG_NAME="$( [ "$ARCH" = "arm64" ] && echo "AirOffice-Mac-1.13.4-AppleSilicon-arm64.zip" || echo "AirOffice-Mac-1.13.4-Intel-x64.zip" )"
    echo "0) 本地未找到安装包，正在自动下载 $PKG_NAME ..."
    curl -fL "https://github.com/ZhifuXue/airoffice/raw/main/releases/${PKG_NAME}" -o "$STAGE_DIR/pkg.zip"
    ditto -x -k "$STAGE_DIR/pkg.zip" "$STAGE_DIR"
    APP_SRC="$STAGE_DIR/AirOffice.app"
  fi
fi

if [ ! -d "$APP_SRC" ]; then
  echo "错误：未找到 AirOffice.app，请重新下载后重试。"
  [ "$SILENT" -eq 0 ] && read -p "按回车退出..."
  exit 1
fi

if pgrep -x "AirOffice" >/dev/null 2>&1 || pgrep -f "[A]irOfficeAppDelegate" >/dev/null 2>&1; then
  echo "1) 正在自动关闭运行中的旧版 AirOffice 窗口..."
  osascript -e 'tell application "AirOffice" to quit' >/dev/null 2>&1 || true
  pkill -x "AirOffice" >/dev/null 2>&1 || true
  sleep 0.25
  pkill -9 -x "AirOffice" >/dev/null 2>&1 || true
  sleep 0.1
  pkill -f "[A]irOfficeAppDelegate" >/dev/null 2>&1 || true
  sleep 0.15
  pkill -9 -f "[A]irOfficeAppDelegate" >/dev/null 2>&1 || true
fi

if [ "$APP_SRC" != "$APP_DST" ]; then
  echo "2) 正在安装 AirOffice.app 到 /Applications ..."
  rm -rf "${APP_DST}.new"
  ditto "$APP_SRC" "${APP_DST}.new"
  rm -rf "$APP_DST" 2>/dev/null || sudo rm -rf "$APP_DST"
  mv "${APP_DST}.new" "$APP_DST" 2>/dev/null || sudo mv "${APP_DST}.new" "$APP_DST"
fi

echo "3) 正在解除 macOS「已损坏/无法打开」安全隔离属性并补全本机签名..."
/usr/bin/xattr -cr "$APP_DST" 2>/dev/null || sudo /usr/bin/xattr -cr "$APP_DST" 2>/dev/null || true
/usr/bin/xattr -rd com.apple.quarantine "$APP_DST" 2>/dev/null || sudo /usr/bin/xattr -rd com.apple.quarantine "$APP_DST" 2>/dev/null || true
chmod +x "$APP_DST/Contents/MacOS/AirOffice"
codesign --force --deep --sign - "$APP_DST" >/dev/null 2>&1 || true

echo "4) 正在将 AirOffice 设为默认办公文档打开应用（Word/Excel/PPT/PDF/MD/JSON/CSV/SQL）..."
LSREG="/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister"
[ -x "$LSREG" ] && "$LSREG" -f "$APP_DST" >/dev/null 2>&1 || true
if [ "$(id -u)" -eq 0 ] && [ -n "${SUDO_USER:-}" ]; then
  sudo -u "$SUDO_USER" "$APP_DST/Contents/MacOS/AirOffice" --register-default-apps >/dev/null 2>&1 || true
else
  "$APP_DST/Contents/MacOS/AirOffice" --register-default-apps >/dev/null 2>&1 || true
fi

echo "5) 安装与默认关联接管完成！正在为您启动 AirOffice (轻氧办公)..."
open "$APP_DST"

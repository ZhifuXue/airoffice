#!/usr/bin/env python3
"""Generate release-manifest.json, portal manifest.json, and docs/manifest.json with exact SHA-256 and byte sizes."""
import datetime
import hashlib
import json
import os
import subprocess
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RELEASES_DIR = os.path.join(ROOT, "releases")
VERSION = "1.8.1"

PACKAGE_SPECS = [
    ("win-x64-setup", f"AirOffice-Setup-{VERSION}-Windows-x64.exe", "15ITzkTKHTnMf7TIm7iubtntlj0knIAR7", "win-setup"),
    ("win-x64-portable", f"AirOffice-Portable-{VERSION}-Windows-x64.exe", "1_xV4W-tPe2aRlGSLz_1qQOzd7KtZ4dfH", "win-portable"),
    ("mac-arm64", f"AirOffice-Mac-{VERSION}-AppleSilicon-arm64.zip", "1k_HoNy-wsu-D5BEIDfy3z5z_jpwNk32b", "mac-arm64"),
    ("mac-x64", f"AirOffice-Mac-{VERSION}-Intel-x64.zip", "1PLW-MnLBj82i-A7DkECMwyWW5MJrKckc", "mac-x64"),
    ("mac-universal", f"AirOffice-Mac-{VERSION}-Universal.zip", "1PLW-MnLBj82i-A7DkECMwyWW5MJrKckc", "mac-universal"),
    ("mac-dmg-arm64", f"AirOffice-Installer-{VERSION}-macOS-AppleSilicon-arm64.dmg", "1fapv5OHe8z52ydxAj0Es3JXrRZBID-cV", "mac-dmg-arm64"),
    ("mac-dmg-x64", f"AirOffice-Installer-{VERSION}-macOS-Intel-x64.dmg", "1wVjtNwGhjcTz-HOuUsIEuckLanjYBTeG", "mac-dmg-x64"),
    ("mac-dmg-universal", f"AirOffice-Installer-{VERSION}-macOS-Universal.dmg", "1crk1rQa-x92ovzT1-W9u68AJLA6CgMoa", "mac-dmg-universal"),
    ("macos-installer-script", "Install-macOS.command", "1slpgT-J_uNg7YILQiaMaUs9QECJs6TCK", "macos-installer"),
    ("linux-deb", f"AirOffice-{VERSION}-Linux-amd64.deb", "1ZTWAzAwmtZjYYC5321oqG_QmZ4-QMZIJ", "linux-deb"),
    ("linux-portable", f"AirOffice-{VERSION}-Linux-x86_64-Portable.tar.gz", "124RDs1Xeb5IquEpHyYeJFjOSaODhJb2d", "linux-portable"),
]


def sha256_file(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def main() -> None:
    ts = int(os.environ.get("BUILD_TS") or int(time.time()))
    iso = datetime.datetime.fromtimestamp(ts, tz=datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    try:
        commit = subprocess.check_output(["git", "rev-parse", "--short", "HEAD"], cwd=ROOT, text=True).strip()
    except Exception:
        commit = "local"

    packages = {}
    for key, fname, drive_id, slug in PACKAGE_SPECS:
        fpath = os.path.join(RELEASES_DIR, fname)
        if not os.path.exists(fpath):
            continue
        packages[key] = {
            "name": fname,
            "url": f"https://github.com/ZhifuXue/airoffice/raw/main/releases/{fname}",
            "portalDownloadUrl": f"https://evergreen-8b.vercel.app/airoffice/download/{slug}",
            "driveViewUrl": f"https://drive.google.com/file/d/{drive_id}/view" if drive_id else "https://drive.google.com/drive/folders/1ItGrlF8UL3BMoISY5zOjrxJaKIXGGG5t",
            "sizeBytes": os.path.getsize(fpath),
            "sha256": sha256_file(fpath),
        }

    manifest = {
        "app": "AirOffice (轻氧办公)",
        "version": VERSION,
        "buildTimestamp": ts,
        "buildTimeISO": iso,
        "commit": commit,
        "portalUrl": "https://evergreen-8b.vercel.app/airoffice",
        "pagesUrl": "https://zhifuxue.github.io/airoffice/",
        "githubUrl": "https://github.com/ZhifuXue/airoffice",
        "driveFolderUrl": "https://drive.google.com/drive/folders/1ItGrlF8UL3BMoISY5zOjrxJaKIXGGG5t",
        "notes": "彻底根治 Excel 导入视觉与格式偏差（清除模板遗留的幽灵绿色进度条 dataBarsCol；完整支持隐藏列/隐藏行导入渲染、双线提示、一键取消隐藏与导出保留；修复表头不加粗与 3 行折行问题——升级标准 700 粗体、修复 applyFont=0 丢字体、支持富文本共享字符串、精确校准 Excel 字号/列宽/行高与默认表头冻结，新增工作簿 activeTab、隐藏工作表、showGridLines=0 及 IFERROR/SUMIFS/COUNTIFS/SUBTOTAL 公式与缓存值保护）；新增桌面左上角与窗口左上角「检查更新…」标准下拉菜单（macOS 原生顶部菜单栏 AirOffice/文件/编辑/帮助 + 全平台应用左上角 A 品牌菜单）；同步修复 Word 与 PDF 导入时模板页眉/水印残留问题。",
        "packages": packages,
    }

    targets = [
        os.path.join(ROOT, "release-manifest.json"),
        os.path.join(ROOT, "portal", "evergreen-gateway", "airoffice", "manifest.json"),
        os.path.join(ROOT, "docs", "manifest.json"),
    ]
    for t in targets:
        os.makedirs(os.path.dirname(t), exist_ok=True)
        with open(t, "w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
            f.write("\n")
        print(f"Wrote {t} ({len(packages)} packages)")


if __name__ == "__main__":
    main()

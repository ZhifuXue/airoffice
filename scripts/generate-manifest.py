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
VERSION = "1.13.2"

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


def fetch_github_snapshot() -> dict:
    try:
        out = subprocess.check_output(
            ["gh", "api", "repos/ZhifuXue/airoffice", "--jq", "{stars: .stargazers_count, forks: .forks_count}"],
            cwd=ROOT,
            text=True,
            stderr=subprocess.DEVNULL,
            timeout=10,
        ).strip()
        data = json.loads(out)
        if isinstance(data, dict) and isinstance(data.get("stars"), int):
            return {"stars": data["stars"], "forks": int(data.get("forks") or 0)}
    except Exception:
        pass
    return {}


def main() -> None:
    ts = int(os.environ.get("BUILD_TS") or int(time.time()))
    iso = datetime.datetime.fromtimestamp(ts, tz=datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    commit = os.environ.get("BUILD_COMMIT", "").strip()
    if not commit:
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

    gh_snap = fetch_github_snapshot()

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
        "github": gh_snap if gh_snap else {"stars": 0, "forks": 0},
        "notes": "v1.13.2 安装即自动默认接管全部 26 类办公与文档格式的默认打开应用（macOS / Windows / Linux 全平台）：1) macOS 通过原生 CoreServices/LaunchServices（LSSetDefaultRoleHandlerForContentType + 动态 UTI 解析 + Info.plist Owner 声明与 UTImportedTypeDeclarations），在终端安装、Install-macOS.command 及 .dmg 拖入首次启动时自动将 .docx/.doc/.xlsx/.xls/.csv/.pptx/.ppt/.pdf/.md/.json/.yaml/.xml/.sql/.rtf/.odt/.ods/.odp 设为默认由 AirOffice 打开（同时将 .html/.txt/.log 保留为 Alternate 绝不劫持浏览器）；2) Windows 免 UAC 注册 HKCU ProgID / Capabilities / RegisteredApplications 及全部 26 种扩展名默认关联并刷新 Explorer 图标缓存，卸载器干净清理零残留；3) Linux .deb 安装脚本（postinst）与首次启动通过 xdg-mime 自动绑定 25 类 MIME 默认应用；4) 应用左上角菜单、设置下拉、macOS 系统菜单与 ⌘K 命令面板均新增「设为默认办公软件」一键恢复入口，后续若手动改回其他应用也不会反复覆盖。",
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

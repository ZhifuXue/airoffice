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
VERSION = "1.13.0"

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
        "notes": "v1.13.0 全角落 Office 深度兼容审查、潜在 Bug 清零与全链路极致性能优化（依然保持 ≤48px 单行极简顶栏）：1) 全格式无损兼容大升级：原生支持 Office 97–2003 OLE2/CFB（.doc/.xls/.ppt）与启用宏的 OOXML（.docm/.xlsm/.pptm）读取；PDF 引擎支持 /FlateDecode 压缩流解压、ToUnicode CMap 中文无乱码提取、真实物理文字抹除脱敏与标准 /Outlines 书签树导出；Word/Excel/PPT OOXML 双向保留主题色 tint/shade、分栏、首行缩进、分页控制、多工作表隐藏行/冻结窗格/自动筛选/数字格式/超链接与 PPT 旋转/透明度/图表表格；2) 功能细节全面补齐：Excel 新增 125+ 函数（含 SUBTOTAL 101-111 忽略隐藏行、AGGREGATE、DATEDIF、WORKDAY、NETWORKDAYS、UNIQUE、SORT、FILTER、XLOOKUP 二分/通配、REGEXEXTRACT/MATCH/REPLACE、TEXTSPLIT）、增删行列自动偏移公式与合并选区、多行 Alt+Enter 公式编辑栏；SQL 引擎支持 BETWEEN、IN、HAVING、COALESCE/IFNULL/ROUND/CONCAT 等标量函数及多行 CSV 零错位索引；Word/PDF 全量自定义多步 Undo/Redo，PPT 表格单元格与双击图表数据弹窗实时编辑；3) 性能与安全极致加固：Excel 60fps O(Δ) 选区更新与 rangeCache 区域缓存、16MB 超大文本流式索引、Go 桌面端 Loopback Origin/Host 防重绑定与原子写盘保护、多页签 MD/JSON 独立总览筛选与超大文档内存级快照兜底。",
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

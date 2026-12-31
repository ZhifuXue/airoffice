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
VERSION = "1.13.3"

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
        "notes": "v1.13.3 全面深度加固 WPS Office / Microsoft Office (2016–365) / LibreOffice / Apple iWork 保存兼容与零报错无损往返：1) Word (.docx)：补齐 word/theme/theme1.xml、word/webSettings.xml 与完整内置样式表（DefaultParagraphFont/TableNormal/NoList/Hyperlink/FootnoteReference），修复图片 wp:docPr 与 pic:cNvPr 重复 ID、空段双行距、孤儿批注与无页脚导入时误注入页码的问题，双向无损保留页眉/页脚/{PAGE}/{NUMPAGES}、keepNext/keepLines/pageBreakBefore、固定表格列宽与行高；2) Excel (.xlsx)：全量切换原生去重 xl/sharedStrings.xml（t=\"s\"）并补齐 xl/theme/theme1.xml 与动态数组 xl/metadata.xml（XLDAPR + cm=\"1\"，消除 Excel/WPS 插入 @ 符号），彻底修复原生柱状图/折线图/饼图缺色隐形与标题缺失、3 参数 =SPARKLINE(range,\"type\",\"#color\") 变 #NAME?、45+ 现代函数 _xlfn. 前缀、255 字符下拉数据验证溢出弹窗、图片缺失 <a:xfrm> 与 18 位身份证文本锁定；3) PowerPoint (.pptx)：补齐 ppt/notesMasters/notesMaster1.xml 与 notesMasterIdLst（彻底消除含备注 PPT 在 PowerPoint/WPS 的修复弹窗），清除全部非法 <a:t xml:space> 属性，修复折线图描边/标记与负角度旋转归一化；4) 全套件保存前自动将 WebP/SVG 插图无损转码 PNG（杜绝旧版 Office/WPS 红叉），同时修复 RTF 表格跨格颜色泄漏与合并列宽、PDF 二进制头与时间戳，并通过 LibreOffice 24.2 + python-docx/openpyxl/python-pptx 真实引擎双向往返与逐页视觉验收。",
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

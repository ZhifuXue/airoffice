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
VERSION = "1.12.0"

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
        "notes": "六大工作台全能功能深度补全，界面依然极致单行清爽！1) AirMD（Typora/Obsidian/Bear）：纯离线 LaTeX 数学公式渲染、[[双链]]点击跳转与 #标签索引面板、可视化表格构建器、一键对齐管道表格、全文标题升降级、自动生成 TOC、双向同步滚动、智能回车续写列表与 ⌘B/I/E/⇧K 快捷键；2) AirJSON（JSON Crack/DevTools/Insomnia）：真·可视化节点关系图（支持缩放与点击复制 JSONPath）、可搜索可排序数据表格视图与直导 AirSheet、结构树实时过滤与键名点击复制路径、双向互转（YAML/XML/TOML/URL Query/JWT Token 解码 → JSON）、JSON Schema 校验器、结构统计仪表盘、扁平化/反扁平化/清理 null/数组去重；3) AirDoc（Word/Notion/Craft）：文档版本红线对比（支持导入标准修订标记）、邮件合并与 {{模板变量}} 批量填充、Notion 折叠块 Toggle、2/3 栏内容卡片、点击循环状态胶囊、智能段落工具（排序/去重/中文引号）与扩展 `/` 斜杠菜单；4) AirSheet（Excel/Airtable/Google Sheets）：Airtable 看板视图（支持卡片左右推进改状态）与卡片画廊视图、名称管理器（=SUM(Sales)）、单元格迷你趋势图（=SPARKLINE）、公式引用追踪审计、单变量求解器（Goal Seek）、描述性统计报告、Flash Fill 批量列转换、冻结至当前单元格与工作表只读保护锁；5) AirSlide（Keynote/Figma/Pitch/Gamma）：Shift 多选/全选/批量拖拽/⌘D 复制/方向键微调/等宽等高/垂直分布、母版全局页脚/页码/装饰线、元素逐击入场动画、演讲实时红笔涂鸦画板（P 键）、SWOT 矩阵/转化漏斗/macOS 代码卡片与 2× 高清 PNG 导出；6) AirPDF（PDF Expert/Acrobat/Preview/UPDF）：自由手绘墨水画笔批注与撤销、矢量矩形框与箭头、表单快捷勾选填充（✓/✗/●/日期）、左侧页面/书签双栏与自定义书签、贝茨编号与页眉页脚、元数据编辑、奇偶/倒序页面提取、全部旋转、PDF 文本红线对比与高清 PNG 导出。",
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

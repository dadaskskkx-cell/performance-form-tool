#!/usr/bin/env python3
"""校验 Chrome 扩展打包结果。"""

from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parent
ZIP_PATH = ROOT / "release" / "绩效考核表填写工具-chrome-extension.zip"
REQUIRED_FILES = {
    "chrome_extension/manifest.json",
    "chrome_extension/popup.html",
    "chrome_extension/popup.css",
    "chrome_extension/popup.js",
    "chrome_extension/vendor/exceljs.min.js",
    "chrome_extension/vendor/papaparse.min.js",
    "chrome_extension/vendor/jszip.min.js",
}


def fail(message: str) -> int:
    print(f"FAIL: {message}")
    return 1


def main() -> int:
    if not ZIP_PATH.exists():
        return fail(f"缺少扩展压缩包: {ZIP_PATH}")

    with zipfile.ZipFile(ZIP_PATH) as archive:
        names = set(archive.namelist())
        missing = sorted(REQUIRED_FILES - names)
        if missing:
            return fail(f"压缩包缺少文件: {', '.join(missing)}")

        if not any(name.startswith("chrome_extension/") and name.endswith(".txt") for name in names):
            return fail("压缩包缺少安装说明文本")

        manifest = json.loads(archive.read("chrome_extension/manifest.json").decode("utf-8"))

    if manifest.get("manifest_version") != 3:
        return fail("manifest_version 不是 3")

    if manifest.get("action", {}).get("default_popup") != "popup.html":
        return fail("default_popup 不是 popup.html")

    print(f"PASS: {ZIP_PATH.name} 包含可加载的 Chrome 扩展结构")
    return 0


if __name__ == "__main__":
    sys.exit(main())

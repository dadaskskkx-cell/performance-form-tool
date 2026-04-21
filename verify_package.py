#!/usr/bin/env python3
"""最小化校验 macOS 分发包是否生成成功。"""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parent
DIST_DIR = ROOT / "dist"
RELEASE_DIR = ROOT / "release"
def fail(message: str) -> int:
    print(f"FAIL: {message}")
    return 1


def main() -> int:
    app_bundles = sorted(DIST_DIR.glob("*.app"))
    if not app_bundles:
        return fail(f"缺少 app 包: {DIST_DIR}")

    zip_files = sorted(RELEASE_DIR.glob("*.zip"))
    if not zip_files:
        return fail(f"缺少分发 zip: {RELEASE_DIR}")

    zip_path = zip_files[-1]
    with zipfile.ZipFile(zip_path) as archive:
        names = archive.namelist()

    has_app_bundle = any(
        name.endswith(".app/Contents/Info.plist") and "__MACOSX/" not in name
        for name in names
    )
    if not has_app_bundle:
        return fail(f"{zip_path.name} 中缺少可识别的 .app 包结构")

    has_notes = any(
        name.endswith(".txt") and "__MACOSX/" not in name
        for name in names
    )
    if not has_notes:
        return fail(f"{zip_path.name} 中缺少首次打开说明文本")

    compat_zip_files = sorted(RELEASE_DIR.glob("*兼容版*.zip"))
    if not compat_zip_files:
        return fail(f"缺少兼容版分发 zip: {RELEASE_DIR}")

    compat_zip_path = compat_zip_files[-1]
    with zipfile.ZipFile(compat_zip_path) as archive:
        compat_names = archive.namelist()

    has_launcher = any(
        name.endswith(".command") and "__MACOSX/" not in name
        for name in compat_names
    )
    if not has_launcher:
        return fail(f"{compat_zip_path.name} 中缺少 .command 启动器")

    has_internal_payload = any(
        "/_internal/" in name and "__MACOSX/" not in name
        for name in compat_names
    )
    if not has_internal_payload:
        return fail(f"{compat_zip_path.name} 中缺少兼容版程序目录")

    print(f"PASS: {zip_path.name} 和 {compat_zip_path.name} 均包含预期内容")
    return 0


if __name__ == "__main__":
    sys.exit(main())

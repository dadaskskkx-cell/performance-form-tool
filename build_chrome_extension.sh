#!/bin/bash
# 打包 Chrome 扩展版本

set -euo pipefail

ROOT_DIR="$(cd "$(dirname "$0")" && pwd)"
EXT_DIR="${ROOT_DIR}/chrome_extension"
VENDOR_DIR="${EXT_DIR}/vendor"
DEPS_DIR="${ROOT_DIR}/.chrome-extension-deps"
RELEASE_DIR="${ROOT_DIR}/release"
ZIP_PATH="${RELEASE_DIR}/绩效考核表填写工具-chrome-extension.zip"

echo "=== 绩效考核表填写工具 - Chrome 扩展打包 ==="

if ! command -v npm >/dev/null 2>&1; then
    echo "错误: 未找到 npm"
    exit 1
fi

if [ ! -d "${EXT_DIR}" ]; then
    echo "错误: 未找到扩展目录 ${EXT_DIR}"
    exit 1
fi

mkdir -p "${VENDOR_DIR}" "${RELEASE_DIR}" "${DEPS_DIR}"

echo "[1/3] 安装前端依赖..."
npm install --prefix "${DEPS_DIR}" exceljs papaparse jszip >/dev/null

echo "[2/3] 同步浏览器依赖..."
cp "${DEPS_DIR}/node_modules/exceljs/dist/exceljs.min.js" "${VENDOR_DIR}/exceljs.min.js"
cp "${DEPS_DIR}/node_modules/papaparse/papaparse.min.js" "${VENDOR_DIR}/papaparse.min.js"
cp "${DEPS_DIR}/node_modules/jszip/dist/jszip.min.js" "${VENDOR_DIR}/jszip.min.js"

echo "[3/3] 生成扩展压缩包..."
rm -f "${ZIP_PATH}"
ditto -c -k --sequesterRsrc --keepParent "${EXT_DIR}" "${ZIP_PATH}"

echo ""
echo "打包完成"
echo "扩展目录: ${EXT_DIR}"
echo "扩展压缩包: ${ZIP_PATH}"

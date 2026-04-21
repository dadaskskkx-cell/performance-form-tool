#!/bin/bash
# 绩效考核表工具 - 打包为 macOS .app + zip 分发包
# 使用方法: bash build_exe.sh

set -euo pipefail

APP_NAME="绩效考核表填写工具"
ENTRY_SCRIPT="web_form.py"
DIST_DIR="dist"
BUILD_DIR="build"
RELEASE_DIR="release"
NOTES_FILE="首次打开说明.txt"
COMPAT_DIR_NAME="${APP_NAME}-兼容版"
COMPAT_LAUNCHER="启动.command"

echo "=== ${APP_NAME} - macOS 打包脚本 ==="

if ! command -v python3 >/dev/null 2>&1; then
    echo "错误: 未找到 python3"
    exit 1
fi

if ! command -v ditto >/dev/null 2>&1; then
    echo "错误: 未找到 ditto，无法创建 macOS 分发 zip"
    exit 1
fi

if [ ! -f "${ENTRY_SCRIPT}" ]; then
    echo "错误: 未找到入口脚本 ${ENTRY_SCRIPT}"
    exit 1
fi

if [ ! -f "${NOTES_FILE}" ]; then
    echo "错误: 未找到说明文件 ${NOTES_FILE}"
    exit 1
fi

PYTHON_BIN="$(python3 -c 'import sys; print(sys.executable)')"
PYTHON_FILE_INFO="$(file "${PYTHON_BIN}")"
MACHINE_ARCH="$(python3 -c 'import platform; print(platform.machine())')"

TARGET_ARCH="${TARGET_ARCH:-}"
if [ -z "${TARGET_ARCH}" ]; then
    if printf '%s' "${PYTHON_FILE_INFO}" | grep -qi 'universal binary'; then
        TARGET_ARCH="universal2"
    elif [ "${MACHINE_ARCH}" = "arm64" ]; then
        TARGET_ARCH="arm64"
    else
        TARGET_ARCH="x86_64"
    fi
fi

ARCH_TAG="${TARGET_ARCH}"
APP_PATH="${DIST_DIR}/${APP_NAME}.app"

build_app() {
    local target_arch="$1"
    echo "[3/5] 打包 .app (架构: ${target_arch}) ..."
    rm -rf "${BUILD_DIR}" "${DIST_DIR}"
    python3 -m PyInstaller \
        --noconfirm \
        --clean \
        --windowed \
        --name "${APP_NAME}" \
        --target-arch "${target_arch}" \
        "${ENTRY_SCRIPT}"
}

echo "[1/5] 安装依赖..."
python3 -m pip install --quiet --upgrade openpyxl pyinstaller

echo "[2/5] 清理旧产物..."
rm -rf "${BUILD_DIR}" "${DIST_DIR}" "${RELEASE_DIR}"

if build_app "${TARGET_ARCH}"; then
    FINAL_ARCH="${TARGET_ARCH}"
elif [ "${TARGET_ARCH}" = "universal2" ]; then
    FALLBACK_ARCH="${MACHINE_ARCH}"
    echo "提示: 当前 Python 依赖不支持 universal2，自动回退到 ${FALLBACK_ARCH}"
    build_app "${FALLBACK_ARCH}"
    FINAL_ARCH="${FALLBACK_ARCH}"
else
    echo "错误: 打包失败，目标架构 ${TARGET_ARCH} 无法构建"
    exit 1
fi

if [ ! -d "${APP_PATH}" ]; then
    echo "错误: 未生成 ${APP_PATH}"
    exit 1
fi

echo "[4/5] 进行 ad-hoc 签名并准备分发目录..."
codesign --force --deep --sign - "${APP_PATH}"

PACKAGE_NAME="${APP_NAME}-macOS-${FINAL_ARCH}"
PACKAGE_DIR="${RELEASE_DIR}/${PACKAGE_NAME}"
ZIP_PATH="${RELEASE_DIR}/${PACKAGE_NAME}.zip"
COMPAT_PACKAGE_NAME="${APP_NAME}-macOS-${FINAL_ARCH}-兼容版"
COMPAT_PACKAGE_DIR="${RELEASE_DIR}/${COMPAT_PACKAGE_NAME}"
COMPAT_ZIP_PATH="${RELEASE_DIR}/${COMPAT_PACKAGE_NAME}.zip"

mkdir -p "${PACKAGE_DIR}"
cp -R "${APP_PATH}" "${PACKAGE_DIR}/"
cp "${NOTES_FILE}" "${PACKAGE_DIR}/"

mkdir -p "${COMPAT_PACKAGE_DIR}/${COMPAT_DIR_NAME}"
cp -R "${DIST_DIR}/${APP_NAME}" "${COMPAT_PACKAGE_DIR}/${COMPAT_DIR_NAME}/"
cp "${NOTES_FILE}" "${COMPAT_PACKAGE_DIR}/"
cat > "${COMPAT_PACKAGE_DIR}/${COMPAT_LAUNCHER}" <<'EOF'
#!/bin/bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
TOOL_DIR="${SCRIPT_DIR}/绩效考核表填写工具-兼容版/绩效考核表填写工具"
EXECUTABLE="${TOOL_DIR}/绩效考核表填写工具"

if [ ! -x "${EXECUTABLE}" ]; then
    echo "未找到可执行文件: ${EXECUTABLE}"
    echo "请确认已完整解压压缩包后再运行。"
    read -r -p "按回车键退出..."
    exit 1
fi

xattr -dr com.apple.quarantine "${TOOL_DIR}" 2>/dev/null || true
cd "${TOOL_DIR}"
exec "${EXECUTABLE}"
EOF
chmod +x "${COMPAT_PACKAGE_DIR}/${COMPAT_LAUNCHER}"

echo "[5/5] 压缩分发包..."
ditto -c -k --sequesterRsrc --keepParent "${PACKAGE_DIR}" "${ZIP_PATH}"
ditto -c -k --sequesterRsrc --keepParent "${COMPAT_PACKAGE_DIR}" "${COMPAT_ZIP_PATH}"

echo ""
echo "打包完成"
echo "App 路径: ${APP_PATH}"
echo "分发包: ${ZIP_PATH}"
echo "兼容版: ${COMPAT_ZIP_PATH}"
echo "架构: ${FINAL_ARCH}"
echo ""
echo "发送给同事时请发 zip，不要单独发 .app 或裸可执行文件。"
if [ "${FINAL_ARCH}" != "universal2" ]; then
    echo "注意: 当前包不是 universal2。若对方是不同芯片架构的 Mac，需在对应架构机器上重新打包。"
fi
